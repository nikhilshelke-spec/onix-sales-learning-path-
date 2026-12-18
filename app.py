"""Onix Sales New Joiner Training Program (101 / 201 / 301) Web Portal."""

from __future__ import annotations

import json
import os
import secrets
import sqlite3
import subprocess
import threading
import uuid
from datetime import datetime, timedelta, timezone
from functools import wraps
from pathlib import Path

from flask import (
    Flask,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)

from excel_export import build_feedback_workbook
from storage_sync import (
    export_db_snapshot,
    is_cloud_sync_enabled,
    pull_file_from_github,
    push_file_to_github,
    restore_db_snapshot_if_empty,
)

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
CURRICULUM_PATH = DATA_DIR / "curriculum.json"
DB_PATH = DATA_DIR / "portal.db"

IST = timezone(timedelta(hours=5, minutes=30))
_CURRICULUM_LOCK = threading.Lock()
_DB_LOCK = threading.Lock()

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY") or "onix-sales-ld-secret-2026-key"
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD") or "OnixLD@2026"


def now_ist_str() -> str:
    """Return formatted IST timestamp."""
    return datetime.now(IST).strftime("%Y-%m-%d %H:%M:%S IST")


def init_db() -> None:
    """Initialize SQLite tables for feedback and improvement suggestions."""
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS course_feedback (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                associate_name TEXT NOT NULL DEFAULT '',
                associate_email TEXT NOT NULL DEFAULT '',
                level_code TEXT NOT NULL,
                course_id TEXT NOT NULL,
                course_title TEXT NOT NULL,
                is_relevant TEXT NOT NULL,
                relevance_reason TEXT NOT NULL DEFAULT '',
                rating INTEGER,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS program_suggestions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                associate_name TEXT NOT NULL DEFAULT '',
                associate_email TEXT NOT NULL DEFAULT '',
                area TEXT NOT NULL DEFAULT 'General',
                suggestion TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.commit()


def load_curriculum() -> dict:
    """Load curriculum JSON safely."""
    with _CURRICULUM_LOCK:
        with open(CURRICULUM_PATH, "r", encoding="utf-8") as fh:
            return json.load(fh)


def save_curriculum(payload: dict) -> tuple[bool, str]:
    """Persist curriculum JSON locally and sync to GitHub live-data branch if configured."""
    raw_bytes = (json.dumps(payload, indent=2, ensure_ascii=False) + "\n").encode("utf-8")
    with _CURRICULUM_LOCK:
        with open(CURRICULUM_PATH, "wb") as fh:
            fh.write(raw_bytes)
    if is_cloud_sync_enabled() and not os.environ.get("SKIP_CLOUD_SYNC"):
        return push_file_to_github(
            "curriculum.json",
            raw_bytes,
            f"Save learning path links ({now_ist_str()})",
        )
    return False, "Saved locally"


def _sync_db_async() -> None:
    """Push feedback & suggestions snapshot to GitHub live-data branch in background."""
    if not is_cloud_sync_enabled() or os.environ.get("SKIP_CLOUD_SYNC"):
        return

    def _worker() -> None:
        try:
            with _DB_LOCK:
                snapshot_bytes = export_db_snapshot(DB_PATH)
            push_file_to_github(
                "feedback_data.json",
                snapshot_bytes,
                f"Sync feedback snapshot ({now_ist_str()})",
            )
        except Exception:  # noqa: BLE001
            pass

    threading.Thread(target=_worker, daemon=True).start()


def bootstrap_cloud_state() -> None:
    """Restore saved links and feedback from GitHub live-data branch on startup."""
    if os.environ.get("SKIP_CLOUD_SYNC"):
        return
    try:
        remote_cur = pull_file_from_github("curriculum.json")
        if remote_cur:
            parsed = json.loads(remote_cur.decode("utf-8"))
            if isinstance(parsed, dict) and parsed.get("levels"):
                with _CURRICULUM_LOCK:
                    with open(CURRICULUM_PATH, "w", encoding="utf-8") as fh:
                        json.dump(parsed, fh, indent=2, ensure_ascii=False)
                        fh.write("\n")
    except Exception:  # noqa: BLE001
        pass

    try:
        with _DB_LOCK:
            restore_db_snapshot_if_empty(DB_PATH)
    except Exception:  # noqa: BLE001
        pass


def find_course_meta(curriculum: dict, course_id: str) -> tuple[str, str] | None:
    """Return (level_code, course_title) for a valid course_id, or None."""
    for level in curriculum.get("levels", []):
        for course in level.get("courses", []):
            if course.get("id") == course_id:
                return level.get("code", ""), course.get("title", "")
    for course in curriculum.get("extra_courses", {}).get("courses", []):
        if course.get("id") == course_id:
            return "Extra", course.get("title", "")
    return None


def admin_required(fn):
    """Protect admin endpoints with session authentication."""

    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get("is_admin"):
            if request.path.startswith("/api/"):
                return jsonify({"ok": False, "error": "Admin authentication required."}), 401
            return redirect(url_for("admin_page"))
        return fn(*args, **kwargs)

    return wrapper


def _query_all(sql: str) -> list[dict]:
    with _DB_LOCK:
        with sqlite3.connect(DB_PATH) as conn:
            conn.row_factory = sqlite3.Row
            rows = conn.execute(sql).fetchall()
            return [dict(r) for r in rows]


def _normalize_url(raw: str) -> str:
    val = (raw or "").strip()
    if val and not (val.startswith("http://") or val.startswith("https://")):
        return f"https://{val}"
    return val


# ---------------------------------------------------------------------------
# Associate Routes (Strictly isolated: NO admin links or controls exposed)
# ---------------------------------------------------------------------------


@app.route("/")
def associate_view():
    """Render the single-page Associate Learning Path experience."""
    curriculum = load_curriculum()
    is_embed = request.args.get("embed") == "1" and bool(session.get("is_admin"))
    return render_template("associate.html", curriculum=curriculum, is_embed=is_embed)


@app.route("/healthz")
def healthz():
    """Health check endpoint for Render and local monitoring."""
    return jsonify({"status": "ok", "service": "onix-sales-learning-path"})


@app.route("/ping")
def ping():
    """Lightweight keep-alive endpoint for Render free-tier uptime checks."""
    return jsonify({"status": "ok", "message": "Sales Learning Path is awake"}), 200


@app.route("/api/feedback", methods=["POST"])
def submit_feedback():
    """Save course relevance & 1-5 rating feedback from an associate."""
    data = request.get_json(silent=True) or {}
    course_id = str(data.get("course_id", "")).strip()
    is_relevant = str(data.get("is_relevant", "")).strip()
    relevance_reason = str(data.get("relevance_reason", "")).strip()
    associate_name = str(data.get("associate_name", "")).strip()
    associate_email = str(data.get("associate_email", "")).strip()

    if is_relevant not in ("Yes", "No"):
        return jsonify({"ok": False, "error": "Please select Yes or No for relevance."}), 400

    curriculum = load_curriculum()
    meta = find_course_meta(curriculum, course_id)
    if not meta:
        return jsonify({"ok": False, "error": "Invalid course selected."}), 404
    level_code, course_title = meta

    rating_val = None
    if is_relevant == "Yes":
        try:
            rating_val = int(data.get("rating"))
        except (TypeError, ValueError):
            rating_val = 0
        if rating_val < 1 or rating_val > 5:
            return jsonify({"ok": False, "error": "Please select a 1 to 5 star rating."}), 400

    created_at = now_ist_str()
    with _DB_LOCK:
        with sqlite3.connect(DB_PATH) as conn:
            conn.execute(
                """
                INSERT INTO course_feedback (
                    associate_name, associate_email, level_code, course_id,
                    course_title, is_relevant, relevance_reason, rating, created_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    associate_name,
                    associate_email,
                    level_code,
                    course_id,
                    course_title,
                    is_relevant,
                    relevance_reason,
                    rating_val,
                    created_at,
                ),
            )
            conn.commit()

    _sync_db_async()
    return jsonify({"ok": True, "message": "Thank you! Your feedback has been recorded."})


@app.route("/api/suggestions", methods=["POST"])
def submit_suggestion():
    """Save end-of-page improvement suggestion from an associate."""
    data = request.get_json(silent=True) or {}
    suggestion = str(data.get("suggestion", "")).strip()
    area = str(data.get("area", "General")).strip() or "General"
    associate_name = str(data.get("associate_name", "")).strip()
    associate_email = str(data.get("associate_email", "")).strip()

    if not suggestion or len(suggestion) < 3:
        return jsonify({"ok": False, "error": "Please enter your suggestion or improvement input."}), 400

    created_at = now_ist_str()
    with _DB_LOCK:
        with sqlite3.connect(DB_PATH) as conn:
            conn.execute(
                """
                INSERT INTO program_suggestions (
                    associate_name, associate_email, area, suggestion, created_at
                ) VALUES (?, ?, ?, ?, ?)
                """,
                (associate_name, associate_email, area, suggestion, created_at),
            )
            conn.commit()

    _sync_db_async()
    return jsonify({"ok": True, "message": "Thank you! Your suggestion has been shared with the Onix L&D Team."})


# ---------------------------------------------------------------------------
# Admin Routes (Link Management, Associate View Preview, Excel Report, Sync)
# ---------------------------------------------------------------------------


@app.route("/admin", methods=["GET", "POST"])
def admin_page():
    """Admin authentication gate and main Admin Portal."""
    error = None
    if request.method == "POST":
        password = request.form.get("password", "")
        if secrets.compare_digest(password, ADMIN_PASSWORD):
            session["is_admin"] = True
            return redirect(url_for("admin_page"))
        error = "Incorrect Admin Passcode. Please try again."

    if not session.get("is_admin"):
        return render_template("admin_login.html", error=error)

    curriculum = load_curriculum()
    git_available = (BASE_DIR / ".git").exists()
    cloud_sync_enabled = is_cloud_sync_enabled()
    return render_template(
        "admin.html",
        curriculum=curriculum,
        git_available=git_available,
        cloud_sync_enabled=cloud_sync_enabled,
    )


@app.route("/admin/logout")
def admin_logout():
    """Sign out of Admin Portal."""
    session.pop("is_admin", None)
    return redirect(url_for("admin_page"))


@app.route("/api/admin/curriculum", methods=["GET", "POST"])
@admin_required
def admin_curriculum():
    """Read or update all curriculum links and metadata."""
    if request.method == "GET":
        return jsonify({"ok": True, "curriculum": load_curriculum()})

    payload = request.get_json(silent=True) or {}
    current = load_curriculum()

    current["program_title"] = str(payload.get("program_title", current["program_title"])).strip() or current["program_title"]
    current["program_tagline"] = str(payload.get("program_tagline", current["program_tagline"])).strip() or current["program_tagline"]
    current["program_subtitle"] = str(payload.get("program_subtitle", current["program_subtitle"])).strip() or current["program_subtitle"]

    incoming_levels = {lvl.get("id"): lvl for lvl in payload.get("levels", [])}
    for level in current.get("levels", []):
        upd = incoming_levels.get(level["id"])
        if not upd:
            continue
        inc_courses = {c.get("id"): c for c in upd.get("courses", [])}
        for course in level.get("courses", []):
            cu = inc_courses.get(course["id"])
            if not cu:
                continue
            course["title"] = str(cu.get("title", course["title"])).strip() or course["title"]
            course["skill_area"] = str(cu.get("skill_area", course["skill_area"])).strip() or course["skill_area"]
            course["url"] = _normalize_url(cu.get("url", ""))
            course["what_you_learn"] = str(cu.get("what_you_learn", course.get("what_you_learn", ""))).strip()
            course["why_onix"] = str(cu.get("why_onix", course.get("why_onix", ""))).strip()
            try:
                course["hours"] = float(cu.get("hours", course.get("hours", 1.0)))
            except (TypeError, ValueError):
                pass

        for key in ("mcq_assessment", "role_play"):
            if key in upd and isinstance(upd[key], dict):
                level[key]["title"] = str(upd[key].get("title", level[key]["title"])).strip() or level[key]["title"]
                level[key]["description"] = str(upd[key].get("description", level[key].get("description", ""))).strip()
                level[key]["url"] = _normalize_url(upd[key].get("url", ""))

    if "extra_courses" in payload and isinstance(payload["extra_courses"], dict):
        ex_in = payload["extra_courses"]
        current["extra_courses"]["enabled"] = bool(ex_in.get("enabled", True))
        inc_ex = {c.get("id"): c for c in ex_in.get("courses", [])}
        for course in current["extra_courses"].get("courses", []):
            cu = inc_ex.get(course["id"])
            if not cu:
                continue
            course["title"] = str(cu.get("title", course["title"])).strip() or course["title"]
            course["url"] = _normalize_url(cu.get("url", ""))
            course["what_you_learn"] = str(cu.get("what_you_learn", course.get("what_you_learn", ""))).strip()
            course["why_onix"] = str(cu.get("why_onix", course.get("why_onix", ""))).strip()

    synced, sync_msg = save_curriculum(current)
    msg = (
        "All links saved permanently to GitHub Cloud Storage!"
        if synced
        else "Links saved! (Add GITHUB_TOKEN in Render Env or use Backup JSON to keep across deploys.)"
    )
    return jsonify({"ok": True, "message": msg, "synced": synced, "sync_msg": sync_msg, "curriculum": current})


@app.route("/api/admin/backup-json", methods=["GET"])
@admin_required
def admin_backup_json():
    """Download curriculum.json backup file."""
    data = json.dumps(load_curriculum(), indent=2, ensure_ascii=False).encode("utf-8")
    from io import BytesIO
    filename = f"Onix_Learning_Path_Links_{datetime.now(IST).strftime('%Y%m%d_%H%M')}.json"
    return send_file(
        BytesIO(data),
        as_attachment=True,
        download_name=filename,
        mimetype="application/json",
    )


@app.route("/api/admin/restore-json", methods=["POST"])
@admin_required
def admin_restore_json():
    """Restore curriculum links from a JSON backup."""
    payload = request.get_json(silent=True) or {}
    if not isinstance(payload, dict) or not payload.get("levels"):
        return jsonify({"ok": False, "error": "Invalid backup JSON format."}), 400
    synced, sync_msg = save_curriculum(payload)
    return jsonify({
        "ok": True,
        "synced": synced,
        "sync_msg": sync_msg,
        "message": "Links restored from backup!" + (" Synced to cloud!" if synced else ""),
        "curriculum": payload,
    })


@app.route("/api/admin/add-course", methods=["POST"])
@admin_required
def admin_add_course():
    """Add a new course card to a specific level or Extra catalog."""
    data = request.get_json(silent=True) or {}
    target_level = str(data.get("level_id", "101")).strip()
    title = str(data.get("title", "")).strip()
    if not title:
        return jsonify({"ok": False, "error": "Course title is required."}), 400

    try:
        hours = float(data.get("hours") or 2.0)
    except (TypeError, ValueError):
        hours = 2.0

    new_course = {
        "id": f"c_{uuid.uuid4().hex[:8]}",
        "title": title,
        "skill_area": str(data.get("skill_area") or "Consultative selling").strip(),
        "instructor": str(data.get("instructor") or "Udemy Business").strip(),
        "rating": str(data.get("rating") or "Udemy Business").strip(),
        "hours": hours,
        "what_you_learn": str(data.get("what_you_learn") or "").strip(),
        "why_onix": str(data.get("why_onix") or "").strip(),
        "url": _normalize_url(str(data.get("url") or "")),
    }

    current = load_curriculum()
    if target_level == "Extra":
        current["extra_courses"]["courses"].append(new_course)
    else:
        matched = next((lvl for lvl in current["levels"] if lvl["id"] == target_level), None)
        if not matched:
            return jsonify({"ok": False, "error": "Target level not found."}), 404
        matched["courses"].append(new_course)

    save_curriculum(current)
    return jsonify({"ok": True, "course": new_course, "curriculum": current})


@app.route("/api/admin/delete-course", methods=["POST"])
@admin_required
def admin_delete_course():
    """Remove a course card by course_id."""
    data = request.get_json(silent=True) or {}
    course_id = str(data.get("course_id", "")).strip()
    current = load_curriculum()
    removed = False

    for lvl in current["levels"]:
        before = len(lvl["courses"])
        lvl["courses"] = [c for c in lvl["courses"] if c.get("id") != course_id]
        if len(lvl["courses"]) < before:
            removed = True

    before_ex = len(current["extra_courses"]["courses"])
    current["extra_courses"]["courses"] = [c for c in current["extra_courses"]["courses"] if c.get("id") != course_id]
    if len(current["extra_courses"]["courses"]) < before_ex:
        removed = True

    if not removed:
        return jsonify({"ok": False, "error": "Course not found."}), 404

    save_curriculum(current)
    return jsonify({"ok": True, "curriculum": current})


@app.route("/api/admin/reports", methods=["GET"])
@admin_required
def admin_reports():
    """Return all course feedback, improvement suggestions, and summary metrics."""
    feedbacks = _query_all("SELECT * FROM course_feedback ORDER BY id DESC")
    suggestions = _query_all("SELECT * FROM program_suggestions ORDER BY id DESC")

    total = len(feedbacks)
    yes_count = sum(1 for f in feedbacks if f["is_relevant"] == "Yes")
    no_count = sum(1 for f in feedbacks if f["is_relevant"] == "No")
    ratings = [int(f["rating"]) for f in feedbacks if f["rating"]]
    avg_rating = round(sum(ratings) / len(ratings), 2) if ratings else 0
    relevance_pct = round((yes_count / total) * 100, 1) if total else 0

    return jsonify(
        {
            "ok": True,
            "summary": {
                "total_feedback": total,
                "yes_count": yes_count,
                "no_count": no_count,
                "relevance_pct": relevance_pct,
                "avg_rating": avg_rating,
                "total_suggestions": len(suggestions),
            },
            "feedbacks": feedbacks,
            "suggestions": suggestions,
        }
    )


@app.route("/api/admin/export-excel", methods=["GET"])
@admin_required
def admin_export_excel():
    """Download formatted Excel report of all feedback and suggestions."""
    feedbacks = _query_all("SELECT * FROM course_feedback ORDER BY id DESC")
    suggestions = _query_all("SELECT * FROM program_suggestions ORDER BY id DESC")
    curriculum = load_curriculum()
    workbook_io = build_feedback_workbook(feedbacks, suggestions, curriculum)
    filename = f"Onix_Sales_Learning_Feedback_{datetime.now(IST).strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(
        workbook_io,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/api/admin/sync-render", methods=["POST"])
@admin_required
def admin_sync_render():
    """Push curriculum updates from local server to GitHub so Render auto-deploys."""
    if not (BASE_DIR / ".git").exists():
        return jsonify(
            {
                "ok": False,
                "error": "Git repository not present in this environment (likely already running on Render).",
            }
        ), 400

    try:
        subprocess.run(["git", "add", "data/curriculum.json"], cwd=BASE_DIR, check=True, capture_output=True, text=True)
        diff = subprocess.run(["git", "diff", "--cached", "--quiet"], cwd=BASE_DIR)
        if diff.returncode != 0:
            commit_msg = f"Update learning path links ({now_ist_str()})"
            subprocess.run(["git", "commit", "-m", commit_msg], cwd=BASE_DIR, check=True, capture_output=True, text=True)
        push = subprocess.run(["git", "push", "origin", "main"], cwd=BASE_DIR, capture_output=True, text=True)
        if push.returncode != 0:
            return jsonify({"ok": False, "error": push.stderr or push.stdout or "Git push failed."}), 500
        return jsonify(
            {
                "ok": True,
                "message": "Links committed and pushed to GitHub! Render auto-deploy has been triggered.",
            }
        )
    except Exception as exc:  # noqa: BLE001
        return jsonify({"ok": False, "error": str(exc)}), 500


init_db()
bootstrap_cloud_state()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", "4000"))
    app.run(host="0.0.0.0", port=port, debug=False)
