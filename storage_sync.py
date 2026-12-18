"""Persistent cloud storage sync using a dedicated GitHub data branch (live-data)."""

from __future__ import annotations

import base64
import json
import os
import sqlite3
import threading
from pathlib import Path

import requests

GITHUB_REPO = os.environ.get("GITHUB_REPO", "nikhilshelke-spec/onix-sales-learning-path-").strip()
GITHUB_DATA_BRANCH = os.environ.get("GITHUB_DATA_BRANCH", "live-data").strip()
_SYNC_LOCK = threading.Lock()


def get_github_token() -> str:
    """Return configured GitHub token if available."""
    return os.environ.get("GITHUB_TOKEN", "").strip()


def is_cloud_sync_enabled() -> bool:
    """Return True when GITHUB_TOKEN is configured for persistent writes."""
    return bool(get_github_token())


def _headers() -> dict[str, str]:
    headers = {
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }
    token = get_github_token()
    if token:
        headers["Authorization"] = f"Bearer {token}"
    return headers


def pull_file_from_github(repo_path: str) -> bytes | None:
    """Fetch a file from the live-data branch on GitHub."""
    if not GITHUB_REPO:
        return None
    try:
        url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{repo_path}"
        resp = requests.get(
            url,
            params={"ref": GITHUB_DATA_BRANCH},
            headers=_headers(),
            timeout=10,
        )
        if resp.status_code == 200:
            payload = resp.json()
            encoded = payload.get("content", "")
            if encoded:
                return base64.b64decode(encoded)
    except Exception:  # noqa: BLE001
        pass
    return None


def push_file_to_github(repo_path: str, content_bytes: bytes, message: str) -> tuple[bool, str]:
    """Create or update a file on the live-data branch via GitHub Contents API."""
    token = get_github_token()
    if not token or not GITHUB_REPO:
        return False, "GITHUB_TOKEN not configured"

    with _SYNC_LOCK:
        url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{repo_path}"
        try:
            existing_sha = None
            get_resp = requests.get(
                url,
                params={"ref": GITHUB_DATA_BRANCH},
                headers=_headers(),
                timeout=10,
            )
            if get_resp.status_code == 200:
                existing_sha = get_resp.json().get("sha")

            body: dict[str, object] = {
                "message": message,
                "content": base64.b64encode(content_bytes).decode("ascii"),
                "branch": GITHUB_DATA_BRANCH,
            }
            if existing_sha:
                body["sha"] = existing_sha

            put_resp = requests.put(url, json=body, headers=_headers(), timeout=15)
            if put_resp.status_code in (200, 201):
                return True, "Synced to GitHub live-data branch"
            return False, f"GitHub API {put_resp.status_code}: {put_resp.text[:180]}"
        except Exception as exc:  # noqa: BLE001
            return False, str(exc)


def export_db_snapshot(db_path: Path) -> bytes:
    """Serialize feedback & suggestion rows from SQLite into JSON bytes."""
    with sqlite3.connect(db_path) as conn:
        conn.row_factory = sqlite3.Row
        feedbacks = [dict(r) for r in conn.execute("SELECT * FROM course_feedback ORDER BY id ASC").fetchall()]
        suggestions = [dict(r) for r in conn.execute("SELECT * FROM program_suggestions ORDER BY id ASC").fetchall()]
    snapshot = {"course_feedback": feedbacks, "program_suggestions": suggestions}
    return json.dumps(snapshot, indent=2, ensure_ascii=False).encode("utf-8")


def restore_db_snapshot_if_empty(db_path: Path) -> None:
    """Restore feedback & suggestion rows from live-data branch if local DB is empty."""
    raw = pull_file_from_github("feedback_data.json")
    if not raw:
        return
    try:
        snapshot = json.loads(raw.decode("utf-8"))
    except Exception:  # noqa: BLE001
        return

    feedbacks = snapshot.get("course_feedback", [])
    suggestions = snapshot.get("program_suggestions", [])
    if not feedbacks and not suggestions:
        return

    with sqlite3.connect(db_path) as conn:
        fb_count = conn.execute("SELECT COUNT(*) FROM course_feedback").fetchone()[0]
        sug_count = conn.execute("SELECT COUNT(*) FROM program_suggestions").fetchone()[0]

        if fb_count == 0 and feedbacks:
            for r in feedbacks:
                conn.execute(
                    """
                    INSERT INTO course_feedback (
                        associate_name, associate_email, level_code, course_id,
                        course_title, is_relevant, relevance_reason, rating, created_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        r.get("associate_name", ""),
                        r.get("associate_email", ""),
                        r.get("level_code", ""),
                        r.get("course_id", ""),
                        r.get("course_title", ""),
                        r.get("is_relevant", "Yes"),
                        r.get("relevance_reason", ""),
                        r.get("rating"),
                        r.get("created_at", ""),
                    ),
                )

        if sug_count == 0 and suggestions:
            for s in suggestions:
                conn.execute(
                    """
                    INSERT INTO program_suggestions (
                        associate_name, associate_email, area, suggestion, created_at
                    ) VALUES (?, ?, ?, ?, ?)
                    """,
                    (
                        s.get("associate_name", ""),
                        s.get("associate_email", ""),
                        s.get("area", "General"),
                        s.get("suggestion", ""),
                        s.get("created_at", ""),
                    ),
                )
        conn.commit()
