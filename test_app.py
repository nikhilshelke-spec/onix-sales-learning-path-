"""Automated verification suite for Onix Sales Learning Path Portal."""

from io import BytesIO
from pathlib import Path
import tempfile
import shutil

from openpyxl import load_workbook

import os
os.environ["SKIP_CLOUD_SYNC"] = "1"

import app as portal_app


def run_tests() -> None:
    tmp_dir = Path(tempfile.mkdtemp(prefix="onix_test_"))
    orig_db = portal_app.DB_PATH
    orig_cur = portal_app.CURRICULUM_PATH
    try:
        shutil.copy(orig_cur, tmp_dir / "curriculum.json")
        portal_app.DB_PATH = tmp_dir / "test_portal.db"
        portal_app.CURRICULUM_PATH = tmp_dir / "curriculum.json"
        portal_app.init_db()

        client = portal_app.app.test_client()

        # 1. Associate page renders and has NO admin links
        res = client.get("/")
        assert res.status_code == 200
        html = res.get_data(as_text=True)
        assert "Cloud to <span>Close</span>" in html
        assert "The Onix Sales Team Learning Path" in html
        assert "Your Self-Paced Path to Enterprise Deal Mastery" not in html
        assert "Your 10-Week Roadmap" in html
        assert "Open Course" in html
        assert "Course Link Pending" not in html
        assert "Wingspan 2.0" in html
        assert "Created by" in html and "Onix L&amp;D Team" in html
        assert "/admin" not in html, "Associate view must NEVER expose /admin links!"
        assert "101" in html and "201" in html and "301" in html

        # 1b. Ping keep-alive endpoint
        ping_res = client.get("/ping")
        assert ping_res.status_code == 200
        assert ping_res.get_json()["status"] == "ok"

        # 2. Submit course feedback (Yes + 5 stars directly, no text required)
        fb_res = client.post(
            "/api/feedback",
            json={
                "course_id": "c101_1",
                "is_relevant": "Yes",
                "rating": 5,
                "associate_name": "Test Seller",
                "associate_email": "test.seller@onixnet.com",
            },
        )
        assert fb_res.status_code == 200
        assert fb_res.get_json()["ok"] is True

        # 3. Submit course feedback (No)
        fb_no = client.post(
            "/api/feedback",
            json={
                "course_id": "c201_2",
                "is_relevant": "No",
                "relevance_reason": "Already proficient on LinkedIn outreach.",
                "associate_name": "Test Seller",
                "associate_email": "test.seller@onixnet.com",
            },
        )
        assert fb_no.status_code == 200

        # 4. Submit improvement suggestion
        sug_res = client.post(
            "/api/suggestions",
            json={
                "area": "101 Foundation",
                "suggestion": "Add a quick cheat sheet for Teradata migration questions.",
                "associate_name": "Test Seller",
                "associate_email": "test.seller@onixnet.com",
            },
        )
        assert sug_res.status_code == 200

        # 5. Unauthorized admin API access blocked
        assert client.get("/api/admin/reports").status_code == 401
        assert client.get("/api/admin/export-excel").status_code == 401

        # 6. Admin login
        login_res = client.post("/admin", data={"password": portal_app.ADMIN_PASSWORD}, follow_redirects=True)
        assert login_res.status_code == 200
        admin_html = login_res.get_data(as_text=True)
        assert "L&amp;D Admin Portal" in admin_html
        assert "Employee-Only Share Link" not in admin_html
        assert "Onix Corporate Theme" not in admin_html

        # 7. Admin updates links
        cur_data = portal_app.load_curriculum()
        cur_data["levels"][0]["courses"][0]["url"] = "https://onix.udemy.com/course/practical-sales"
        cur_data["levels"][0]["mcq_assessment"]["url"] = "https://forms.gle/test101mcq"
        cur_data["levels"][0]["role_play"]["url"] = "https://onix.udemy.com/role-play/101"

        upd_res = client.post("/api/admin/curriculum", json=cur_data)
        assert upd_res.status_code == 200
        assert upd_res.get_json()["ok"] is True

        # Verify updated links appear on Associate page
        updated_html = client.get("/").get_data(as_text=True)
        assert "https://onix.udemy.com/course/practical-sales" in updated_html
        assert "https://forms.gle/test101mcq" in updated_html
        assert "https://onix.udemy.com/role-play/101" in updated_html

        # 8. Admin reports JSON
        rep_res = client.get("/api/admin/reports")
        assert rep_res.status_code == 200
        rep_json = rep_res.get_json()
        assert rep_json["summary"]["total_feedback"] == 2
        assert rep_json["summary"]["total_suggestions"] == 1

        # 9. Admin Excel Export
        xls_res = client.get("/api/admin/export-excel")
        assert xls_res.status_code == 200
        wb = load_workbook(BytesIO(xls_res.data))
        assert wb.sheetnames == ["Summary & Course Metrics", "Course Feedback Details", "Improvement Suggestions"]
        assert wb["Course Feedback Details"].max_row == 3
        assert wb["Improvement Suggestions"].max_row == 2

        print("ALL TESTS PASSED!")
    finally:
        portal_app.DB_PATH = orig_db
        portal_app.CURRICULUM_PATH = orig_cur
        shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    run_tests()
