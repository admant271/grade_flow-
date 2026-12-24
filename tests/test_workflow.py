"""Synthetic fixtures only. No real inbox or student files."""
import importlib.util
import io
from email import policy
from email.parser import BytesParser
from pypdf import PdfReader, PdfWriter
import re
import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]


def sandbox(folder):
    # Import from a disposable directory so startup cannot touch live files,
    # local mail settings, or an existing delivery queue.
    shutil.copy(ROOT / "app.py", folder)
    shutil.copytree(ROOT / "static", folder / "static", ignore=shutil.ignore_patterns("pdfjs"))
    shutil.copytree(ROOT / "templates", folder / "templates")
    spec = importlib.util.spec_from_file_location("sandbox_app", folder / "app.py")
    module = importlib.util.module_from_spec(spec)
    with patch.dict(sys.modules, sandbox_app=module), patch("threading.Thread.start"):
        spec.loader.exec_module(module)
        module.initialize()
    module.app.config["TESTING"] = True
    module.MAIL_DRY_RUN = True
    module.current_term().worker_started = True  # tests claim jobs synchronously
    module.SAMPLE_PDF = folder / "test.pdf"
    writer = PdfWriter()
    writer.add_blank_page(595, 842)
    writer.write(module.SAMPLE_PDF)
    with module.app.app_context():
        db = module.get_db()
        db.executescript("""
            INSERT INTO assignments VALUES (1,1,6,'第06次作业','2026-11-13 23:59','A');
            INSERT INTO assignments VALUES (2,1,7,'第07次作业','2026-12-18 20:00','');
            INSERT INTO app_settings VALUES ('active_assignment_id','1');
        """)
        for n in range(1, 8):
            name = f"样例学生{n}"
            db.execute("INSERT INTO students(id,student_no,name,email,group_name) VALUES(?,?,?,?,?)",
                       (n, f"TEST-00{n}", name, f"test{n}@example.invalid", "B" if n == 7 else "A"))
            db.execute("INSERT INTO enrollments(course_id,student_id) VALUES(1,?)", (n,))
            if n in (4, 5, 6):
                continue
            db.execute("""INSERT INTO submissions
                (id,assignment_id,student_id,original_filename,stored_path,submitted_at,size)
                VALUES (?,1,?,?,?,?,?)""",
                       (n, n, f"TEST-00{n}_{name}_高数06.pdf", str(module.SAMPLE_PDF),
                        "2026-11-14 12:00" if n == 3 else "2026-11-12 13:30", module.SAMPLE_PDF.stat().st_size))
        db.executescript("""
            INSERT INTO grades VALUES(1,1,2,'A+','原评语','2026-11-13 12:00:00');
            INSERT INTO grades VALUES(2,1,4,'B','','2026-11-13 12:00:00');
            INSERT INTO submissions SELECT 8,2,2,'other.pdf',stored_path,submitted_at,size,status,source
                FROM submissions WHERE id=2;
            INSERT INTO grades VALUES(3,2,2,'C','另一份','2026-12-13 13:00:00');
        """)
    return module


class Workflow(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.m = sandbox(Path(temp.name))
        self.client = self.m.app.test_client()
        for target in ("smtplib.SMTP_SSL", "imaplib.IMAP4_SSL"):
            mock = patch(target, side_effect=AssertionError("unexpected network access"))
            mock.start()
            self.addCleanup(mock.stop)

    def version(self, n):
        html = self.client.get(f"/grade/{n}").get_data(as_text=True)
        return re.search(r'name="version" value="([^"]+)"', html)[1]

    def test_queue_wrap_and_completion(self):
        for n, target in [(3, "/grade/1"), (1, "/teacher?resume=1")]:
            result = self.client.post(f"/grade/{n}", data={
                "version": self.version(n), "grade": "A", "comment": "通过", "action": "next"})
            self.assertEqual(result.location, target)
        with self.m.app.app_context():
            self.assertEqual(self.m.get_grade(2, 1)["grade"], "A+")
            self.assertEqual(self.m.get_grade(1, 1)["comment"], "通过")

    def test_stale_grade_and_replacement(self):
        form = {"grade": "B", "version": self.version(1)}
        self.client.post("/grade/1", data=form)
        form.update(grade="C", comment="保留草稿")
        result = self.client.post("/grade/1", data=form, follow_redirects=True)
        self.assertEqual(result.status_code, 409)
        self.assertIn("本次修改未保存", result.get_data(as_text=True))
        self.assertIn("保留草稿", result.get_data(as_text=True))
        old = self.version(3)
        with self.m.app.app_context(), self.m.get_db() as db:
            db.execute("UPDATE submissions SET size=size+1 WHERE id=3")
        self.client.post("/grade/3", data={"version": old, "grade": "A"})
        with self.m.app.app_context():
            self.assertIsNone(self.m.get_grade(3, 1))
            self.assertEqual(self.m.get_grade(1, 1)["grade"], "B")

    def test_noop_preserves_timestamp(self):
        self.client.post("/grade/2", data={
            "version": self.version(2), "grade": "A+", "comment": "原评语"})
        with self.m.app.app_context():
            self.assertEqual(self.m.get_grade(2, 1)["graded_at"], "2026-11-13 12:00:00")

    def test_group_and_export(self):
        with self.m.app.app_context():
            stats = self.m.get_stats(self.m.get_roster(), self.m.get_feedback_map())
            self.assertEqual([stats[k] for k in ("total","submitted","graded","pending","missing","feedback_needed")],
                             [6, 4, 2, 2, 2, 1])
            book = load_workbook(self.m.build_xlsx())
            self.assertEqual(book.active.max_row, 7)
            self.assertEqual(book["未交名单"].max_row, 3)
            book.close()
        for path in ["/", "/teacher", "/collect", "/pending", "/feedback/batch", "/email/2"]:
            self.assertEqual(self.client.get(path).status_code, 200)
        self.assertEqual(self.client.get("/grade/7").status_code, 302)
        self.assertEqual(self.client.get("/email/4").status_code, 302)
        self.assertEqual(self.client.post("/reset").status_code, 404)

    def test_web_grader(self):
        html = self.client.get("/grade/1").get_data(as_text=True)
        self.assertIn("ink.js", html)
        self.assertIn("data-document=", html)

    def test_stale_reminder_and_invalid_submission(self):
        result = self.client.post("/remind/preview", data={"assignment_id": "1", "student_ids": "5"})
        self.assertEqual(result.status_code, 200)
        self.client.post("/assignment/select", data={"assignment_id": "2"})
        result = self.client.post("/remind/send", data={"assignment_id": "1", "student_ids": "5"})
        self.assertEqual(result.location, "/teacher")
        self.assertEqual(self.client.get("/grade/1").location, "/teacher")

    def document(self, n):
        html = self.client.get(f"/grade/{n}").get_data(as_text=True)
        return re.search(r'data-document="([^"]+)"', html)[1]

    def test_empty_incremental_xref_can_save_and_export(self):
        # A scanner can append a trailer with /Prev but no new object entries.
        path = self.m.SAMPLE_PDF
        raw = path.read_bytes()
        prev = int(raw.rsplit(b"startxref", 1)[1].split()[0])
        empty = (b"xref\r\ntrailer\n<< /Prev %d >>\nstartxref\n%d\n%%%%EOF\n"
                 % (prev, len(raw)))
        path.write_bytes(raw + empty)
        key = self.document(1)
        strokes = {"1": [{"color": "red", "points": [[25, 40, 2], [32, 60, 3]]}]}
        saved = self.client.put("/api/ink/1", json={
            "document": key, "revision": 0, "pages": strokes})
        self.assertEqual(saved.json, {"revision": 1})
        self.assertEqual(self.client.get(f"/api/ink/1?document={key}").json["pages"], strokes)
        with self.client.get("/ink/1/preview.pdf") as response:
            pdf = PdfReader(io.BytesIO(response.data))
            self.assertEqual(len(pdf.pages), len(PdfReader(io.BytesIO(raw)).pages))
            self.assertIn(b"0.88 0.10 0.17 RG", pdf.pages[0].get_contents().get_data())
        self.assertEqual(path.read_bytes(), raw + empty)
        self.assertEqual(key, self.document(1))

    def test_unreadable_pdf_returns_specific_error(self):
        self.m.SAMPLE_PDF.write_bytes(b"%PDF-1.4\ntruncated")
        key = self.document(1)
        with self.assertLogs(self.m.app.logger, level="ERROR"):
            result = self.client.put("/api/ink/1", json={
                "document": key, "revision": 0, "pages": {"1": []}})
        self.assertEqual(result.status_code, 422)
        self.assertIn("PDF", result.json["error"])
        self.assertEqual(self.client.get(f"/api/ink/1?document={key}").json["revision"], 0)

    def test_ink_roundtrip_feedback_and_erase(self):
        key = self.document(2)
        raw = self.m.SAMPLE_PDF.read_bytes()
        payload = {"document": key, "revision": 0, "pages": {"1": [
            {"color": "red", "points": [[10, 20, 1], [30, 40, 4]]},
            {"color": "blue", "points": [[60, 70, 3]]},
        ]}}
        with self.m.app.app_context():
            db = self.m.get_db()
            self.m.log_email(db, None, 1, 2, "feedback", "test2@example.invalid", "", "", "sent")
            db.commit()
            self.assertEqual(self.m.get_feedback_map(1)[2]["state"], "sent")
        result = self.client.put("/api/ink/2", json=payload)
        self.assertEqual(result.json, {"revision": 1})
        self.assertEqual(self.client.get(f"/api/ink/2?document={key}").json["pages"], payload["pages"])
        self.assertEqual(self.client.put("/api/ink/2", json=payload).status_code, 409)
        with self.m.app.app_context():
            self.assertEqual(self.m.get_feedback_map(1)[2]["state"], "stale")
        with self.client.get("/email/2/download.eml") as mail:
            msg = BytesParser(policy=policy.default).parsebytes(mail.data)
            attachment = next(msg.iter_attachments()).get_payload(decode=True)
            stream = PdfReader(io.BytesIO(attachment)).pages[0].get_contents().get_data()
            self.assertIn(b"0.88 0.10 0.17 RG", stream)
            self.assertIn(b"0.10 0.33 0.86 RG", stream)
            self.assertIn(b"2.5000 w", stream)
        self.assertEqual(raw, self.m.SAMPLE_PDF.read_bytes())
        payload.update(revision=1, pages={"1": []})
        self.assertEqual(self.client.put("/api/ink/2", json=payload).json, {"revision": 2})
        with self.client.get("/final/2.pdf") as response:
            self.assertEqual(response.data, raw)

    def test_ink_replacement_and_assignment_guard(self):
        key = self.document(1)
        payload = {"document": key, "revision": 0, "pages": {"1": [
            {"color": "red", "points": [[15, 30, 2]]}
        ]}}
        self.assertEqual(self.client.put("/api/ink/1", json=payload).status_code, 200)
        with self.m.app.app_context(), self.m.get_db() as db:
            db.execute("UPDATE submissions SET submitted_at='2026-12-18 19:40' WHERE id=1")
        new = self.document(1)
        self.assertNotEqual(new, key)
        self.assertEqual(self.client.get(f"/api/ink/1?document={new}").json["pages"], {})
        self.assertEqual(self.client.put("/api/ink/1", json=payload).status_code, 409)
        self.client.post("/assignment/select", data={"assignment_id": "2"})
        self.assertEqual(self.client.get(f"/api/ink/1?document={new}").status_code, 409)

    def test_invalid_ink_does_not_overwrite(self):
        key = self.document(1)
        for pages in [{"-1": []}, {"9999": []}, {"1": [{"color":"green","points":[[0,0,1]]}]},
                      {"1": [{"color":"blue","points":[[0,0,-1]]}]}]:
            result = self.client.put("/api/ink/1", json={"document": key, "revision": 0, "pages": pages})
            self.assertEqual(result.status_code, 400)
        self.assertEqual(self.client.get(f"/api/ink/1?document={key}").json["revision"], 0)

    def test_feedback_bound_to_original_assignment(self):
        form = {"assignment_id": "1", "student_ids": "2"}
        for _ in range(2):
            self.client.post("/feedback/batch/send", data=form)
        self.client.post("/assignment/select", data={"assignment_id": "2"})
        self.client.post("/feedback/batch/send", data=form)
        job = self.m.claim_next_job()
        self.assertIsNone(self.m.claim_next_job())
        with patch.object(self.m, "send_one_message", return_value="dry-run") as send, patch("time.sleep"):
            self.m.process_job(job)
        msg = send.call_args.args[1]
        self.assertIn("第06次作业", msg["Subject"])
        self.assertIn("原评语", msg.get_body(("plain",)).get_content())
        self.assertIn("高数06", next(msg.iter_attachments()).get_filename())
        with self.m.app.app_context():
            self.assertEqual(self.m.get_feedback_map(1)[2]["state"], "none")
            self.assertEqual(self.m.get_db().execute("SELECT status FROM email_log").fetchone()[0], "dry-run")


if __name__ == "__main__":
    unittest.main()
