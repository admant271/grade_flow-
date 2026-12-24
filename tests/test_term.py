"""New term and discovery tests run without a real mailbox or live database."""
import io
import sqlite3
import tempfile
import unittest
from contextlib import closing
from email.message import EmailMessage
from pathlib import Path
from unittest.mock import MagicMock, patch

from openpyxl import Workbook, load_workbook

import roster
from test_workflow import sandbox


class TermTest(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.m = sandbox(self.root)
        self.client = self.m.app.test_client()
        for target in ("smtplib.SMTP_SSL", "imaplib.IMAP4_SSL"):
            mock = patch(target, side_effect=AssertionError("unexpected network access"))
            mock.start()
            self.addCleanup(mock.stop)

    def blank(self):
        with self.m.app.app_context():
            self.m.current_term().db.unlink()
            self.m.init_db()

    def test_first_launch_has_no_roster_or_mailbox(self):
        self.blank()
        page = self.client.get("/terms").get_data(as_text=True)
        self.assertIn("首次使用请创建学期", page)
        self.assertNotIn("沿用「", page)
        self.assertFalse(self.m.current_term().config.exists())
        self.assertEqual(self.m.current_term().stats(), (0, 0, None))
        self.assertTrue(self.client.get("/roster").cache_control.no_store)
        self.assertNotIn("term", self.client.get("/health").json)

    def test_directory(self):
        data = self.client.get("/api/interfaces").json
        self.assertEqual({r["endpoint"] for r in data}, set(self.m.directory.LABELS))
        self.assertEqual({r["method"] for r in data if r["endpoint"] == "ink_data"}, {"GET","PUT"})
        self.assertEqual(self.client.get("/interfaces").status_code, 200)
        self.assertEqual(self.client.post("/assignment/new", data={
            "seq_no":"6", "group_name":"B", "due_at":"2027-04-01T20:00"}).location, "/assignments")
        with self.m.app.app_context():
            self.assertEqual(self.m.get_assignment()["group_name"], "A")

    def test_empty_to_graded(self):
        self.blank()
        for page in ["/", "/interfaces", "/collect", "/roster", "/assignments"]:
            self.assertEqual(self.client.get(page).status_code, 200)
        self.assertEqual(self.client.get("/teacher").location, "/assignments")
        self.assertEqual(self.client.get("/api/ink/1").status_code, 409)
        student = dict(student_no="00012", name="学生甲", email="sample@example.invalid", group_name="A")
        self.client.post("/roster/save", data=student)
        with self.client.get("/roster.xlsx") as response:
            book = load_workbook(io.BytesIO(response.data))
            self.assertEqual(book.active["A2"].value, "00012")
            self.assertEqual(book.active.max_column, 5)
            book.close()
        form = dict(seq_no="1", group_name="A", due_at="2027-03-11T20:00", term_start="2027-03-01")
        self.assertEqual(self.client.post("/assignment/new", data=form).location, "/")
        self.client.post("/roster/remove", data=student)
        mail = EmailMessage()
        mail["From"] = student["email"]
        mail["Subject"] = "[1] 00012 学生甲"
        mail.add_attachment(self.m.SAMPLE_PDF.read_bytes(), maintype="application", subtype="pdf", filename="work.pdf")
        response = self.client.post("/collect/eml", data={"assignment_id":"1","eml":(io.BytesIO(mail.as_bytes()),"test.eml")})
        self.assertIn("已接收", response.get_data(as_text=True))
        import re
        page = self.client.get("/grade/1").get_data(as_text=True)
        version = re.search(r'name="version" value="([^"]+)"', page)[1]
        self.client.post("/grade/1", data={"version":version,"grade":"A","comment":"ok"})
        with self.client.get("/export/xlsx") as result:
            self.assertEqual(result.status_code, 200)
            sheet = load_workbook(io.BytesIO(result.data)).active
            self.assertIn("A", [cell.value for cell in sheet[2]])
        with self.m.app.app_context():
            self.assertEqual(self.m.get_assignment()["seq_no"], 1)
            self.assertEqual(self.m.term_start(), "2027-03-01")
            self.m.init_db()
            self.assertEqual(len(self.m.get_all_assignments()), 1)
        client = MagicMock()
        client.uid.return_value = ("OK", [b""])
        with self.m.app.app_context(), patch.object(self.m, "imap_configured", return_value=True), patch.object(self.m, "open_imap_client", return_value=client):
            self.m.collect_imap_messages(True)
            client.uid.assert_called_once_with("SEARCH", None, "ALL SINCE 01-Mar-2027")

    def test_import_is_atomic(self):
        self.blank()
        def upload(second):
            book = Workbook()
            book.active.append(roster.HEADERS)
            book.active.append(["001","学生甲","甲班","a@example.invalid","A"])
            book.active.append(["002","学生乙","甲班",second,"B"])
            stream = io.BytesIO()
            book.save(stream)
            stream.seek(0)
            return self.client.post("/roster/import",data={"file":(stream,"roster.xlsx")})
        upload("a@example.invalid")
        with self.m.app.app_context():
            self.assertEqual(roster.summary(self.m.get_db())["total"], 0)
        upload("b@example.invalid")
        with self.m.app.app_context():
            self.assertEqual(roster.summary(self.m.get_db())["total"], 2)
            self.assertEqual(self.m.get_db().execute("SELECT COUNT(*) FROM enrollments").fetchone()[0], 2)
        self.client.post("/roster/save", data={"student_no":"001","name":"学生甲","edit":"1","email":"new@example.invalid","group_name":"B"})
        self.assertIn("new@example.invalid", self.client.get("/roster?edit=001").get_data(as_text=True))

    def create_semester(self, name="2027 春", source="main", path=""):
        result = self.client.post(path + "/terms", data=dict(
            name=name, source=source, term_start="2027-02-21"))
        self.assertEqual(result.status_code, 303)
        self.assertRegex(result.location, r"^/t/[a-f0-9]{16}/$")
        return result.location.rstrip("/")

    def test_term_switch_and_restart(self):
        from semesters import Semesters
        with self.m.app.app_context(), self.m.get_db() as db:
            db.execute("UPDATE students SET note='private',class_name='一班'")
        prefix = self.create_semester()
        home = self.client.get(prefix + "/").get_data(as_text=True)
        self.assertIn("已创建并打开", home)
        self.assertIn(f'href="{prefix}/terms"', home)
        self.assertIn(f'href="{prefix}/roster"', home)
        self.assertIn('value="2027-02-21"', self.client.get(prefix + "/assignments").get_data(as_text=True))
        self.assertIn('href="/"', self.client.get(prefix + "/terms").get_data(as_text=True))
        self.assertIn('2027 春', self.client.get("/terms").get_data(as_text=True))
        self.assertTrue(all(r["path"].startswith(prefix + "/") for r in self.client.get(prefix + "/api/interfaces").json))
        restored = Semesters(self.root / "instance", "默认学期").items[prefix.split("/")[-1]]
        self.assertEqual(restored.name, "2027 春")
        self.assertEqual(restored.stats(), (7, 0, "2027-02-21"))
        self.assertFalse(restored.config.exists())
        with closing(sqlite3.connect(restored.db)) as db:
            self.assertEqual(db.execute("SELECT COUNT(*) FROM students WHERE note='' AND class_name='一班'").fetchone()[0],7)
            for table in ("grades","grade_history","email_jobs","email_log","pending_emails","submissions","ink_pages"):
                self.assertEqual(db.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0],0)
        self.client.post(prefix + "/roster/remove",data={"student_no":"TEST-001"})
        self.assertEqual(restored.stats()[0], 6)
        self.assertEqual(self.m.current_term().stats()[:2], (7,2))
        self.assertEqual(self.client.get(prefix + "/teacher").location, prefix + "/assignments")
        form = dict(seq_no="1",group_name="",due_at="2027-03-11T20:00",term_start="2027-02-24")
        response = self.client.post(prefix + "/assignment/new",data=form,headers={"Origin":"http://localhost"})
        self.assertEqual(response.location, prefix + "/")
        self.assertEqual(restored.stats(), (6,1,"2027-02-24"))
        self.assertIn("第01次作业", self.client.get(prefix + "/").get_data(as_text=True))
        self.assertIn("第06次作业", self.client.get("/").get_data(as_text=True))
        self.assertEqual(self.client.get(prefix + "/api/ink/1").status_code,409)
        self.assertEqual(self.client.get("/grade/1").status_code,200)
        self.assertNotIn("test1@example.invalid",self.client.get(prefix + "/roster").get_data(as_text=True))
        self.assertIn("test1@example.invalid",self.client.get("/roster").get_data(as_text=True))

    def test_empty_duplicate_unknown_and_source(self):
        prefix = self.create_semester("2027 秋","empty")
        self.assertIn("建立课程名单",self.client.get(prefix+"/").get_data(as_text=True))
        self.assertIn('value="empty" selected', self.client.get(prefix+"/terms").get_data(as_text=True))
        for name, source in [("  2027   秋 ", "main"), (" ","main"), ("test","../../outside")]:
            response = self.client.post(prefix+"/terms",data=dict(name=name,source=source,term_start="2027-01-10"))
            self.assertEqual(response.location, prefix+"/terms")
        self.assertEqual(len(self.m.terms.items),2)
        self.assertEqual(self.client.get("/t/unknown/roster").status_code,404)
        self.assertEqual(self.client.post("/t/unknown/terms").status_code,404)
        self.client.post(prefix + "/roster/save",data=dict(student_no="001",name="乙",email="e@example.invalid"))
        other = self.create_semester("2028 春",prefix.split("/")[-1],prefix)
        self.assertIn("e@example.invalid",self.client.get(other+"/roster").get_data(as_text=True))
        self.assertNotIn("test1@example.invalid",self.client.get(other+"/roster").get_data(as_text=True))

    def test_separate_mail_and_jobs(self):
        prefix = self.create_semester()
        self.m.current_term().save_mail({"imap_user":"main@example.invalid","imap_password":"mock"})
        self.assertNotIn("main@example.invalid", self.client.get(prefix + "/collect").get_data(as_text=True))
        self.client.post(prefix + "/collect/imap-config",data=dict(imap_user="term@example.invalid",imap_password="fake"))
        self.assertIn("term@example.invalid", self.client.get(prefix + "/collect").get_data(as_text=True))
        self.assertEqual(self.m.current_term().mail["imap_user"],"main@example.invalid")
        target = self.m.terms.items[prefix.split("/")[-1]]
        self.assertEqual(target.mail["smtp_user"],"term@example.invalid")
        from concurrent.futures import ThreadPoolExecutor
        def probe():
            with patch.object(self.m, "claim_next_job", side_effect=StopIteration):
                with self.assertRaises(StopIteration):
                    self.m.worker_loop(target)
                return self.m.current_term().key
        with ThreadPoolExecutor(max_workers=1) as pool:
            self.assertEqual(pool.submit(probe).result(), target.key)
        self.assertEqual(self.m.current_term().key, "main")
