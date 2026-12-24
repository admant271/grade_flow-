from __future__ import annotations

import io
import hashlib
import secrets
import imaplib
import json
import os
import re
import shutil
import smtplib
import sqlite3
import sys
import tempfile
import threading
import time
import zipfile
from datetime import datetime
from email import policy
from email.header import decode_header, make_header
from email.message import EmailMessage
from email.parser import BytesParser
from email.utils import formataddr, formatdate, make_msgid, parseaddr, parsedate_to_datetime
from pathlib import Path

from flask import (
    Flask,
    flash,
    g,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    url_for,
)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pypdf.errors import PyPdfError

import grading
import ink
import mimetypes
import database
import directory
import roster
from semesters import Semesters


BASE_DIR = Path(__file__).resolve().parent
HOME = BASE_DIR / "instance"
PORT = int(os.getenv("GRADEFLOW_PORT") or 8765)
terms = Semesters(HOME, "默认学期")
INSTANCE = hashlib.sha256(str(HOME).encode()).hexdigest()[:16]
current_term = terms.current.get

mimetypes.add_type("text/javascript", ".mjs")
mimetypes.add_type("application/wasm", ".wasm")
app = Flask(__name__)
app.secret_key = secrets.token_bytes(32)
app.config["SESSION_COOKIE_NAME"] = f"gradeflow_{PORT}"
app.config["TRUSTED_HOSTS"] = ["localhost", "127.0.0.1"]
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

COURSE = "高数"

MAIL_DRY_RUN = os.getenv("GRADEFLOW_MAIL_DRY_RUN", "").strip() == "1"

GRADES = grading.GRADES
FEEDBACK_STATE_LABELS = {
    "sent": ("已反馈", "badge-green"),
    "stale": ("批改已更新·待重发", "badge-amber"),
    "queued": ("排队发送中", "badge-blue"),
    "failed": ("反馈失败", "badge-red"),
    "none": ("未反馈", "badge-amber"),
}
GRADE_COLORS = {
    "A+": {"bg": "#dcfce7", "fg": "#166534", "line": "#22c55e"},
    "A": {"bg": "#d1fae5", "fg": "#047857", "line": "#10b981"},
    "B": {"bg": "#dbeafe", "fg": "#1d4ed8", "line": "#3b82f6"},
    "C": {"bg": "#ffedd5", "fg": "#c2410c", "line": "#f97316"},
    "未交": {"bg": "#fee2e2", "fg": "#b91c1c", "line": "#ef4444"},
    "免交": {"bg": "#e5e7eb", "fg": "#4b5563", "line": "#9ca3af"},
    "未批": {"bg": "#fef3c7", "fg": "#92400e", "line": "#f59e0b"},
}

# Templates for manually replying to a quarantined submission.  The template
# is picked from pending_emails.reason so the teacher only confirms and sends.
# `summary` is shown in the email; `attachment_hint` replaces step 3 of the
# resend checklist.  Templates with needs_resend=False explain that no resend
# is needed (wrong group / wrong course / duplicate / older mail).
PENDING_REPLY_TEMPLATES: dict[str, dict] = {
    "qq_big": {
        "label": "QQ 超大附件",
        "summary": "你发的是 QQ 超大附件，系统读不到文件。",
        "attachment_hint": "1 个 PDF，普通附件；不要发超大附件、网盘链接或提取码",
        "needs_resend": True,
        "closing": "",
    },
    "no_pdf": {
        "label": "没有 PDF 附件",
        "summary": "邮件里没有 PDF 附件。",
        "attachment_hint": "作业 PDF，普通附件；正文里写内容不算提交",
        "needs_resend": True,
        "closing": "只收 PDF，不收压缩包。",
    },
    "bad_pdf": {
        "label": "附件不是有效 PDF",
        "summary": "附件不是有效 PDF，系统读不了。",
        "attachment_hint": "重新导出的 PDF；手机拍照的先合成一个 PDF",
        "needs_resend": True,
        "closing": "Word、图片、压缩包一律不收，只收 PDF。",
    },
    "too_large": {
        "label": "PDF 超过大小上限",
        "summary": "附件超过 {max_mb} MB，系统收不了。",
        "attachment_hint": "压到 {max_mb} MB 以内的 PDF",
        "needs_resend": True,
        "closing": "扫描件降低分辨率重新导出。",
    },
    "unknown_sender": {
        "label": "发件邮箱不在名单",
        "summary": "发件邮箱不在名单里，系统确认不了身份。",
        "attachment_hint": "1 个 PDF，普通附件",
        "needs_resend": True,
        "closing": "换过邮箱或新加的，回复邮件写清学号和姓名，不要反复重发。",
    },
    "wrong_seq": {
        "label": "作业次数不一致",
        "summary": "主题里的作业次数不对（本次收第 {seq} 次）。",
        "attachment_hint": "1 个 PDF，普通附件",
        "needs_resend": True,
        "closing": "主题改成 [第{seq:02d}次作业] 学号 姓名。",
    },
    "not_in_group": {
        "label": "不在本次应交组",
        "summary": "本次收 {group} 组作业，你不在这一组。",
        "attachment_hint": "",
        "needs_resend": False,
        "closing": "分组有误就回复邮件说明学号和姓名，不要反复重发。",
    },
    "wrong_course": {
        "label": "不是高数作业",
        "summary": "这个邮箱只收高数作业。",
        "attachment_hint": "",
        "needs_resend": False,
        "closing": "发错邮箱的不用管这封。",
    },
    "duplicate": {
        "label": "重复邮件",
        "summary": "同一份作业已经收到过，这封是重复邮件，不用再发。",
        "attachment_hint": "",
        "needs_resend": False,
        "closing": "这封才是最终版本就回复邮件说明。",
    },
    "older": {
        "label": "比已有提交更早",
        "summary": "系统里已经有更晚的提交，这封较旧的没有覆盖，不用再发。",
        "attachment_hint": "",
        "needs_resend": False,
        "closing": "这封才是最终版本就回复邮件说明。",
    },
    "other": {
        "label": "其他提交问题",
        "summary": "这封邮件没有通过自动校验。",
        "attachment_hint": "1 个 PDF，普通附件",
        "needs_resend": True,
        "closing": "按要求重发后仍未登记，回复邮件说明。",
    },
}

PENDING_TEMPLATE_KEYWORDS: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("qq_big", ("超大附件",)),
    ("bad_pdf", ("不是有效 PDF",)),
    ("too_large", ("超过", "MB")),
    ("unknown_sender", ("不在名单",)),
    ("wrong_seq", ("主题写的是第",)),
    ("not_in_group", ("不在本次应交组",)),
    ("wrong_course", ("只收高数",)),
    ("duplicate", ("重复邮件",)),
    ("older", ("更晚提交", "未覆盖")),
    ("no_pdf", ("没有 PDF",)),
)


# ---------------------------------------------------------------------------
# database
# ---------------------------------------------------------------------------


def get_db() -> sqlite3.Connection:
    if "db" not in g:
        con = sqlite3.connect(current_term().db)
        con.row_factory = sqlite3.Row
        con.execute("PRAGMA foreign_keys = ON")
        g.db = con
    return g.db


@app.teardown_appcontext
def close_db(_exc=None):
    con = g.pop("db", None)
    if con is not None:
        con.close()


def init_db() -> None:
    con = get_db()
    database.create_tables(con)
    with con:
        if not con.execute("SELECT 1 FROM teachers").fetchone():
            con.execute("INSERT INTO teachers (name,email) VALUES (?,?)",
                        ("助教", "teacher@example.invalid"))
        con.execute("INSERT OR IGNORE INTO courses (name,code) VALUES (?, 'gaoshu')", (COURSE,))
        database.enroll_all(con)


# ---------------------------------------------------------------------------
# query helpers
# ---------------------------------------------------------------------------


def get_teacher() -> sqlite3.Row:
    return get_db().execute("SELECT * FROM teachers ORDER BY id LIMIT 1").fetchone()


def get_active_assignment_id() -> int | None:
    # Hold the assignment fixed for each request and each queued message.
    if "assignment_id" in g:
        return g.assignment_id
    g.assignment_id = _selected_assignment_id()
    return g.assignment_id


def _selected_assignment_id() -> int | None:
    row = get_db().execute(
        "SELECT value FROM app_settings WHERE key='active_assignment_id'"
    ).fetchone()
    if row is not None:
        try:
            assignment_id = int(row["value"])
        except (TypeError, ValueError):
            assignment_id = 0
        exists = get_db().execute(
            "SELECT 1 FROM assignments WHERE id=?", (assignment_id,)
        ).fetchone()
        if exists:
            return assignment_id
    row = get_db().execute(
        "SELECT id FROM assignments ORDER BY seq_no DESC, id DESC LIMIT 1"
    ).fetchone()
    return row["id"] if row else None


def get_assignment() -> sqlite3.Row:
    assignment_id = get_active_assignment_id()
    return get_db().execute(
        """
        SELECT a.id, a.course_id, a.seq_no, printf('第%02d次作业', a.seq_no) AS title,
               a.due_at, a.group_name, c.name AS course_name, c.code AS course_code
        FROM assignments a JOIN courses c ON c.id = a.course_id
        WHERE a.id = ?
        """,
        (assignment_id,),
    ).fetchone()


def get_all_assignments() -> list[sqlite3.Row]:
    return get_db().execute(
        """
        SELECT a.id, a.course_id, a.seq_no, printf('第%02d次作业', a.seq_no) AS title,
               a.due_at, a.group_name, c.name AS course_name
        FROM assignments a JOIN courses c ON c.id = a.course_id
        ORDER BY a.seq_no DESC, a.id DESC
        """
    ).fetchall()


def get_submission(student_id: int, assignment_id: int) -> sqlite3.Row | None:
    return get_db().execute(
        "SELECT * FROM submissions WHERE student_id = ? AND assignment_id = ?",
        (student_id, assignment_id),
    ).fetchone()


def archive_and_delete_grade(
    con: sqlite3.Connection, assignment_id: int, student_id: int, reason: str
) -> None:
    """A genuinely new submission invalidates the old grade.

    Keep the old grade in grade_history so it can be inspected/recovered.
    """
    old = con.execute(
        "SELECT * FROM grades WHERE assignment_id=? AND student_id=?",
        (assignment_id, student_id),
    ).fetchone()
    if old is None:
        return
    con.execute(
        """
        INSERT INTO grade_history
            (assignment_id, student_id, grade, comment, graded_at,
             archived_at, reason)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (
            assignment_id,
            student_id,
            old["grade"],
            old["comment"],
            old["graded_at"],
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            reason,
        ),
    )
    con.execute(
        "DELETE FROM grades WHERE assignment_id=? AND student_id=?",
        (assignment_id, student_id),
    )


def get_grade(student_id: int, assignment_id: int) -> sqlite3.Row | None:
    return get_db().execute(
        "SELECT * FROM grades WHERE student_id = ? AND assignment_id = ?",
        (student_id, assignment_id),
    ).fetchone()


def get_roster() -> list[sqlite3.Row]:
    assignment = get_assignment()
    return get_db().execute(
        """
        SELECT s.*,
               sub.id AS submission_id, sub.original_filename, sub.stored_path,
               sub.submitted_at, sub.size,
               gr.grade, gr.comment, gr.graded_at
        FROM students s
        JOIN enrollments e ON e.student_id = s.id
        JOIN assignments a ON a.course_id = e.course_id AND a.id = ?
        LEFT JOIN submissions sub
               ON sub.student_id = s.id AND sub.assignment_id = a.id
        LEFT JOIN grades gr
               ON gr.student_id = s.id AND gr.assignment_id = a.id
        WHERE a.group_name = '' OR s.group_name = a.group_name
        ORDER BY s.student_no
        """,
        (assignment["id"],),
    ).fetchall()


def get_missing_students() -> list[sqlite3.Row]:
    assignment = get_assignment()
    return get_db().execute(
        """
        SELECT s.*
        FROM students s
        JOIN enrollments e ON e.student_id = s.id
        LEFT JOIN submissions sub
               ON sub.student_id = s.id AND sub.assignment_id = ?
        LEFT JOIN grades gr
               ON gr.student_id = s.id AND gr.assignment_id = ?
        WHERE e.course_id = ?
          AND sub.id IS NULL
          AND gr.id IS NULL
          AND (? = '' OR s.group_name = ?)
        ORDER BY s.student_no
        """,
        (
            assignment["id"],
            assignment["id"],
            assignment["course_id"],
            assignment["group_name"],
            assignment["group_name"],
        ),
    ).fetchall()


def _empty_feedback() -> dict:
    return {
        "state": "none",
        "label": FEEDBACK_STATE_LABELS["none"][0],
        "badge": FEEDBACK_STATE_LABELS["none"][1],
        "sent_count": 0,
        "last_sent_at": "",
        "queued_count": 0,
        "last_error": "",
        "graded_at": "",
        "needs_send": True,
    }


def parse_timestamp(value: str | None) -> datetime | None:
    """Parse the two timestamp shapes this app writes (with/without seconds)."""
    if not value:
        return None
    text = str(value).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S.%f", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def get_feedback_map(assignment_id: int | None = None) -> dict[int, dict]:
    """Per-student feedback state for one assignment.

    Derived from email_log (only successful feedback sends count as fed back)
    plus the background queue items.  States:
      sent   - the current grade has been fed back
      stale  - feedback exists, but the grade was changed afterwards
      queued - a feedback email is queued/sending right now
      failed - the latest attempt failed and nothing was sent since
      none   - graded, but never fed back
    """
    if assignment_id is None:
        assignment_id = get_assignment()["id"]
    con = get_db()
    feedback: dict[int, dict] = {}

    def info_for(student_id: int) -> dict:
        if student_id not in feedback:
            feedback[student_id] = _empty_feedback()
        return feedback[student_id]

    for row in con.execute(
        """
        SELECT student_id, COUNT(*) AS sent_count, MAX(created_at) AS last_sent_at
        FROM email_log
        WHERE assignment_id = ? AND kind = 'feedback'
          AND status = 'sent'
        GROUP BY student_id
        """,
        (assignment_id,),
    ):
        info = info_for(row["student_id"])
        info["sent_count"] = row["sent_count"]
        info["last_sent_at"] = row["last_sent_at"] or ""

    for row in con.execute(
        "SELECT student_id, graded_at FROM grades WHERE assignment_id = ?",
        (assignment_id,),
    ):
        info_for(row["student_id"])["graded_at"] = row["graded_at"] or ""

    # Pen edits, including erasing the last stroke, invalidate previous feedback.
    for row in con.execute("""
        SELECT sub.*, MAX(i.updated_at) AS ink_updated, i.source_key
        FROM submissions sub JOIN ink_pages i ON i.submission_id=sub.id
        WHERE sub.assignment_id=? GROUP BY sub.id, i.source_key
    """, (assignment_id,)):
        try:
            if ink.source_key(row) == row["source_key"]:
                info_for(row["student_id"])["ink_updated"] = row["ink_updated"]
        except OSError:
            continue

    latest_item: dict[int, sqlite3.Row] = {}
    for row in con.execute(
        """
        SELECT i.student_id, i.status, i.last_error, j.status AS job_status
        FROM email_job_items i
        JOIN email_jobs j ON j.id = i.job_id
        WHERE j.assignment_id = ? AND j.kind = 'feedback'
        ORDER BY i.id
        """,
        (assignment_id,),
    ):
        info = info_for(row["student_id"])
        if row["status"] in ("pending", "sending") and row["job_status"] in (
            "queued",
            "running",
        ):
            info["queued_count"] += 1
        latest_item[row["student_id"]] = row

    for student_id, info in feedback.items():
        graded_at = parse_timestamp(max(info["graded_at"], info.get("ink_updated", "")))
        last_sent = parse_timestamp(info["last_sent_at"])
        if info["sent_count"]:
            info["state"] = (
                "stale" if graded_at and last_sent and graded_at > last_sent else "sent"
            )
        elif info["queued_count"]:
            info["state"] = "queued"
        elif (
            latest_item.get(student_id) is not None
            and latest_item[student_id]["status"] == "failed"
        ):
            info["state"] = "failed"
            info["last_error"] = latest_item[student_id]["last_error"] or ""
        else:
            info["state"] = "none"
        info["needs_send"] = (
            info["queued_count"] == 0
            and info["state"] in ("none", "failed", "stale")
        )
        info["label"], info["badge"] = FEEDBACK_STATE_LABELS[info["state"]]
    return feedback


def get_stats(roster, feedback_map) -> dict:
    # Apply the same course and group restrictions to every counter.
    online = [r for r in roster if r["submission_id"]]
    pending = [r for r in online if not r["grade"]]
    graded = sum(bool(r["grade"]) for r in roster)
    states = [feedback_map.get(r["id"]) or _empty_feedback() for r in online if r["grade"]]
    submitted = graded + len(pending)
    return {
        "total": len(roster),
        "submitted": submitted,
        "missing": len(roster) - submitted,
        "graded": graded,
        "pending": len(pending),
        "first_pending": pending[0]["submission_id"] if pending else None,
        "graded_online": len(states),
        "feedback_sent": sum(f["state"] == "sent" for f in states),
        "feedback_needed": sum(f["needs_send"] for f in states),
        "distribution": {grade: sum(r["grade"] == grade for r in roster) for grade in GRADES},
    }


def is_late(submitted_at: str | None, due_at: str | None) -> bool:
    submitted, due = parse_timestamp(submitted_at), parse_timestamp(due_at)
    return bool(submitted and due and submitted > due)


def build_final_pdf(
    student: sqlite3.Row,
    assignment: sqlite3.Row,
    grade: str,
    comment: str,
    submission: sqlite3.Row,
) -> Path:
    output = (current_term().data / "final") / f"{student['student_no']}_{assignment['seq_no']:02d}.pdf"
    original = Path(submission["stored_path"])
    pages = ink.read(get_db(), submission)["pages"]
    with tempfile.NamedTemporaryFile(dir=(current_term().data / "final"), delete=False) as tmp:
        staged = Path(tmp.name)
    try:
        if pages:
            ink.flatten(original, staged, pages)
        else:
            shutil.copyfile(original, staged)
        staged.replace(output)
    finally:
        staged.unlink(missing_ok=True)
    return output


# ---------------------------------------------------------------------------
# email helpers
# ---------------------------------------------------------------------------


def pending_template_key(reason: str) -> str:
    """Pick the reply template that matches a pending email's reject reason."""
    text = reason or ""
    for key, keywords in PENDING_TEMPLATE_KEYWORDS:
        if any(word in text for word in keywords):
            return key
    return "other"


def valid_email(value: str | None) -> bool:
    return bool(re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", (value or "").strip()))


def get_pending_email(pending_id: int):
    return get_db().execute(
        """
        SELECT p.*,
               s.name AS student_name,
               s.student_no AS student_no,
               s.email AS student_email,
               (SELECT MAX(r.created_at) FROM pending_replies r
                 WHERE r.pending_id = p.id AND r.status = 'sent') AS replied_at,
               (SELECT COUNT(*) FROM pending_replies r
                 WHERE r.pending_id = p.id AND r.status = 'sent') AS replied_count
        FROM pending_emails p
        LEFT JOIN students s ON s.id = p.student_id
        WHERE p.id = ?
        """,
        (pending_id,),
    ).fetchone()


def _format_template_text(text: str, values: dict) -> str:
    try:
        return (text or "").format(**values)
    except (KeyError, IndexError, ValueError):
        return text or ""


def pending_reply_payload(
    pending, template_key: str = "", note: str = ""
) -> dict:
    """Build the exact email (subject/recipient/body) for a pending email."""
    assignment = get_assignment()
    teacher = get_teacher()
    key = (
        template_key
        if template_key in PENDING_REPLY_TEMPLATES
        else pending_template_key(pending["reason"])
    )
    template = PENDING_REPLY_TEMPLATES[key].copy()
    for field in ("summary", "attachment_hint"):
        if field in template:
            template[field] = template[field].replace("{max_mb}", str(current_term().max_mb))
    note = (note or "").strip()[:600]

    columns = pending.keys()
    student_name = (pending["student_name"] if "student_name" in columns else "") or ""
    student_no = (pending["student_no"] if "student_no" in columns else "") or ""
    registered_email = (
        pending["student_email"] if "student_email" in columns else ""
    ) or ""
    registered_email = registered_email if valid_email(registered_email) else ""

    sender_email = (pending["sender"] or "").strip().lower()
    to_email = sender_email if valid_email(sender_email) else registered_email
    to_name = student_name.strip() or "同学"

    fill = {"group": assignment["group_name"] or "全部", "seq": assignment["seq_no"]}
    summary = _format_template_text(template.get("summary") or pending["reason"], fill)
    closing = _format_template_text(template.get("closing") or "", fill)

    subject_example = (
        f"[{COURSE}][{assignment['title']}] "
        f"{student_no or '学号'} {student_name.strip() or '姓名'}"
    )
    subject = f"[{COURSE}][{assignment['title']}] 作业未登记"
    if template.get("needs_resend"):
        subject += "，需重发"
    if student_name.strip():
        subject += f" - {student_name.strip()}"

    context = {
        "course": COURSE,
        "pending": pending,
        "template": template,
        "template_key": key,
        "summary": summary,
        "closing": closing,
        "note": note,
        "student_name": student_name.strip(),
        "student_no": student_no,
        "subject_example": subject_example,
        "registered_email": registered_email,
        "assignment": assignment,
        "teacher": teacher,
        "due_at": assignment["due_at"],
    }
    body_html = render_template("pending_email_body.html", **context)
    body_text = render_template("pending_email_body.txt", **context)

    payload = dict(context)
    payload.update(
        {
            "body_html": body_html,
            "body_text": body_text,
            "subject": subject,
            "to_email": to_email,
            "to_name": to_name,
            "from_name": teacher["name"],
            "from_email": teacher["email"],
            "can_send": bool(to_email),
        }
    )
    return payload


def build_pending_reply_message(payload: dict) -> EmailMessage:
    msg = EmailMessage()
    msg["From"] = formataddr((payload["from_name"], payload["from_email"]))
    msg["To"] = formataddr((payload["to_name"], payload["to_email"]))
    msg["Subject"] = payload["subject"]
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain="qq.com")
    msg["X-GradeFlow"] = "true"
    msg["X-GradeFlow-Kind"] = "submit-issue"
    msg.set_content(payload["body_text"])
    msg.add_alternative(payload["body_html"], subtype="html")
    return msg


def email_payload(student: sqlite3.Row, kind: str, grade_row: sqlite3.Row | None = None) -> dict:
    teacher = get_teacher()
    assignment = get_assignment()
    if kind == "graded":
        subject = f"[{COURSE}][{assignment['title']}] 作业反馈 - {student['name']}"
        heading = "作业批改反馈"
    else:
        subject = f"[{COURSE}][{assignment['title']}] 作业未提交提醒 - {student['name']}"
        heading = "作业未提交提醒"
    return {
        "teacher": teacher,
        "student": student,
        "assignment": assignment,
        "kind": kind,
        "grade_row": grade_row,
        "subject": subject,
        "heading": heading,
        "from_name": teacher["name"],
        "from_email": teacher["email"],
        "to_name": student["name"],
        "to_email": student["email"],
    }


def build_message(
    student: sqlite3.Row,
    kind: str,
    grade_row: sqlite3.Row | None = None,
    final_pdf: Path | None = None,
) -> EmailMessage:
    payload = email_payload(student, kind, grade_row)
    msg = EmailMessage()
    msg["From"] = formataddr((payload["from_name"], payload["from_email"]))
    msg["To"] = formataddr((payload["to_name"], payload["to_email"]))
    msg["Subject"] = payload["subject"]
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain="qq.com")
    msg["X-GradeFlow"] = "true"

    text = render_template("email_body.txt", **payload)
    grade_style = (
        GRADE_COLORS.get(grade_row["grade"], GRADE_COLORS["A"]) if grade_row else None
    )
    html = render_template("email_body.html", **payload, grade_style=grade_style)
    msg.set_content(text)
    msg.add_alternative(html, subtype="html")

    if final_pdf and final_pdf.exists():
        msg.add_attachment(
            final_pdf.read_bytes(),
            maintype="application",
            subtype="pdf",
            filename=f"{student['name']}_{COURSE}{get_assignment()['seq_no']:02d}_批改.pdf",
        )
    return msg


def build_receipt_message(
    student: sqlite3.Row,
    assignment: sqlite3.Row,
    filename: str,
    submitted_at: str,
) -> EmailMessage:
    teacher = get_teacher()
    subject = f"[{COURSE}][{assignment['title']}] 作业已收到 - {student['name']}"
    text = (
        f"{student['name']}同学：\n\n"
        f"助教已经收到你的{COURSE}{assignment['title']}。\n"
        f"文件：{filename}\n"
        f"提交时间：{submitted_at}\n\n"
        "这封只是收件回执，不代表成绩。批改完成后会另发反馈邮件。\n\n"
        f"{teacher['name']}"
    )
    html = (
        f"<p>{student['name']}同学：</p>"
        f"<p>助教已经收到你的<strong>{COURSE}{assignment['title']}</strong>。</p>"
        f"<p>文件：{filename}<br>提交时间：{submitted_at}</p>"
        "<p>这封只是收件回执，不代表成绩。批改完成后会另发反馈邮件。</p>"
        f"<p>{teacher['name']}</p>"
    )
    msg = EmailMessage()
    msg["From"] = formataddr((teacher["name"], teacher["email"]))
    msg["To"] = formataddr((student["name"], student["email"]))
    msg["Subject"] = subject
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain="qq.com")
    msg["X-GradeFlow-Receipt"] = "true"
    msg.set_content(text)
    msg.add_alternative(html, subtype="html")
    return msg


def build_eml(
    student: sqlite3.Row,
    kind: str,
    grade_row: sqlite3.Row | None,
    final_pdf: Path | None,
) -> Path:
    msg = build_message(student, kind, grade_row, final_pdf)
    out = (current_term().data / "outbox") / f"{student['student_no']}_{get_assignment()['seq_no']:02d}_{kind}.eml"
    out.write_bytes(msg.as_bytes())
    return out


def smtp_configured() -> bool:
    return not MAIL_DRY_RUN and bool(current_term().mail['smtp_host'] and current_term().mail['smtp_user'] and current_term().mail['smtp_password'])


def send_messages(
    messages: list[tuple[str, EmailMessage]], delay: float = 0.0
) -> tuple[int, list[str]]:
    """Send messages via SMTP; returns (sent_count, errors)."""
    sent = 0
    errors: list[str] = []
    if not smtp_configured():
        return 0, ["SMTP 未配置"]
    try:
        with smtplib.SMTP_SSL(current_term().mail['smtp_host'], current_term().mail['smtp_port'], timeout=30) as server:
            server.login(current_term().mail['smtp_user'], current_term().mail['smtp_password'])
            for recipient, msg in messages:
                try:
                    server.send_message(msg)
                    sent += 1
                except Exception as exc:  # noqa: BLE001
                    errors.append(f"{recipient}: {exc}")
                if delay:
                    time.sleep(delay)
    except Exception as exc:  # noqa: BLE001
        errors.append(f"SMTP 连接/登录失败: {exc}")
    return sent, errors


# ---------------------------------------------------------------------------
# background feedback queue
# ---------------------------------------------------------------------------

def queue_db() -> sqlite3.Connection:
    con = sqlite3.connect(current_term().db, timeout=20)
    con.row_factory = sqlite3.Row
    return con


def log_email(
    con: sqlite3.Connection,
    job_id: int | None,
    assignment_id: int,
    student_id: int,
    kind: str,
    to_email: str,
    subject: str,
    message_id: str,
    status: str,
    error: str = "",
) -> None:
    con.execute(
        """
        INSERT INTO email_log
            (job_id, assignment_id, student_id, kind, to_email, subject,
             message_id, status, error, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            job_id,
            assignment_id,
            student_id,
            kind,
            to_email,
            subject,
            message_id,
            status,
            error,
            datetime.now().isoformat(" ", timespec="microseconds"),
        ),
    )


def open_smtp():
    if not smtp_configured():
        raise RuntimeError("SMTP 未配置")
    server = smtplib.SMTP_SSL(current_term().mail['smtp_host'], current_term().mail['smtp_port'], timeout=45)
    server.login(current_term().mail['smtp_user'], current_term().mail['smtp_password'])
    return server


def send_one_message(recipient: str, msg: EmailMessage, server=None) -> str:
    if MAIL_DRY_RUN:
        return "dry-run"
    if server is None:
        with open_smtp() as conn:
            conn.send_message(msg)
    else:
        server.send_message(msg)
    return str(msg.get("Message-ID", ""))


def send_receipts(results: list[dict]) -> list[dict]:
    """Send one receipt per accepted email; never fail the collection."""
    if not smtp_configured() and not MAIL_DRY_RUN:
        for result in results:
            if result.get("status") == "accepted":
                result["receipt"] = "未配置 SMTP"
        return results

    assignment = get_assignment()
    con = get_db()
    for result in results:
        if result.get("status") != "accepted":
            continue
        student = result.get("student") or {}
        student_id = student.get("id")
        if not student_id:
            result["receipt"] = "找不到学生"
            continue
        try:
            msg = build_receipt_message(
                student,
                assignment,
                result.get("filename", "作业.pdf"),
                result.get("submitted_at", ""),
            )
            message_id = send_one_message(student["email"], msg)
            log_email(
                con,
                None,
                assignment["id"],
                student_id,
                "receipt",
                student["email"],
                str(msg["Subject"]),
                message_id,
                "dry-run" if MAIL_DRY_RUN else "sent",
            )
            con.commit()
            result["receipt"] = "演练完成" if MAIL_DRY_RUN else "已发送"
        except Exception as exc:  # noqa: BLE001
            result["receipt"] = f"失败：{exc}"
            try:
                log_email(
                    con,
                    None,
                    assignment["id"],
                    student_id,
                    "receipt",
                    student["email"],
                    "",
                    "",
                    "failed",
                    str(exc),
                )
                con.commit()
            except Exception:
                pass
    return results


def refresh_job_counts(con: sqlite3.Connection, job_id: int) -> None:
    counts = {
        row["status"]: row["n"]
        for row in con.execute(
            "SELECT status, COUNT(*) AS n FROM email_job_items WHERE job_id=? GROUP BY status",
            (job_id,),
        )
    }
    con.execute(
        "UPDATE email_jobs SET sent=?, failed=? WHERE id=?",
        (counts.get("sent", 0), counts.get("failed", 0), job_id),
    )


def claim_next_job() -> sqlite3.Row | None:
    con = queue_db()
    try:
        con.execute("BEGIN IMMEDIATE")
        row = con.execute(
            "SELECT * FROM email_jobs WHERE status='queued' ORDER BY id LIMIT 1"
        ).fetchone()
        if row is None:
            con.commit()
            return None
        con.execute(
            "UPDATE email_jobs SET status='running', started_at=? WHERE id=?",
            (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), row["id"]),
        )
        con.commit()
        return row
    finally:
        con.close()


def process_job(job: sqlite3.Row) -> None:
    con = queue_db()
    smtp_server = None
    sent_on_connection = 0
    try:
        while True:
            current = con.execute(
                "SELECT status FROM email_jobs WHERE id=?", (job["id"],)
            ).fetchone()
            if current is None or current["status"] != "running":
                break
            item = con.execute(
                """
                SELECT * FROM email_job_items
                WHERE job_id=? AND status='pending'
                ORDER BY id LIMIT 1
                """,
                (job["id"],),
            ).fetchone()
            if item is None:
                break

            attempts = item["attempts"] + 1
            con.execute(
                "UPDATE email_job_items SET status='sending', attempts=?, updated_at=? WHERE id=?",
                (
                    attempts,
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    item["id"],
                ),
            )
            con.commit()

            try:
                with app.app_context():
                    g.assignment_id = job["assignment_id"]
                    assignment = get_assignment()
                    student = get_db().execute(
                        "SELECT * FROM students WHERE id=?", (item["student_id"],)
                    ).fetchone()
                    submission = get_submission(item["student_id"], assignment["id"])
                    grade = get_grade(item["student_id"], assignment["id"])
                    if not student or not submission or not grade:
                        raise RuntimeError("成绩或提交已不存在")
                    if student["email"] != item["email"]:
                        raise RuntimeError("收件邮箱已更改，请重新确认收件人并创建任务")
                    final_pdf = build_final_pdf(
                        student,
                        assignment,
                        grade["grade"],
                        grade["comment"],
                        submission,
                    )
                    msg = build_message(student, "graded", grade, final_pdf)
                    # Reuse one SMTP connection for the whole job.  QQ/Foxmail
                    # closes rapid repeated logins with "Connection unexpectedly
                    # closed"; one login is much more reliable.
                    if smtp_server is None and not MAIL_DRY_RUN:
                        smtp_server = open_smtp()
                    message_id = send_one_message(
                        item["email"], msg, server=smtp_server
                    )
                    sent_on_connection += 1
                    if smtp_server is not None and sent_on_connection >= 8:
                        # QQ/Foxmail closes long, rapid SMTP sessions.  Rotate
                        # the connection before the server drops it.
                        try:
                            smtp_server.close()
                        except Exception:
                            pass
                        smtp_server = None
                        sent_on_connection = 0
                        time.sleep(8)
                    subject = str(msg["Subject"])
                con.execute(
                    """
                    UPDATE email_job_items
                    SET status='sent', last_error='', message_id=?, updated_at=?
                    WHERE id=?
                    """,
                    (message_id, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), item["id"]),
                )
                log_email(
                    con,
                    job["id"],
                    job["assignment_id"],
                    item["student_id"],
                    "feedback",
                    item["email"],
                    subject,
                    message_id,
                    "dry-run" if MAIL_DRY_RUN else "sent",
                )
            except Exception as exc:  # noqa: BLE001
                error = str(exc)
                if smtp_server is not None:
                    try:
                        smtp_server.close()
                    except Exception:
                        pass
                    smtp_server = None
                    sent_on_connection = 0
                if attempts < 3:
                    con.execute(
                        "UPDATE email_job_items SET status='pending', last_error=?, updated_at=? WHERE id=?",
                        (
                            error,
                            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            item["id"],
                        ),
                    )
                    con.commit()
                    refresh_job_counts(con, job["id"])
                    con.commit()
                    time.sleep(2)
                    continue
                con.execute(
                    "UPDATE email_job_items SET status='failed', last_error=?, updated_at=? WHERE id=?",
                    (
                        error,
                        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        item["id"],
                    ),
                )
                log_email(
                    con,
                    job["id"],
                    job["assignment_id"],
                    item["student_id"],
                    "feedback",
                    item["email"],
                    "",
                    "",
                    "failed",
                    error,
                )

            refresh_job_counts(con, job["id"])
            con.commit()
            time.sleep(4)

        refresh_job_counts(con, job["id"])
        row = con.execute("SELECT * FROM email_jobs WHERE id=?", (job["id"],)).fetchone()
        if row["status"] == "cancelled":
            con.execute(
                """
                UPDATE email_job_items
                SET status='cancelled', updated_at=?
                WHERE job_id=? AND status IN ('pending','sending')
                """,
                (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), job["id"]),
            )
            refresh_job_counts(con, job["id"])
            con.commit()
            return
        if row["failed"] == 0:
            final_status = "done"
        elif row["sent"] == 0:
            final_status = "failed"
        else:
            final_status = "partial"
        con.execute(
            "UPDATE email_jobs SET status=?, finished_at=? WHERE id=?",
            (
                final_status,
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                job["id"],
            ),
        )
        con.commit()
    finally:
        if smtp_server is not None:
            try:
                smtp_server.close()
            except Exception:
                pass
        con.close()


def worker_loop(term) -> None:
    # A worker always owns the term that enqueued it, even with other tabs open.
    terms.current.set(term)
    while True:
        job = claim_next_job()
        if job is None:
            time.sleep(1.5)
            continue
        process_job(job)


def ensure_worker() -> None:
    term = current_term()
    with term.lock:
        if term.worker_started:
            return
        con = queue_db()
        try:
            con.execute("UPDATE email_jobs SET status='queued' WHERE status='running'")
            con.execute(
                """
                UPDATE email_job_items SET status='pending'
                WHERE status='sending'
                  AND job_id IN (
                    SELECT id FROM email_jobs WHERE status IN ('queued','running')
                  )
                """
            )
            con.commit()
        finally:
            con.close()
        threading.Thread(target=worker_loop, args=(term,), daemon=True,
                         name=f"feedback-{term.key}").start()
        term.worker_started = True


# ---------------------------------------------------------------------------
# email collection (Foxmail / QQ IMAP)
# ---------------------------------------------------------------------------


def imap_configured() -> bool:
    return bool(current_term().mail['imap_host'] and current_term().mail['imap_user'] and current_term().mail['imap_password'])


class MailboxError(RuntimeError):
    """The mailbox rejected us with a message the teacher can act on."""


def mail_error_text(exc: Exception, service: str = "IMAP") -> str:
    """Turn QQ/Foxmail's terse byte-string errors into Chinese next steps."""
    raw = exc.args[0] if getattr(exc, "args", None) else ""
    text = (
        raw.decode("utf-8", "replace")
        if isinstance(raw, bytes)
        else str(exc)
    ).strip()
    upper = text.upper()
    if (
        "AUTHENTICATIONFAILED" in upper
        or "LOGIN FAIL" in upper
        or "AUTHENTICATION FAILED" in upper
        or "AUTH FAILED" in upper
        or "535" in upper
    ):
        return (
            f"QQ 邮箱拒绝了 {service} 登录（AUTHENTICATIONFAILED）。常见原因只有三种：\n"
            "1) 授权码失效：改过密码、手动“删除授权码”、或关掉又打开 IMAP/SMTP 服务，旧授权码就会作废；\n"
            "2) 这个邮箱还没开启 IMAP/SMTP 服务；\n"
            "3) 账号被临时限制（异地登录、当天群发过多、登录过于频繁）。\n"
            "处理：浏览器登录这个 Foxmail 邮箱 → 设置 → 账号与安全 → 安全设置 → "
            "开启 IMAP/SMTP 服务并重新“生成授权码”，把新的 16 位授权码填到上面，点“保存并测试连接”。"
            "如果网页也提示账号异常，先按提示做安全验证，等 30–60 分钟再试。"
        )
    if "UNEXPECTEDLY CLOSED" in upper or "DISCONNECTED" in upper:
        return (
            f"{service} 服务器在认证阶段直接断开了连接。QQ 邮箱遇到失效/错误的授权码时"
            "不返回错误码，而是直接断开，所以这通常还是授权码问题：\n"
            "请重新“生成授权码”后填到上面再试；如果确认授权码是新生成的，"
            "可能是账号被临时限制，等 30–60 分钟再试。"
        )
    if "TOO MANY" in upper or "FREQUENCY" in upper or "LIMIT" in upper:
        return (
            f"{service} 登录太频繁，被 QQ 邮箱临时限制了。等 30–60 分钟再试，"
            "这期间不要反复点“立即收取”。"
        )
    if "CERTIFICATE" in upper or "SSL" in upper:
        return (
            f"和 {service} 服务器建立加密连接失败：{text}\n"
            "检查网络/代理，或确认 993（IMAP）/465（SMTP）端口没有被防火墙拦截。"
        )
    if "TIMED OUT" in upper or "TIMEOUT" in upper or "NAME OR SERVICE" in upper:
        return f"连不上 {service} 服务器：{text}。检查网络，或确认没有 VPN/代理拦截。"
    return f"{service} 连接失败：{text}"


def open_imap_client():
    """Connect + log in, turning QQ's byte-string errors into a hint."""
    try:
        client = imaplib.IMAP4_SSL(current_term().mail['imap_host'], current_term().mail['imap_port'], timeout=20)
    except Exception as exc:  # noqa: BLE001
        raise MailboxError(mail_error_text(exc, "IMAP")) from exc
    try:
        client.login(current_term().mail['imap_user'], current_term().mail['imap_password'])
    except imaplib.IMAP4.error as exc:
        try:
            client.logout()
        except Exception:
            pass
        raise MailboxError(mail_error_text(exc, "IMAP")) from exc
    return client


def test_imap_login() -> str:
    """Log in once and report the mailbox size, without touching any mail."""
    client = open_imap_client()
    try:
        try:
            status, data = client.select("INBOX", readonly=True)
            count = int((data[0] or b"0").decode()) if status == "OK" else 0
        except Exception:  # noqa: BLE001
            count = 0
        return f"IMAP 登录成功：{current_term().mail['imap_user']} 收件箱共 {count} 封邮件。"
    finally:
        try:
            client.logout()
        except Exception:
            pass


def test_smtp_login() -> str:
    """Log in once over SMTP, without sending anything."""
    if not (current_term().mail['smtp_host'] and current_term().mail['smtp_user'] and current_term().mail['smtp_password']):
        return "SMTP 未配置，跳过。"
    try:
        server = smtplib.SMTP_SSL(current_term().mail['smtp_host'], current_term().mail['smtp_port'], timeout=20)
    except Exception as exc:  # noqa: BLE001
        raise MailboxError(mail_error_text(exc, "SMTP")) from exc
    try:
        try:
            server.login(current_term().mail['smtp_user'], current_term().mail['smtp_password'])
        except Exception as exc:  # noqa: BLE001
            raise MailboxError(mail_error_text(exc, "SMTP")) from exc
        return f"SMTP 登录成功：{current_term().mail['smtp_user']}。"
    finally:
        try:
            server.quit()
        except Exception:
            pass


def decode_mime_header(value: str | None) -> str:
    if not value:
        return ""
    try:
        return str(make_header(decode_header(value)))
    except Exception:
        return value


def safe_filename(value: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\r\n]+', "_", value).strip(" .")
    return cleaned or "file"


COURSE_HINTS = {"高数", "高等数学", "高等数学A", "高数A"}
IGNORE_BRACKETS = {"重交", "补交", "补发", "作业"}
CN_DIGITS = {
    "零": 0,
    "一": 1,
    "二": 2,
    "两": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
    "十": 10,
}


def normalize_subject(subject: str) -> str:
    return (
        (subject or "")
        .replace("［", "[")
        .replace("］", "]")
        .replace("【", "[")
        .replace("】", "]")
    )


def parse_sequence_value(value: str) -> int | None:
    """Parse 6, 06, 六, 第六, 第06次作业 etc. into 6.

    The token may have extra words around it, e.g. 第06次高数作业 is
    accepted because students often put the course name inside the bracket.
    """
    text = (value or "").strip()
    match = re.search(
        r"(?:第\s*)?([0-9]+|[一二三四五六七八九十两]+)\s*次", text
    )
    if not match:
        # Also accept "作业6", "作业 六", "高数作业6".
        match = re.search(r"作业\s*([0-9]+|[一二三四五六七八九十两]+)", text)
    token = match.group(1) if match else ""
    if not token:
        token = re.sub(r"^第\s*", "", text)
        token = re.sub(r"\s*次(?:作业)?\s*$", "", token).strip()
    if token.isdigit():
        return int(token)
    if token in CN_DIGITS:
        return CN_DIGITS[token]
    if "十" in token:
        left, _, right = token.partition("十")
        tens = CN_DIGITS.get(left, 1) if left else 1
        ones = CN_DIGITS.get(right, 0) if right else 0
        return tens * 10 + ones
    return None


def extract_sequence(subject: str) -> int | None:
    subject = normalize_subject(subject)
    groups = re.findall(r"\[([^\]]+)\]", subject)
    seq_groups = groups
    if groups and groups[0].strip() in COURSE_HINTS:
        seq_groups = groups[1:]
    for group in seq_groups:
        value = parse_sequence_value(group)
        if value is not None:
            return value
    match = re.search(
        r"(?:第\s*)?([0-9一二三四五六七八九十两]+)\s*次", subject
    )
    if match:
        return parse_sequence_value(match.group(1))
    match = re.search(r"作业\s*([0-9一二三四五六七八九十两]+)", subject)
    if match:
        return parse_sequence_value(match.group(1))
    return None


def email_sent_at(msg) -> str:
    """Use the sender's Date header, not the collection time."""
    try:
        dt = parsedate_to_datetime(str(msg.get("Date", "")))
        if dt.tzinfo is not None:
            dt = dt.astimezone()
        return dt.strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def canonical_pdf_name(student, subject: str, assignment) -> str:
    """Build a clean filename from the subject, falling back to roster data."""
    course = COURSE
    seq = extract_sequence(subject) or assignment["seq_no"]
    return (
        safe_filename(
            f"{student['student_no']}_{student['name']}_{course}{seq:02d}"
        )
        + ".pdf"
    )


def find_student_by_sender(sender: str):
    sender = (sender or "").strip().lower()
    if not sender:
        return None
    return get_db().execute(
        "SELECT * FROM students WHERE lower(email) = ?", (sender,)
    ).fetchone()


def ingest_email_message(msg, source: str, forced_student=None) -> dict:
    sender_name, sender_email = parseaddr(msg.get("From", ""))
    sender_email = sender_email.lower()
    subject = normalize_subject(decode_mime_header(msg.get("Subject")))

    # When both course and assignment are bracketed, flag an unknown course.
    tags = re.findall(r"\[([^\]]+)\]", subject)
    if (len(tags) >= 2 and tags[0].strip() not in COURSE_HINTS | IGNORE_BRACKETS
            and parse_sequence_value(tags[0]) is None and parse_sequence_value(tags[1]) is not None):
        return {
            "status": "quarantined",
            "reason": "目前只收高数作业",
            "sender": sender_email,
            "subject": subject,
        }

    pdfs: list[tuple[str, bytes]] = []
    body_text = ""
    for part in msg.walk():
        if part.get_content_maintype() == "multipart":
            continue
        if part.get_content_type() in ("text/plain", "text/html"):
            try:
                body_text += str(part.get_content())[:20000]
            except Exception:
                pass
            continue
        filename = decode_mime_header(part.get_filename())
        is_pdf = part.get_content_type() == "application/pdf" or (
            filename and filename.lower().endswith(".pdf")
        )
        if not is_pdf:
            continue
        payload = part.get_payload(decode=True) or b""
        pdfs.append((filename or "attachment.pdf", payload))

    if not pdfs:
        if "QQMailBigAttach" in body_text or "超大附件" in body_text:
            reason = "邮件用的是QQ超大附件，系统读不到；请用普通附件重发 PDF"
        else:
            reason = "没有 PDF 附件"
        return {
            "status": "quarantined",
            "reason": reason,
            "sender": sender_email,
            "subject": subject,
        }

    filename, content = pdfs[0]
    if len(content) > current_term().max_mb * 1024 * 1024:
        return {
            "status": "quarantined",
            "reason": f"PDF 超过 {current_term().max_mb}MB",
            "sender": sender_email,
            "subject": subject,
        }
    if not content.startswith(b"%PDF-"):
        return {
            "status": "quarantined",
            "reason": "附件不是有效 PDF",
            "sender": sender_email,
            "subject": subject,
        }

    student = forced_student or find_student_by_sender(sender_email)
    if student is None:
        return {
            "status": "quarantined",
            "reason": "发件人邮箱不在名单中",
            "sender": sender_email,
            "subject": subject,
            "filename": filename,
        }

    # No subject line means the course / 次数 / 学号 cannot be verified, so the
    # mail is parked in 待处理 instead of being auto-ingested.  Manual ingestion
    # from 待处理 passes forced_student and is still allowed.
    if not subject and forced_student is None:
        return {
            "status": "quarantined",
            "reason": "邮件没有主题（无法确认科目、次数、学号），已转入待处理",
            "sender": sender_email,
            "subject": "",
            "filename": filename,
            "student": dict(student),
        }

    assignment = get_assignment()
    if assignment["group_name"] and student["group_name"] != assignment["group_name"]:
        return {
            "status": "ignored" if forced_student is None else "quarantined",
            "reason": f"本次是 {assignment['group_name']} 组作业，该学生不在本次应交组",
            "sender": sender_email,
            "subject": subject,
            "filename": filename,
            "student": dict(student),
        }
    subject_seq = extract_sequence(subject)
    if forced_student is None and subject_seq is not None and subject_seq != assignment["seq_no"]:
        return {
            "status": "ignored",
            "reason": f"主题写的是第{subject_seq}次，本次收第{assignment['seq_no']}次",
            "sender": sender_email,
            "subject": subject,
            "student": dict(student),
        }

    canonical_name = canonical_pdf_name(student, subject, assignment)
    destination = (current_term().data / "uploads") / canonical_name
    sent_at = email_sent_at(msg)

    con = get_db()
    existing = con.execute(
        "SELECT * FROM submissions WHERE assignment_id=? AND student_id=?",
        (assignment["id"], student["id"]),
    ).fetchone()
    current_suffix = f"高数{assignment['seq_no']:02d}.pdf"
    if (
        existing is not None
        and existing["submitted_at"] == sent_at
        and existing["original_filename"] == canonical_name
        and int(existing["size"]) == len(content)
    ):
        # Re-scanning read mail must not count as a new submission and must
        # not wipe a grade that was already entered.
        return {
            "status": "ignored",
            "reason": "重复邮件（同一封已入库），未重复覆盖",
            "sender": sender_email,
            "subject": subject,
            "student": dict(student),
            "filename": canonical_name,
        }
    if (
        existing is not None
        and current_suffix in existing["original_filename"]
        and existing["submitted_at"] > sent_at
    ):
        return {
            "status": "ignored",
            "reason": f"已有更晚提交（{existing['submitted_at']}），本封发送于 {sent_at}，未覆盖",
            "sender": sender_email,
            "subject": subject,
            "student": dict(student),
        }

    destination.write_bytes(content)
    submitted_at = sent_at
    con.execute(
        """
        INSERT INTO submissions
            (assignment_id, student_id, original_filename, stored_path,
             submitted_at, size, status, source)
        VALUES (?, ?, ?, ?, ?, ?, 'submitted', 'email')
        ON CONFLICT(assignment_id, student_id) DO UPDATE SET
            original_filename = excluded.original_filename,
            stored_path = excluded.stored_path,
            submitted_at = excluded.submitted_at,
            size = excluded.size,
            status = 'submitted',
            source = 'email'
        """,
        (
            assignment["id"],
            student["id"],
            canonical_name,
            str(destination),
            submitted_at,
            len(content),
        ),
    )
    # A genuinely newer/different attachment invalidates the old grade.
    # Exact duplicate emails returned above, so they never reach this point.
    if existing is not None:
        archive_and_delete_grade(
            con,
            assignment["id"],
            student["id"],
            f"重新提交：{existing['submitted_at']} → {submitted_at}",
        )
    con.commit()
    return {
        "status": "accepted",
        "reason": "已接收",
        "student": dict(student),
        "sender": sender_email,
        "subject": subject,
        "filename": canonical_name,
        "original_attachment": filename,
        "submitted_at": submitted_at,
        "source": source,
    }


def record_pending(uid: str, result: dict, email_date: str) -> None:
    student = result.get("student") or {}
    con = get_db()
    con.execute(
        """
        INSERT INTO pending_emails
            (uid, sender, subject, email_date, reason, attachment,
             student_id, status, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, 'pending', ?)
        ON CONFLICT(uid) DO UPDATE SET
            sender = excluded.sender,
            subject = excluded.subject,
            email_date = excluded.email_date,
            reason = excluded.reason,
            attachment = excluded.attachment,
            student_id = COALESCE(excluded.student_id, pending_emails.student_id)
        """,
        (
            uid,
            result.get("sender", ""),
            result.get("subject", ""),
            email_date,
            result.get("reason", ""),
            result.get("filename", ""),
            student.get("id"),
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ),
    )
    con.commit()


def fetch_imap_message(uid: str):
    """Read one message by UID without marking it seen."""
    if not imap_configured():
        raise RuntimeError("IMAP 未配置")
    client = open_imap_client()
    try:
        client.select("INBOX")
        status, msg_data = client.uid("FETCH", str(uid), "(UID BODY.PEEK[])")
        if status != "OK":
            raise RuntimeError(f"IMAP fetch 失败: {status}")
        raw = next((p[1] for p in msg_data if isinstance(p, tuple)), None)
        if not raw:
            raise RuntimeError("邮件内容为空或已被删除")
        return BytesParser(policy=policy.default).parsebytes(raw)
    finally:
        try:
            client.logout()
        except Exception:
            pass


def mark_imap_seen(uid: str) -> None:
    if not imap_configured():
        return
    client = open_imap_client()
    try:
        client.select("INBOX")
        client.uid("STORE", str(uid), "+FLAGS", "\\Seen")
    finally:
        try:
            client.logout()
        except Exception:
            pass


def _uid_header_batch(client, uids: list[str]) -> list[tuple[str, object]]:
    """Fetch headers for many UIDs in one IMAP round trip."""
    if not uids:
        return []
    status, data = client.uid(
        "FETCH",
        ",".join(uids),
        "(UID BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE MESSAGE-ID)] FLAGS)",
    )
    if status != "OK":
        return []
    parsed: list[tuple[str, object]] = []
    for item in data:
        if not isinstance(item, tuple):
            continue
        meta, raw = item
        match = re.search(rb"UID\s+(\d+)", meta or b"")
        if not match:
            continue
        try:
            header = BytesParser(policy=policy.default).parsebytes(raw)
        except Exception:
            continue
        parsed.append((match.group(1).decode(), header))
    return parsed


def _scan_cache(assignment_id: int) -> set[str]:
    con = sqlite3.connect(current_term().db)
    con.row_factory = sqlite3.Row
    try:
        return {
            row["uid"]
            for row in con.execute(
                "SELECT uid FROM email_scan_cache WHERE assignment_id=?",
                (assignment_id,),
            )
        }
    finally:
        con.close()


def _record_scan(assignment_id: int, uid: str, message_id: str, status: str) -> None:
    con = sqlite3.connect(current_term().db)
    con.row_factory = sqlite3.Row
    try:
        con.execute(
            """
            INSERT INTO email_scan_cache
                (assignment_id, uid, message_id, status, scanned_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(assignment_id, uid) DO UPDATE SET
                message_id=excluded.message_id,
                status=excluded.status,
                scanned_at=excluded.scanned_at
            """,
            (
                assignment_id,
                uid,
                message_id,
                status,
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ),
        )
        con.commit()
    finally:
        con.close()


def term_start():
    row = get_db().execute("SELECT value FROM app_settings WHERE key='term_start'").fetchone()
    return row[0] if row else ""


def collect_imap_messages(include_read: bool = False) -> list[dict]:
    results: list[dict] = []
    if not imap_configured():
        return [
            {
                "status": "error",
                "reason": "IMAP 未配置",
                "sender": "",
                "subject": "",
            }
        ]

    client = open_imap_client()
    try:
        client.select("INBOX")
        criterion = "ALL" if include_read else "UNSEEN"
        start_date = term_start()
        if start_date:
            day = datetime.fromisoformat(start_date)
            month = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()[day.month - 1]
            criterion += f" SINCE {day.day:02d}-{month}-{day.year}"
        status, data = client.uid("SEARCH", None, criterion)
        if status != "OK":
            return [
                {
                    "status": "error",
                    "reason": f"IMAP 搜索失败: {status}",
                    "sender": "",
                    "subject": "",
                }
            ]

        assignment = get_assignment()
        cached = _scan_cache(assignment["id"])
        all_uids = [part.decode() for part in data[0].split()]
        # Batch headers: hundreds of messages in a handful of round trips.
        for start in range(0, len(all_uids), 80):
            chunk = all_uids[start : start + 80]
            to_fetch: list[tuple[str, object, str]] = []
            mark_seen: list[str] = []

            for uid, header in _uid_header_batch(client, chunk):
                if uid in cached:
                    continue
                _sender_name, sender_email = parseaddr(header.get("From", ""))
                subject_hint = normalize_subject(
                    decode_mime_header(header.get("Subject"))
                )
                message_id = str(header.get("Message-ID", "") or "")
                if start_date and email_sent_at(header)[:10] < start_date:
                    continue
                known = find_student_by_sender(sender_email)
                if known is None:
                    # Strict mode: only registered sender addresses.
                    continue
                if (
                    assignment["group_name"]
                    and known["group_name"] != assignment["group_name"]
                ):
                    continue
                to_fetch.append((uid, header, message_id))

            for uid, header, message_id in to_fetch:
                _sender_name, sender_email = parseaddr(header.get("From", ""))
                subject_hint = normalize_subject(
                    decode_mime_header(header.get("Subject"))
                )
                known = find_student_by_sender(sender_email)
                status, msg_data = client.uid(
                    "FETCH", uid, "(UID BODY.PEEK[])"
                )
                if status != "OK":
                    continue
                raw = next(
                    (p[1] for p in msg_data if isinstance(p, tuple)), None
                )
                if raw is None:
                    continue
                msg = BytesParser(policy=policy.default).parsebytes(raw)
                result = {
                    "status": "error",
                    "reason": "",
                    "sender": sender_email,
                    "subject": subject_hint,
                    "uid": uid,
                }
                try:
                    result = ingest_email_message(msg, "imap")
                    result["uid"] = uid
                    results.append(result)
                except Exception as exc:  # noqa: BLE001
                    result["reason"] = str(exc)
                    results.append(result)

                if result.get("status") == "quarantined":
                    if not result.get("student"):
                        result["student"] = dict(known) if known else None
                    record_pending(uid, result, email_sent_at(msg))

                if result.get("status") in ("accepted", "ignored", "quarantined"):
                    _record_scan(
                        assignment["id"], uid, message_id, result.get("status", "")
                    )
                if result.get("status") in ("accepted", "ignored"):
                    mark_seen.append(uid)

            if mark_seen:
                try:
                    client.uid("STORE", ",".join(mark_seen), "+FLAGS", "\\Seen")
                except Exception:
                    pass
    finally:
        try:
            client.logout()
        except Exception:
            pass
    return results


# ---------------------------------------------------------------------------
# xlsx
# ---------------------------------------------------------------------------


def build_xlsx() -> Path:
    con = get_db()
    assignment = get_assignment()
    course = con.execute(
        "SELECT * FROM courses WHERE id = ?", (assignment["course_id"],)
    ).fetchone()
    students = get_roster()

    submissions = {
        row["student_id"]: row
        for row in con.execute(
            "SELECT * FROM submissions WHERE assignment_id = ?", (assignment["id"],)
        ).fetchall()
    }
    grades = {
        row["student_id"]: row
        for row in con.execute(
            "SELECT * FROM grades WHERE assignment_id = ?", (assignment["id"],)
        ).fetchall()
    }
    feedback = get_feedback_map(assignment["id"])

    wb = Workbook()
    ws = wb.active
    ws.title = f"{course['name']}成绩"

    headers = [
        "学号",
        "姓名",
        "邮箱",
        f"第{assignment['seq_no']:02d}次",
        "已交次数",
        "A+次数",
        "A次数",
        "B次数",
        "C次数",
        "未交次数",
        "免交次数",
        "反馈状态",
        "反馈时间",
    ]
    ws.append(headers)

    thin = Side(style="thin", color="E2E8F0")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="1F2937")
    header_font = Font(name="Microsoft YaHei", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Microsoft YaHei", size=11, color="172033")

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for row_idx, student in enumerate(students, start=2):
        grade_row = grades.get(student["id"])
        sub = submissions.get(student["id"])
        fb = feedback.get(student["id"], {})
        if sub is None:
            value = grade_row["grade"] if grade_row else "未交"
        elif grade_row is None:
            value = "未批"
        else:
            value = grade_row["grade"]

        counts = {"A+": 0, "A": 0, "B": 0, "C": 0, "免交": 0}
        if grade_row and grade_row["grade"] in counts:
            counts[grade_row["grade"]] += 1
        submitted_count = 1 if (sub or grade_row) else 0
        excused_count = counts["免交"]
        missing_count = 0 if (sub or grade_row or excused_count) else 1

        ws.append(
            [
                student["student_no"],
                student["name"],
                student["email"],
                value,
                submitted_count,
                counts["A+"],
                counts["A"],
                counts["B"],
                counts["C"],
                missing_count,
                excused_count,
                fb.get("label", "") if grade_row and sub else ("线下" if grade_row else ""),
                fb.get("last_sent_at", "") if grade_row and sub else "",
            ]
        )

        for cell in ws[row_idx]:
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="center")
        grade_cell = ws.cell(row=row_idx, column=4)
        style = GRADE_COLORS.get(value, GRADE_COLORS["未批"])
        grade_cell.fill = PatternFill("solid", fgColor=style["bg"].lstrip("#").upper())
        grade_cell.font = Font(
            name="Microsoft YaHei", size=11, bold=True, color=style["fg"].lstrip("#").upper()
        )
        grade_cell.alignment = Alignment(horizontal="center", vertical="center")

    widths = [14, 14, 28, 12, 10, 9, 9, 9, 9, 10, 10, 16, 18]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:M{max(1, len(students) + 1)}"
    ws.row_dimensions[1].height = 24

    detail = wb.create_sheet("提交明细")
    detail.append(
        [
            "学号",
            "姓名",
            "作业",
            "提交时间",
            "文件",
            "大小(KB)",
            "成绩",
            "评语",
            "批改时间",
            "反馈状态",
            "反馈时间",
        ]
    )
    for student in students:
        sub = submissions.get(student["id"])
        grade_row = grades.get(student["id"])
        if sub is None:
            continue
        fb = feedback.get(student["id"], {})
        detail.append(
            [
                student["student_no"],
                student["name"],
                assignment["title"],
                sub["submitted_at"],
                sub["original_filename"],
                round(sub["size"] / 1024),
                grade_row["grade"] if grade_row else "未批",
                grade_row["comment"] if grade_row else "",
                grade_row["graded_at"] if grade_row else "",
                fb.get("label", "") if grade_row else "",
                fb.get("last_sent_at", "") if grade_row else "",
            ]
        )
    for cell in detail[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in detail.iter_rows(min_row=1, max_row=detail.max_row):
        for cell in row:
            cell.border = border
            if cell.row > 1:
                cell.font = body_font
    for idx, width in enumerate([14, 14, 16, 18, 28, 10, 10, 36, 18, 16, 18], start=1):
        detail.column_dimensions[get_column_letter(idx)].width = width
    detail.freeze_panes = "A2"

    missing = wb.create_sheet("未交名单")
    missing.append(["学号", "姓名", "邮箱", "作业", "提醒状态"])
    for student in students:
        if student["id"] not in submissions and student["id"] not in grades:
            missing.append(
                [student["student_no"], student["name"], student["email"], assignment["title"], "未追踪"]
            )
    for cell in missing[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in missing.iter_rows(min_row=1, max_row=missing.max_row):
        for cell in row:
            cell.border = border
            if cell.row > 1:
                cell.font = body_font
    for idx, width in enumerate([14, 16, 28, 16, 12], start=1):
        missing.column_dimensions[get_column_letter(idx)].width = width

    info = wb.create_sheet("说明")
    info["A1"] = "GradeFlow 作业成绩"
    info["A1"].font = Font(name="Microsoft YaHei", size=16, bold=True, color="1F2937")
    rows = [
        ("课程", course["name"]),
        ("作业", assignment["title"]),
        ("截止时间", assignment["due_at"]),
        ("教师", f"{get_teacher()['name']} <{get_teacher()['email']}>"),
        ("生成时间", datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("统计口径", "一次作业一条成绩；不计算平均分、绩点或加权。"),
        ("应交范围", assignment["group_name"] or "全班"),
    ]
    for idx, (key, value) in enumerate(rows, start=3):
        info.cell(row=idx, column=1, value=key).font = Font(
            name="Microsoft YaHei", size=11, bold=True, color="64748B"
        )
        info.cell(row=idx, column=2, value=value).font = body_font
    info.column_dimensions["A"].width = 16
    info.column_dimensions["B"].width = 60

    path = (current_term().data / "exports") / f"{course['name']}_第{assignment['seq_no']:02d}次_成绩.xlsx"
    wb.save(path)
    return path


# ---------------------------------------------------------------------------
# routes
# ---------------------------------------------------------------------------


@app.after_request
def privacy_headers(response):
    if request.endpoint != "static":
        response.headers["Cache-Control"] = "private, no-store"
    response.headers["Referrer-Policy"] = "same-origin"
    response.headers["X-Content-Type-Options"] = "nosniff"
    return response


@app.before_request
def check_assignment_form():
    if request.endpoint in (None, "static", "health"):
        return
    if request.method in {"POST", "PUT"} and request.headers.get("Sec-Fetch-Site") in {"cross-site", "same-site"}:
        return "请从本机工作台操作。", 403
    if request.method in {"POST", "PUT"} and request.origin and request.origin != request.host_url.rstrip("/"):
        return "请从本机工作台操作。", 403
    initialize()
    request.max_content_length = current_term().max_mb * 1024 * 1024
    if request.endpoint not in {
        "terms_page", "terms_create", "index", "assignments", "assignment_new", "select_assignment",
        "collect_page", "collect_imap_config", "interfaces", "interface_json",
        "roster_page", "roster_download", "roster_import", "roster_save", "roster_remove",
    } and not get_active_assignment_id():
        if request.path.startswith("/api/"):
            return jsonify(error="请先创建作业。"), 409
        flash("请先创建第一次作业。", "error")
        return redirect(url_for("assignments"))
    if request.method == "POST" and request.endpoint in {
        "feedback_batch_send", "send_feedback", "remind_preview", "remind_eml",
        "remind_send", "collect_imap", "collect_eml", "pending_resolve", "pending_feedback_send",
    }:
        if request.form.get("assignment_id") != str(get_active_assignment_id()):
            flash("当前作业已切换，操作已取消。请核对作业后重试。", "error")
            return redirect(url_for("teacher"))


@app.context_processor
def inject_assignment_selector():
    try:
        return {
            "term": current_term().name, "all_assignments": get_all_assignments(),
            "active_assignment_id": get_active_assignment_id(),
        }
    except Exception:
        return {"all_assignments": [], "active_assignment_id": None}


def assignment_return_url():
    ref = request.referrer or ""
    if not ref.startswith(request.url_root) or ref[len(request.url_root):].startswith("t/"):
        return url_for("index")
    return ref


@app.post("/assignment/select")
def select_assignment():
    raw = request.form.get("assignment_id", "").strip()
    if not re.fullmatch(r"[0-9]{1,16}", raw):
        flash("请选择要批改的作业。", "error")
        return redirect(assignment_return_url())
    assignment_id = int(raw)
    con = get_db()
    exists = con.execute(
        "SELECT 1 FROM assignments WHERE id=?", (assignment_id,)
    ).fetchone()
    if not exists:
        flash("找不到这次作业。", "error")
        return redirect(assignment_return_url())
    con.execute(
        """
        INSERT INTO app_settings (key, value) VALUES ('active_assignment_id', ?)
        ON CONFLICT(key) DO UPDATE SET value=excluded.value
        """,
        (str(assignment_id),),
    )
    con.commit()
    assignment = con.execute(
        "SELECT printf('第%02d次作业',seq_no) AS title FROM assignments WHERE id=?", (assignment_id,)
    ).fetchone()
    flash(f"已切换到 {assignment['title']}。", "success")
    if request.form.get("open") == "overview":
        return redirect(url_for("index"))
    if request.referrer and re.search(r"/(grade|email|feedback/job|pending)/[0-9]+", request.referrer):
        return redirect(url_for("teacher"))
    return redirect(assignment_return_url())


@app.route("/")
def index():
    if not get_assignment():
        return render_template("welcome.html", teacher=get_teacher(), **roster.summary(get_db()))
    return render_template(
        "index.html",
        teacher=get_teacher(),
        assignment=get_assignment(),
        stats=get_stats(get_roster(), get_feedback_map()),
    )


@app.route("/pending")
def pending_page():
    con = get_db()
    rows = con.execute(
        """
        SELECT p.*, s.name AS student_name, s.student_no AS matched_no,
               (SELECT MAX(r.created_at) FROM pending_replies r
                 WHERE r.pending_id = p.id AND r.status = 'sent') AS replied_at,
               (SELECT COUNT(*) FROM pending_replies r
                 WHERE r.pending_id = p.id AND r.status = 'sent') AS replied_count
        FROM pending_emails p
        LEFT JOIN students s ON s.id = p.student_id
        WHERE p.status = 'pending'
        ORDER BY p.email_date DESC, p.id DESC
        """
    ).fetchall()
    return render_template(
        "pending.html",
        pending=rows,
        students=get_roster(),
        smtp_ready=smtp_configured(),
    )


@app.get("/pending/<int:pending_id>/feedback")
def pending_feedback_preview(pending_id: int):
    pending = get_pending_email(pending_id)
    if pending is None:
        flash("找不到待处理邮件。", "error")
        return redirect(url_for("pending_page"))
    template_key = request.args.get("template", "").strip()
    if template_key not in PENDING_REPLY_TEMPLATES:
        template_key = pending_template_key(pending["reason"])
    payload = pending_reply_payload(
        pending, template_key, request.args.get("note", "")
    )
    return render_template(
        "pending_feedback.html",
        **payload,
        templates=PENDING_REPLY_TEMPLATES,
        smtp_ready=smtp_configured(),
        dry_run=MAIL_DRY_RUN,
    )


@app.post("/pending/<int:pending_id>/feedback/send")
def pending_feedback_send(pending_id: int):
    pending = get_pending_email(pending_id)
    if pending is None:
        flash("找不到待处理邮件。", "error")
        return redirect(url_for("pending_page"))
    template_key = request.form.get("template", "").strip()
    if template_key not in PENDING_REPLY_TEMPLATES:
        template_key = pending_template_key(pending["reason"])
    payload = pending_reply_payload(
        pending, template_key, request.form.get("note", "")
    )
    back = url_for(
        "pending_feedback_preview",
        pending_id=pending_id,
        template=payload["template_key"],
        note=payload["note"],
    )
    if not payload["can_send"]:
        flash("这封邮件没有可用的发件人地址，无法反馈。", "error")
        return redirect(back)
    if not smtp_configured() and not MAIL_DRY_RUN:
        flash("SMTP 未配置，不能直接发送；请下载 .eml 后手动发送。", "error")
        return redirect(back)

    msg = build_pending_reply_message(payload)
    status, error, message_id = "sent", "", ""
    if MAIL_DRY_RUN:
        message_id = send_one_message(payload["to_email"], msg)
        status = "dry-run"
    else:
        server = None
        try:
            server = open_smtp()
            message_id = send_one_message(payload["to_email"], msg, server)
        except Exception as exc:  # noqa: BLE001
            status, error = "failed", str(exc)
        finally:
            if server is not None:
                try:
                    server.quit()
                except Exception:
                    pass

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    con = get_db()
    con.execute(
        """
        INSERT INTO pending_replies
            (pending_id, to_email, template_key, subject, message_id,
             status, error, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            pending_id,
            payload["to_email"],
            payload["template_key"],
            payload["subject"],
            message_id,
            status,
            error[:500],
            now,
        ),
    )
    removed = False
    if status == "sent" and request.form.get("ignore_after") == "1":
        cursor = con.execute(
            """
            UPDATE pending_emails SET status='ignored', resolved_at=?
            WHERE id=? AND status='pending'
            """,
            (now, pending_id),
        )
        removed = cursor.rowcount > 0
    con.commit()

    if status == "failed":
        flash(f"发送失败：{error or '未知错误'}", "error")
        return redirect(back)

    if status == "dry-run":
        flash(f"演练模式：没有真实发送，仅记录（收件人 {payload['to_email']}）。", "success")
    else:
        flash(f"已向 {payload['to_email']} 发送模板反馈。", "success")
    if removed:
        flash("这封待处理邮件已从列表移除。", "success")
    return redirect(url_for("pending_page"))


@app.get("/pending/<int:pending_id>/feedback.eml")
def pending_feedback_eml(pending_id: int):
    pending = get_pending_email(pending_id)
    if pending is None:
        flash("找不到待处理邮件。", "error")
        return redirect(url_for("pending_page"))
    template_key = request.args.get("template", "").strip()
    if template_key not in PENDING_REPLY_TEMPLATES:
        template_key = pending_template_key(pending["reason"])
    payload = pending_reply_payload(
        pending, template_key, request.args.get("note", "")
    )
    if not payload["can_send"]:
        flash("这封邮件没有可用的发件人地址，无法生成反馈。", "error")
        return redirect(
            url_for("pending_feedback_preview", pending_id=pending_id)
        )
    msg = build_pending_reply_message(payload)
    filename = safe_filename(
        f"模板反馈_{payload['to_name']}_{COURSE}"
        f"{get_assignment()['seq_no']:02d}.eml"
    )
    return send_file(
        io.BytesIO(msg.as_bytes()),
        as_attachment=True,
        download_name=filename,
        mimetype="message/rfc822",
    )


@app.post("/pending/<int:pending_id>/resolve")
def pending_resolve(pending_id: int):
    con = get_db()
    pending = con.execute(
        "SELECT * FROM pending_emails WHERE id=?", (pending_id,)
    ).fetchone()
    if pending is None:
        flash("找不到待处理邮件。", "error")
        return redirect(url_for("pending_page"))
    student_id = request.form.get("student_id", "").strip()
    if not student_id.isdigit():
        flash("请先选择要入库的学生。", "error")
        return redirect(url_for("pending_page"))
    student = con.execute(
        "SELECT * FROM students WHERE id=?", (int(student_id),)
    ).fetchone()
    if student is None:
        flash("找不到这个学生。", "error")
        return redirect(url_for("pending_page"))

    try:
        msg = fetch_imap_message(pending["uid"])
        result = ingest_email_message(msg, "pending-manual", forced_student=student)
    except Exception as exc:  # noqa: BLE001
        flash(f"读取邮件失败：{exc}", "error")
        return redirect(url_for("pending_page"))

    if result.get("status") == "accepted":
        con.execute(
            "UPDATE pending_emails SET status='resolved', resolved_at=? WHERE id=?",
            (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), pending_id),
        )
        con.commit()
        try:
            mark_imap_seen(pending["uid"])
        except Exception:
            pass
        flash(
            f"已入库：{student['name']} / {result.get('filename', '')}",
            "success",
        )
    else:
        flash(f"未入库：{result.get('reason', '未知原因')}", "error")
    return redirect(url_for("pending_page"))


@app.post("/pending/ignore-all")
def pending_ignore_all():
    con = get_db()
    count = con.execute(
        "SELECT COUNT(*) FROM pending_emails WHERE status='pending'"
    ).fetchone()[0]
    if count == 0:
        flash("当前没有待处理邮件。", "error")
        return redirect(url_for("pending_page"))
    con.execute(
        "UPDATE pending_emails SET status='ignored', resolved_at=? WHERE status='pending'",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"),),
    )
    con.commit()
    flash(f"已忽略全部 {count} 封待处理邮件。", "success")
    return redirect(url_for("pending_page"))


@app.post("/pending/<int:pending_id>/ignore")
def pending_ignore(pending_id: int):
    con = get_db()
    con.execute(
        "UPDATE pending_emails SET status='ignored', resolved_at=? WHERE id=?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), pending_id),
    )
    con.commit()
    flash("已忽略这封待处理邮件。", "success")
    return redirect(url_for("pending_page"))


@app.get("/assignments")
def assignments():
    existing = get_all_assignments()
    edit = next((a for a in existing if str(a["id"]) == request.args.get("edit")), None)
    return render_template("assignments.html", teacher=get_teacher(), edit=edit,
                           today=term_start() or datetime.now().date().isoformat(), term_start=term_start(),
                           next_seq=existing[0]["seq_no"] + 1 if existing else 1,
                           **roster.summary(get_db()))


@app.post("/assignment/new")
def assignment_new():
    con = get_db()
    first = not get_all_assignments()
    if first:
        start = request.form.get("term_start", term_start()).strip()
        try:
            start = datetime.strptime(start, "%Y-%m-%d").date().isoformat()
        except ValueError:
            flash("请设置学期收件起始日期。", "error")
            return redirect(url_for("assignments"))
    seq_raw = request.form.get("seq_no", "").strip()
    due_raw = request.form.get("due_at", "").strip()
    group = request.form.get("group_name", "").strip()
    if not re.fullmatch(r"[0-9]{1,2}", seq_raw) or not 1 <= int(seq_raw) <= 99:
        flash("作业次数请填 1–99。", "error")
        return redirect(url_for("assignments"))
    if group not in ("", "A", "B"):
        flash("组别只能是 A、B 或全部。", "error")
        return redirect(url_for("assignments"))
    try:
        due = datetime.strptime(
            due_raw.replace("T", " ")[:16], "%Y-%m-%d %H:%M"
        ).strftime("%Y-%m-%d %H:%M")
    except ValueError:
        flash("请填写正确的截止时间。", "error")
        return redirect(url_for("assignments"))

    seq = int(seq_raw)
    course = con.execute("SELECT * FROM courses ORDER BY id LIMIT 1").fetchone()
    existing = con.execute(
        "SELECT * FROM assignments WHERE course_id=? AND seq_no=?",
        (course["id"], seq),
    ).fetchone()
    if not con.execute("SELECT 1 FROM students WHERE ?='' OR group_name=?", (group, group)).fetchone():
        flash("该组还没有学生，请先核对名单或更改组别。", "error")
        return redirect(url_for("roster_page"))
    if first:
        if start > due[:10]:
            flash("起始日期应在截止日期或之前。", "error")
            return redirect(url_for("assignments"))
        con.execute("INSERT OR REPLACE INTO app_settings VALUES('term_start',?)", (start,))
    if existing:
        if request.form.get("edit_id") != str(existing["id"]):
            flash("该次数已经存在，请在列表里选择「修改」或「切换」。", "error")
            return redirect(url_for("assignments"))
        con.execute(
            "UPDATE assignments SET group_name=?, due_at=? WHERE id=?",
            (group, due, existing["id"]),
        )
        assignment_id = existing["id"]
    else:
        if request.form.get("edit_id"):
            flash("修改时无法更换作业次数。", "error")
            return redirect(url_for("assignments"))
        cur = con.execute(
            """
            INSERT INTO assignments (course_id, seq_no, title, due_at, group_name)
            VALUES (?, ?, ?, ?, ?)
            """,
            (course["id"], seq, f"第{seq:02d}次作业", due, group),
        )
        assignment_id = cur.lastrowid
    con.execute(
        """
        INSERT INTO app_settings (key, value) VALUES ('active_assignment_id', ?)
        ON CONFLICT(key) DO UPDATE SET value=excluded.value
        """,
        (str(assignment_id),),
    )
    con.commit()
    flash(
        f"已切换到第{seq:02d}次作业（{group or '全部'}组，截止 {due}）。",
        "success",
    )
    return redirect(url_for("index"))


def collect_context(results=None) -> dict:
    teacher = get_teacher()
    return {
        "teacher": teacher,
        "assignment": get_assignment(),
        "imap_ready": imap_configured(),
        "smtp_ready": smtp_configured(),
        "imap_host": current_term().mail['imap_host'] or "imap.qq.com",
        "imap_port": current_term().mail['imap_port'] or 993,
        "imap_user": current_term().mail['imap_user'] or ("" if teacher["email"] == "teacher@example.invalid" else teacher["email"]),
        "term_start": term_start(),
        "results": results,
    }


@app.route("/collect")
def collect_page():
    return render_template("collect.html", **collect_context())


@app.post("/collect/imap-config")
def collect_imap_config():
    """Save a fresh QQ/Foxmail 授权码, optionally testing it right away."""
    host = request.form.get("imap_host", "").strip() or "imap.qq.com"
    user = request.form.get("imap_user", "").strip()
    try:
        port = int(request.form.get("imap_port", "").strip() or 993)
    except ValueError:
        port = 993
    code = request.form.get("imap_password", "").strip()

    updates = {"imap_host": host, "imap_port": port, "imap_user": user}
    if code:
        updates.update(
            {
                "imap_password": code,
                # QQ/Foxmail uses the same 授权码 for SMTP, so keep them in
                # sync when a new code is saved.
                "smtp_host": request.form.get("smtp_host", "").strip()
                or "smtp.qq.com",
                "smtp_port": 465,
                "smtp_user": user,
                "smtp_password": code,
            }
        )
    if not valid_email(user) or user == "teacher@example.invalid":
        flash("请填写有效的收件邮箱。", "error")
        return redirect(url_for("collect_page"))
    if not code and (current_term().mail['imap_password'] or current_term().mail['smtp_password']) and (user != current_term().mail['imap_user'] or host != current_term().mail['imap_host'] or port != current_term().mail['imap_port']):
        flash("更换邮箱或服务器时请重新填写授权码。", "error")
        return redirect(url_for("collect_page"))
    current_term().save_mail(updates)
    with get_db() as con:
        con.execute("UPDATE teachers SET email=? WHERE id=?", (user, get_teacher()["id"]))

    if request.form.get("action") == "test":
        if not imap_configured():
            flash("还没有填写授权码。", "error")
            return redirect(url_for("collect_page"))
        messages = []
        imap_ok = False
        for test in (test_imap_login, test_smtp_login):
            try:
                messages.append(test())
                imap_ok = True
            except MailboxError as exc:
                messages.append(str(exc))
        flash("\n".join(messages), "success" if imap_ok else "error")
    else:
        flash("已保存。下次“立即收取”会用新授权码。", "success")
    return redirect(url_for("collect_page"))


@app.post("/collect/imap")
def collect_imap():
    if not imap_configured():
        flash("IMAP 未配置，请先填写 Foxmail 授权码。", "error")
        return redirect(url_for("collect_page"))
    try:
        include_read = request.form.get("include_read") == "1"
        results = collect_imap_messages(include_read=include_read)
        if request.form.get("send_receipt") == "1":
            send_receipts(results)
    except MailboxError as exc:
        flash(str(exc), "error")
        return redirect(url_for("collect_page"))
    except Exception as exc:  # noqa: BLE001
        flash(f"收取失败：{exc}", "error")
        return redirect(url_for("collect_page"))
    accepted = sum(1 for r in results if r.get("status") == "accepted")
    flash(f"本次扫描：接收 {accepted} 份，其余 {len(results) - accepted} 条进入待处理/错误。", "success")
    return render_template("collect.html", **collect_context(results))


@app.post("/collect/eml")
def collect_eml():
    file = request.files.get("eml")
    if not file or not file.filename:
        flash("请选择一个 .eml 文件。", "error")
        return redirect(url_for("collect_page"))
    try:
        msg = BytesParser(policy=policy.default).parsebytes(file.read())
        result = ingest_email_message(msg, "eml-upload")
        if request.form.get("send_receipt") == "1":
            send_receipts([result])
    except Exception as exc:  # noqa: BLE001
        flash(f"解析邮件失败：{exc}", "error")
        return redirect(url_for("collect_page"))
    flash(
        "已接收：" + result["student"]["name"]
        if result["status"] == "accepted"
        else "未接收：" + result.get("reason", ""),
        "success" if result["status"] == "accepted" else "error",
    )
    return render_template(
        "collect.html", **collect_context([result])
    )


@app.route("/teacher")
def teacher():
    assignment = get_assignment()
    roster = get_roster()
    feedback = get_feedback_map(assignment["id"])
    return render_template(
        "teacher.html",
        teacher=get_teacher(),
        assignment=assignment,
        roster=roster,
        feedback=feedback,
        missing_students=[r for r in roster if not r["submission_id"] and not r["grade"]],
        stats=get_stats(roster, feedback),
        is_late=is_late,
        smtp_ready=smtp_configured(),
    )


@app.route("/api/ink/<int:submission_id>", methods=["GET", "PUT"])
def ink_data(submission_id: int):
    con = get_db()
    assignment = get_assignment()
    sub = con.execute("""
        SELECT sub.*, s.student_no FROM submissions sub
        JOIN students s ON s.id=sub.student_id
        JOIN assignments a ON a.id=sub.assignment_id
        JOIN enrollments e ON e.course_id=a.course_id AND e.student_id=s.id
        WHERE sub.id=? AND a.id=? AND (a.group_name='' OR s.group_name=a.group_name)
    """, (submission_id, assignment["id"])).fetchone()
    if sub is None:
        return jsonify(error="当前作业已切换，请重新打开。"), 409
    try:
        base = Path(sub["stored_path"])
        if request.method == "PUT":
            revision = ink.write(con, sub, base, request.get_json(silent=True))
            return jsonify(revision=revision)
        document = ink.document_key(sub, base)
        if request.args.get("document") != document:
            raise ink.Conflict("作业底稿已更新，请重新打开。")
        if "pdf" in request.args:
            return send_file(base, mimetype="application/pdf", conditional=True)
        return jsonify(**ink.read(con, sub), document=document)
    except ink.Conflict as exc:
        return jsonify(error=str(exc)), 409
    except PyPdfError:
        app.logger.exception("PDF page validation failed for submission %d", submission_id)
        return jsonify(error="无法读取 PDF 页数，笔迹尚未保存。请保留本页，检查原稿。"), 422
    except sqlite3.OperationalError:
        app.logger.exception("Ink database error for submission %d", submission_id)
        return jsonify(error="本机数据库暂时无法读写。请保留本页，稍后重试保存。"), 503
    except ValueError:
        return jsonify(error="笔迹数据或页码无效，未保存。"), 400
    except OSError:
        return jsonify(error="无法读取作业文件，请检查原稿。"), 404


@app.get("/ink/<int:submission_id>/preview.pdf")
def ink_preview(submission_id: int):
    sub = get_db().execute("SELECT * FROM submissions WHERE id=? AND assignment_id=?",
                           (submission_id, get_active_assignment_id())).fetchone()
    if not sub:
        return "当前作业已切换。", 409
    student = get_db().execute("SELECT * FROM students WHERE id=?", (sub["student_id"],)).fetchone()
    assignment = get_assignment()
    path = build_final_pdf(student, assignment, "", "", sub)
    return send_file(path, mimetype="application/pdf",
                     download_name=f"{student['name']}_{assignment['title']}_批改.pdf")


def grading_queue():
    return [row for row in get_roster() if row["submission_id"]]


@app.route("/grade/<int:submission_id>")
def grade_page(submission_id: int, draft=None):
    queue = grading_queue()
    row = next((r for r in queue if r["submission_id"] == submission_id), None)
    if row is None:
        flash("提交不在当前作业名单内，请核对所选作业。", "error")
        return redirect(url_for("teacher"))
    assignment = get_assignment()
    submission = dict(row, id=submission_id, student_id=row["id"], assignment_id=assignment["id"],
                      student_name=row["name"], student_email=row["email"], assignment_title=assignment["title"])
    try:
        base = Path(submission["stored_path"])
        document = ink.document_key(submission, base)
    except OSError:
        flash("无法打开提交的 PDF，请检查原稿文件。", "error")
        return redirect(url_for("teacher"))
    index = queue.index(row)
    return render_template(
        "ink_grade.html",
        previous=queue[index-1] if index else None,
        following=queue[index+1] if index+1 < len(queue) else None,
        document=document,
        teacher=get_teacher(),
        submission=submission,
        grade=row if row["grade"] else None,
        version=grading.version(submission),
        draft=draft,
        grades=GRADES,
        remaining=sum(not r["grade"] and r["submission_id"] != submission_id for r in queue),
        completed=sum(bool(r["grade"]) for r in queue),
        total=len(queue),
        late=is_late(row["submitted_at"], assignment["due_at"]),
    )


@app.post("/grade/<int:submission_id>")
def save_grade(submission_id: int):
    grade = request.form.get("grade", "").strip()
    comment = request.form.get("comment", "").strip()[:2000]
    if grade not in GRADES:
        flash("请选择一个成绩等级。", "error")
        return redirect(url_for("grade_page", submission_id=submission_id))

    queue = grading_queue()
    row = next((r for r in queue if r["submission_id"] == submission_id), None)
    if row is None:
        flash("提交不在当前作业名单内，未保存。请核对所选作业。", "error")
        return redirect(url_for("teacher"))
    try:
        grading.save(get_db(), submission_id, request.form.get("version"), grade, comment)
    except grading.GradeConflict as exc:
        flash(f"{exc}已重新载入，请核对 PDF 和成绩。", "error")
        return grade_page(submission_id, draft={"grade": grade, "comment": comment}), 409

    message = f"{row['name']} · 已保存 {grade}。"
    if request.form.get("action") == "next":
        # Re-read after the commit to skip work completed in another window.
        pending = [r for r in grading_queue() if not r["grade"]]
        if pending:
            number = row["student_no"]
            target = next((r for r in pending if r["student_no"] > number), pending[0])
            flash(message, "success")
            return redirect(url_for("grade_page", submission_id=target["submission_id"]))
        message += "本次已提交的作业全部批改完成。"
    flash(message, "success")
    return redirect(url_for("teacher", resume=1))


@app.route("/pdf/<int:submission_id>")
def serve_pdf(submission_id: int):
    submission = get_db().execute(
        "SELECT * FROM submissions WHERE id = ?", (submission_id,)
    ).fetchone()
    if submission is None or not Path(submission["stored_path"]).is_file():
        return "找不到提交的 PDF，请检查本机作业文件。", 404
    return send_file(
        submission["stored_path"],
        mimetype="application/pdf",
        as_attachment=False,
        download_name=submission["original_filename"],
    )


@app.route("/final/<int:student_id>.pdf")
def final_pdf(student_id: int):
    assignment = get_assignment()
    submission = get_submission(student_id, assignment["id"])
    grade = get_grade(student_id, assignment["id"])
    student = get_db().execute("SELECT * FROM students WHERE id = ?", (student_id,)).fetchone()
    if not submission or not grade:
        flash("这份作业还没有批改。", "error")
        return redirect(url_for("teacher"))
    path = build_final_pdf(student, assignment, grade["grade"], grade["comment"], submission)
    return send_file(
        path,
        mimetype="application/pdf",
        as_attachment=False,
        download_name=f"{student['name']}_{COURSE}{assignment['seq_no']:02d}_批改.pdf",
    )


@app.route("/export/xlsx")
def export_xlsx():
    path = build_xlsx()
    return send_file(
        path,
        as_attachment=True,
        download_name=path.name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


def selected_missing_students() -> list[sqlite3.Row]:
    ids = {
        int(value)
        for value in request.form.getlist("student_ids")
        if value.strip().isdigit()
    }
    return [s for s in get_missing_students() if s["id"] in ids]


def reminder_zip(students: list[sqlite3.Row]) -> io.BytesIO:
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for student in students:
            msg = build_message(student, "missing")
            archive.writestr(
                f"{student['student_no']}_{student['name']}_未交提醒.eml",
                msg.as_bytes(),
            )
    buffer.seek(0)
    return buffer


@app.post("/remind/preview")
def remind_preview():
    students = selected_missing_students()
    if not students:
        flash("请先勾选未交学生。", "error")
        return redirect(url_for("teacher"))
    payload = email_payload(students[0], "missing", None)
    body_html = render_template("email_body.html", **payload)
    return render_template(
        "remind_preview.html",
        students=students,
        payload=payload,
        body_html=body_html,
        smtp_ready=smtp_configured(),
    )


@app.post("/remind/eml")
def remind_eml():
    students = selected_missing_students()
    if not students:
        flash("请先勾选未交学生。", "error")
        return redirect(url_for("teacher"))
    return send_file(
        reminder_zip(students),
        as_attachment=True,
        download_name=f"未交提醒_{get_assignment()['seq_no']:02d}.zip",
        mimetype="application/zip",
    )


@app.post("/remind/send")
def remind_send():
    students = selected_missing_students()
    if not students:
        flash("请先勾选未交学生。", "error")
        return redirect(url_for("teacher"))

    if not smtp_configured():
        # Offer a download when the mailbox is not configured.
        return send_file(
            reminder_zip(students),
            as_attachment=True,
            download_name=f"未交提醒_未配置SMTP_{get_assignment()['seq_no']:02d}.zip",
            mimetype="application/zip",
        )

    messages = [(s["email"], build_message(s, "missing")) for s in students]
    sent, errors = send_messages(messages)
    if errors:
        flash(
            f"已发送 {sent}/{len(students)} 封；失败：{'；'.join(errors[:3])}",
            "error",
        )
    else:
        flash(f"已发送 {sent} 封未交提醒。", "success")
    return redirect(url_for("teacher"))


@app.route("/feedback/batch")
def feedback_batch():
    assignment = get_assignment()
    feedback = get_feedback_map(assignment["id"])
    candidates = []
    for row in get_roster():
        if not (row["submission_id"] and row["grade"]):
            continue
        item = dict(row)
        item["feedback"] = feedback.get(row["id"]) or _empty_feedback()
        item["needs_send"] = item["feedback"]["needs_send"]
        candidates.append(item)
    summary = {
        "graded": len(candidates),
        "sent": sum(1 for row in candidates if row["feedback"]["state"] == "sent"),
        "need": sum(1 for row in candidates if row["needs_send"]),
        "queued": sum(1 for row in candidates if row["feedback"]["queued_count"]),
        "attention": sum(
            1
            for row in candidates
            if row["feedback"]["state"] in ("failed", "stale")
        ),
    }
    return render_template(
        "feedback_batch.html",
        teacher=get_teacher(),
        assignment=assignment,
        candidates=candidates,
        summary=summary,
        smtp_ready=smtp_configured(),
    )


@app.post("/feedback/batch/send")
def feedback_batch_send():
    if not smtp_configured() and not MAIL_DRY_RUN:
        flash("SMTP 未配置，不能批量发送。", "error")
        return redirect(url_for("feedback_batch"))
    ids = {
        int(value)
        for value in request.form.getlist("student_ids")
        if value.strip().isdigit()
    }
    con = get_db()
    con.execute("BEGIN IMMEDIATE")
    feedback = get_feedback_map()
    candidates = [
        row
        for row in get_roster()
        if row["submission_id"] and row["grade"] and row["id"] in ids
    ]
    if any(feedback.get(row["id"], {}).get("queued_count") for row in candidates):
        con.rollback()
        flash("所选学生已有反馈正在排队，本次未重复创建任务。请刷新名单后重试。", "error")
        return redirect(url_for("feedback_batch"))
    if not candidates:
        con.rollback()
        flash("请先勾选已批改学生。", "error")
        return redirect(url_for("feedback_batch"))

    assignment = get_assignment()
    cursor = con.execute(
        """
        INSERT INTO email_jobs
            (assignment_id, kind, status, total, sent, failed, created_at)
        VALUES (?, 'feedback', 'queued', ?, 0, 0, ?)
        """,
        (
            assignment["id"],
            len(candidates),
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ),
    )
    job_id = cursor.lastrowid
    for row in candidates:
        con.execute(
            """
            INSERT INTO email_job_items
                (job_id, student_id, student_no, name, email, status,
                 attempts, last_error, updated_at)
            VALUES (?, ?, ?, ?, ?, 'pending', 0, '', ?)
            """,
            (
                job_id,
                row["id"],
                row["student_no"],
                row["name"],
                row["email"],
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ),
        )
    con.commit()
    ensure_worker()
    flash(f"已加入后台发送队列：{len(candidates)} 封。", "success")
    return redirect(url_for("feedback_job", job_id=job_id))


@app.route("/feedback/job/<int:job_id>")
def feedback_job(job_id: int):
    con = get_db()
    job = con.execute("SELECT * FROM email_jobs WHERE id=?", (job_id,)).fetchone()
    if job is None:
        flash("找不到发送任务。", "error")
        return redirect(url_for("feedback_batch"))
    items = con.execute(
        "SELECT * FROM email_job_items WHERE job_id=? ORDER BY id", (job_id,)
    ).fetchall()
    cancelled = con.execute(
        "SELECT COUNT(*) FROM email_job_items WHERE job_id=? AND status='cancelled'",
        (job_id,),
    ).fetchone()[0]
    return render_template(
        "feedback_job.html",
        job=job,
        job_title=con.execute("SELECT printf('第%02d次作业',seq_no) AS title FROM assignments WHERE id=?", (job["assignment_id"],)).fetchone()["title"],
        items=items,
        cancelled=cancelled,
        smtp_ready=smtp_configured(),
        dry_run=MAIL_DRY_RUN,
    )


@app.get("/api/feedback/job/<int:job_id>")
def api_feedback_job(job_id: int):
    con = get_db()
    job = con.execute("SELECT * FROM email_jobs WHERE id=?", (job_id,)).fetchone()
    if job is None:
        return jsonify({"error": "not found"}), 404
    items = con.execute(
        "SELECT id, student_no, name, email, status, attempts, last_error FROM email_job_items WHERE job_id=? ORDER BY id",
        (job_id,),
    ).fetchall()
    return jsonify(
        {
            "id": job["id"],
            "status": job["status"],
            "total": job["total"],
            "sent": job["sent"],
            "failed": job["failed"],
            "items": [dict(row) for row in items],
        }
    )


@app.post("/feedback/job/<int:job_id>/cancel")
def feedback_job_cancel(job_id: int):
    con = get_db()
    job = con.execute("SELECT * FROM email_jobs WHERE id=?", (job_id,)).fetchone()
    if job is None:
        flash("找不到发送任务。", "error")
        return redirect(url_for("feedback_batch"))
    if job["status"] not in ("queued", "running"):
        flash("这个任务已经结束，不需要停止。", "error")
        return redirect(url_for("feedback_job", job_id=job_id))
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    con.execute(
        "UPDATE email_jobs SET status='cancelled', finished_at=?, error=? WHERE id=?",
        (now, "手动停止：不再发送剩余邮件", job_id),
    )
    con.execute(
        """
        UPDATE email_job_items
        SET status='cancelled', updated_at=?
        WHERE job_id=? AND status IN ('pending','sending')
        """,
        (now, job_id),
    )
    con.commit()
    flash("已停止剩余发送；已经发出的邮件不会撤回。", "success")
    return redirect(url_for("feedback_job", job_id=job_id))


@app.post("/feedback/job/<int:job_id>/retry-failed")
def feedback_job_retry(job_id: int):
    con = get_db()
    job = con.execute("SELECT * FROM email_jobs WHERE id=?", (job_id,)).fetchone()
    if job is None:
        flash("找不到发送任务。", "error")
        return redirect(url_for("feedback_batch"))
    failed = con.execute(
        "SELECT COUNT(*) FROM email_job_items WHERE job_id=? AND status IN ('failed','paused')",
        (job_id,),
    ).fetchone()[0]
    if failed == 0:
        flash("这个任务没有失败项。", "error")
        return redirect(url_for("feedback_job", job_id=job_id))
    con.execute(
        """
        UPDATE email_job_items
        SET status='pending', attempts=0, last_error='', updated_at=?
        WHERE job_id=? AND status IN ('failed','paused')
        """,
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), job_id),
    )
    con.execute(
        "UPDATE email_jobs SET status='queued', finished_at=NULL, failed=0 WHERE id=?",
        (job_id,),
    )
    con.commit()
    ensure_worker()
    flash(f"已把 {failed} 封失败邮件重新加入队列。", "success")
    return redirect(url_for("feedback_job", job_id=job_id))


@app.route("/feedback/logs")
def feedback_logs():
    con = get_db()
    rows = con.execute(
        """
        SELECT l.*, s.name AS student_name
        FROM email_log l LEFT JOIN students s ON s.id = l.student_id
        ORDER BY l.id DESC LIMIT 300
        """
    ).fetchall()
    pending_replies = con.execute(
        """
        SELECT r.*, p.sender AS original_sender, p.subject AS original_subject
        FROM pending_replies r
        JOIN pending_emails p ON p.id = r.pending_id
        ORDER BY r.id DESC LIMIT 100
        """
    ).fetchall()
    return render_template(
        "feedback_logs.html",
        logs=rows,
        pending_replies=pending_replies,
        reply_templates=PENDING_REPLY_TEMPLATES,
    )


@app.route("/email/<int:student_id>")
def email_preview(student_id: int):
    con = get_db()
    student = con.execute("SELECT * FROM students WHERE id = ?", (student_id,)).fetchone()
    if student is None:
        flash("找不到这个学生。", "error")
        return redirect(url_for("teacher"))
    assignment = get_assignment()
    submission = get_submission(student_id, assignment["id"])
    grade = get_grade(student_id, assignment["id"])

    if grade and not submission:
        flash("已登记线下成绩，无需发送未交提醒。", "error")
        return redirect(url_for("teacher"))

    if submission and grade is None:
        flash("请先给这份作业一个等级。", "error")
        return redirect(url_for("teacher"))

    kind = "graded" if submission and grade else "missing"
    final_path = None
    if kind == "graded":
        final_path = build_final_pdf(
            student, assignment, grade["grade"], grade["comment"], submission
        )
    payload = email_payload(student, kind, grade)
    grade_style = GRADE_COLORS.get(grade["grade"], GRADE_COLORS["A"]) if grade else None
    body_html = render_template("email_body.html", **payload, grade_style=grade_style)
    body_text = render_template("email_body.txt", **payload)
    attachment_name = f"{student['name']}_{COURSE}{assignment['seq_no']:02d}_批改.pdf"
    feedback = get_feedback_map(assignment["id"]).get(
        student_id, _empty_feedback()
    )

    return render_template(
        "email_preview.html",
        **payload,
        feedback=feedback,
        body_html=body_html,
        body_text=body_text,
        submission=submission,
        final_path=final_path,
        attachment_name=attachment_name,
        grade_style=grade_style,
        smtp_ready=smtp_configured(),
    )


@app.post("/email/<int:student_id>/send")
def send_feedback(student_id: int):
    con = get_db()
    student = con.execute("SELECT * FROM students WHERE id = ?", (student_id,)).fetchone()
    if student is None:
        flash("找不到这个学生。", "error")
        return redirect(url_for("teacher"))
    assignment = get_assignment()
    submission = get_submission(student_id, assignment["id"])
    grade = get_grade(student_id, assignment["id"])
    if not submission or not grade:
        flash("这份作业还没有批改，不能发送反馈。", "error")
        return redirect(url_for("teacher"))
    if not smtp_configured():
        flash("SMTP 未配置，暂时不能真实发送；可以下载 .eml。", "error")
        return redirect(url_for("email_preview", student_id=student_id))

    final_path = build_final_pdf(
        student, assignment, grade["grade"], grade["comment"], submission
    )
    msg = build_message(student, "graded", grade, final_path)
    previous = get_feedback_map(assignment["id"]).get(
        student_id, _empty_feedback()
    )
    sent, errors = send_messages([(student["email"], msg)])
    error_text = "；".join(errors[:3])
    log_email(
        con,
        None,
        assignment["id"],
        student_id,
        "feedback",
        student["email"],
        str(msg["Subject"]),
        "",
        "sent" if sent and not errors else "failed",
        error_text,
    )
    con.commit()
    if errors or not sent:
        flash(f"发送失败：{error_text or '未知错误'}", "error")
    elif previous["sent_count"]:
        flash(
            f"反馈已再次发送到 {student['email']}（此前已发 {previous['sent_count']} 次）。",
            "success",
        )
    else:
        flash(f"反馈已发送到 {student['email']}。", "success")
    return redirect(url_for("email_preview", student_id=student_id))


@app.route("/email/<int:student_id>/download.eml")
def download_eml(student_id: int):
    con = get_db()
    student = con.execute("SELECT * FROM students WHERE id = ?", (student_id,)).fetchone()
    assignment = get_assignment()
    submission = get_submission(student_id, assignment["id"])
    grade = get_grade(student_id, assignment["id"])
    if grade and not submission:
        flash("已登记线下成绩，无需发送未交提醒。", "error")
        return redirect(url_for("teacher"))

    if submission and grade is None:
        flash("请先批改。", "error")
        return redirect(url_for("teacher"))
    kind = "graded" if submission and grade else "missing"
    final_path = None
    if kind == "graded":
        final_path = build_final_pdf(
            student, assignment, grade["grade"], grade["comment"], submission
        )
    path = build_eml(student, kind, grade, final_path)
    return send_file(
        path,
        as_attachment=True,
        download_name=f"{student['name']}_{kind}.eml",
        mimetype="message/rfc822",
    )


@app.route("/health")
def health():
    return {"ok": True, "app": "gradeflow", "version": 1, "instance": INSTANCE}


roster.register(app, get_db, get_teacher)
directory.register(app, get_teacher)
terms.mount(app, get_teacher)


def initialize():
    term = current_term()
    with term.lock:
        if term.ready:
            return
        term.prepare()
        with app.app_context():
            init_db()
            if get_db().execute("SELECT 1 FROM email_jobs WHERE status IN ('running','queued')").fetchone():
                ensure_worker()
        term.ready = True


if __name__ == "__main__":
    import webbrowser
    from urllib.request import urlopen
    from werkzeug.serving import make_server

    base_url = f"http://127.0.0.1:{PORT}"
    start_url = base_url + "/terms"
    if "--open" in sys.argv:
        try:
            with urlopen(base_url + "/health", timeout=2) as response:
                service = json.load(response)
                if service.get("app") == "gradeflow":
                    if service.get("version") != 1 or service.get("instance") != INSTANCE:
                        print("该端口已有其他版本或学期在运行。请先保存工作，关闭旧服务窗口，再重新启动。")
                        sys.exit(1)
                    webbrowser.open(start_url)
                    sys.exit(0)
        except (OSError, ValueError):
            pass
    # Bind first. A second launcher must not reset an in-flight mail queue.
    print(f"GradeFlow   {start_url}", flush=True)
    with make_server("127.0.0.1", PORT, app, threaded=True) as server:
        initialize()
        if "--open" in sys.argv:
            webbrowser.open(start_url)
        server.serve_forever()
