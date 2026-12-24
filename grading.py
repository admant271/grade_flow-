"""Prevent stale browser tabs from overwriting grades or grading a replacement PDF."""
import hashlib
import json
from datetime import datetime
from pathlib import Path


GRADES = ("A+", "A", "B", "C")


class GradeConflict(Exception):
    pass


def version(row):
    """Submissions keep their ID on replacement. Include the file and grade."""
    try:
        stamp = Path(row["stored_path"]).stat().st_mtime_ns
    except OSError:
        stamp = None
    values = [row[key] for key in (
        "submission_id", "student_id", "assignment_id", "stored_path",
        "submitted_at", "size", "grade", "comment", "graded_at",
    )]
    return hashlib.sha256(json.dumps([stamp, *values]).encode()).hexdigest()


def save(con, submission_id, expected, grade, comment):
    """Return the new version. An unchanged save must not invalidate feedback."""
    if grade not in GRADES:
        raise ValueError("成绩等级无效")
    with con:
        con.execute("BEGIN IMMEDIATE")
        row = con.execute("""
            SELECT sub.*, sub.id AS submission_id, g.grade, g.comment, g.graded_at
            FROM submissions sub
            LEFT JOIN grades g ON g.assignment_id=sub.assignment_id
                              AND g.student_id=sub.student_id
            WHERE sub.id=?
        """, (submission_id,)).fetchone()
        if not row or version(row) != expected:
            raise GradeConflict("提交或成绩已更新，本次修改未保存。")
        if (row["grade"], row["comment"]) == (grade, comment):
            return expected
        graded_at = datetime.now().isoformat(sep=" ", timespec="seconds")
        con.execute("""
            INSERT INTO grades (assignment_id, student_id, grade, comment, graded_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(assignment_id, student_id) DO UPDATE SET
                grade=excluded.grade, comment=excluded.comment, graded_at=excluded.graded_at
        """, (row["assignment_id"], row["student_id"], grade, comment, graded_at))
        return version(dict(row, grade=grade, comment=comment, graded_at=graded_at))
