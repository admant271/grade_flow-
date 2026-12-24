"""Roster fields are independent of homework and grades."""
import io
import re

from flask import flash, redirect, render_template, request, send_file, url_for
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HEADERS = ("学号", "姓名", "班级", "邮箱", "分组")
FIELDS = ("student_no", "name", "class_name", "email", "group_name")
SELECT = "SELECT student_no,name,class_name,email,group_name FROM students"


def summary(con):
    return dict(con.execute("""
        SELECT count(*) AS total, count(*) FILTER(WHERE email='') AS missing_email,
               count(*) FILTER(WHERE group_name='') AS ungrouped,
               count(*) FILTER(WHERE group_name='A') AS group_a,
               count(*) FILTER(WHERE group_name='B') AS group_b FROM students
    """).fetchone())


def validate(values):
    number, name, room, email, group = (str(v or "").strip() for v in values)
    group = group.upper()
    if not re.fullmatch(r"[A-Za-z0-9_-]{1,40}", number):
        raise ValueError("学号须为字母、数字、短横线或下划线，最多 40 位")
    if not name or len(name) > 60 or len(room) > 80:
        raise ValueError("请核对姓名和班级")
    if email and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        raise ValueError("邮箱格式不正确")
    if group not in ("A", "B", ""):
        raise ValueError("分组只能是 A、B 或留空")
    if any(v.startswith(("=", "+", "-", "@")) or re.search(r"[\x00-\x1f]", v)
           for v in (number, name, room, email)):
        raise ValueError("请移除公式或特殊控制字符")
    return number, name, room, email, group


def read_rows(stream):
    try:
        book = load_workbook(stream, read_only=True, data_only=False)
        try:
            data = book.active.iter_rows(max_col=5, values_only=True)
            if tuple(next(data, ())) != HEADERS:
                raise ValueError("请按下载的模板填写，保留首行和列顺序")
            rows = []
            for i, row in enumerate(data, 2):
                if i > 5001:
                    raise ValueError("一次最多导入 5000 行")
                if not any(row):
                    continue
                try:
                    rows.append(validate(row))
                except ValueError as exc:
                    raise ValueError(f"第 {i} 行：{exc}") from exc
            if not rows:
                raise ValueError("表格没有学生记录")
            return rows
        finally:
            book.close()
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError("无法读取文件，请上传有效的 .xlsx 名单") from exc


def save_rows(con, rows, editing=False):
    import database
    with con:
        con.execute("BEGIN IMMEDIATE")
        locked = con.execute("SELECT 1 FROM assignments").fetchone()
        for number, name, room, email, group in rows:
            existing = con.execute(SELECT + " WHERE student_no=?", (number,)).fetchone()
            if editing and not existing:
                raise ValueError("找不到原学号，请刷新后重试")
            if existing and not editing:
                raise ValueError(f"学号 {number} 重复，请在原记录上修改")
            if locked and (not existing or group != existing["group_name"]):
                raise ValueError("已有作业，为保留应交名单，不能增减学生或调整分组")
            if email and con.execute(
                "SELECT 1 FROM students WHERE lower(email)=lower(?) AND student_no<>?",
                (email, number)
            ).fetchone():
                raise ValueError(f"学号 {number} 的邮箱已被其他学生使用")
            con.execute("""
                INSERT INTO students(student_no,name,class_name,email,group_name)
                VALUES (?,?,?,?,?) ON CONFLICT(student_no) DO UPDATE SET
                name=excluded.name,class_name=excluded.class_name,email=excluded.email,
                group_name=excluded.group_name
            """, (number, name, room, email, group))
        database.enroll_all(con)


def register(app, get_db, get_teacher):
    @app.get("/roster")
    def roster_page():
        con = get_db()
        students = con.execute(SELECT + " ORDER BY student_no").fetchall()
        edit = next((s for s in students if s["student_no"] == request.args.get("edit")), None)
        return render_template("roster.html", teacher=get_teacher(), students=students,
                               edit=edit, **summary(con))

    @app.get("/roster.xlsx")
    def roster_download():
        book = Workbook()
        sheet = book.active
        sheet.title = "学生名单"
        sheet.append(HEADERS)
        for cell, width in zip(sheet[1], (22, 16, 26, 38, 12)):
            cell.fill = PatternFill("solid", fgColor="3730A3")
            cell.font = Font(color="FFFFFF", bold=True)
            sheet.column_dimensions[get_column_letter(cell.column)].width = width
        sheet.column_dimensions["A"].number_format = "@"
        sheet.freeze_panes = "B2"
        template = request.args.get("template") == "1"
        if not template:
            for row in get_db().execute(SELECT + " ORDER BY student_no"):
                sheet.append(tuple(row))
                for cell in sheet[sheet.max_row]:
                    cell.data_type = "s"
            sheet.auto_filter.ref = sheet.dimensions
        stream = io.BytesIO()
        book.save(stream)
        stream.seek(0)
        return send_file(stream, as_attachment=True, download_name="名单模板.xlsx" if template else "学生名单.xlsx")

    @app.post("/roster/import")
    def roster_import():
        try:
            file = request.files.get("file")
            if not file:
                raise ValueError("请选择填好的名单")
            rows = read_rows(file.stream)
            save_rows(get_db(), rows)
            flash(f"已新增 {len(rows)} 人。", "success")
        except ValueError as exc:
            flash(f"未导入任何记录。{exc}", "error")
        return redirect(url_for("roster_page"))

    @app.post("/roster/save")
    def roster_save():
        try:
            row = validate(request.form.get(k, "") for k in FIELDS)
            save_rows(get_db(), [row], editing=request.form.get("edit") == "1")
            flash("名单已保存。", "success")
        except ValueError as exc:
            flash(str(exc), "error")
        return redirect(url_for("roster_page"))

    @app.post("/roster/remove")
    def roster_remove():
        with get_db() as con:
            con.execute("BEGIN IMMEDIATE")
            if con.execute("SELECT 1 FROM assignments").fetchone():
                flash("已有作业，不能移除学生。", "error")
            else:
                number = request.form.get("student_no")
                con.execute("DELETE FROM enrollments WHERE student_id IN (SELECT id FROM students WHERE student_no=?)", (number,))
                con.execute("DELETE FROM students WHERE student_no=?", (number,))
                flash("已从本学期名单移除。", "success")
        return redirect(url_for("roster_page"))
