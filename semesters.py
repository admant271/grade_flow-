"""One local workspace, with stable URLs and isolated storage for each semester."""
from contextlib import closing
from contextvars import ContextVar
from datetime import date
import hashlib
import json
import re
import sqlite3
import threading

from flask import flash, redirect, render_template, request, url_for
from werkzeug.exceptions import NotFound

import database


def read_roster(path):
    with closing(sqlite3.connect(path.as_uri() + "?mode=ro", uri=True)) as con:
        rows = con.execute("""
            SELECT student_no, name, class_name, email, group_name
            FROM students ORDER BY student_no
        """).fetchall()
    if not rows:
        raise ValueError("来源学期没有学生，请选择空白名单。")
    return rows


class Semester:
    def __init__(self, key, name, home):
        self.key, self.name, self.home = key, name, home
        self.prefix = "" if key == "main" else f"/t/{key}"
        self.data = home / "data"
        self.db = self.data / "gradeflow.sqlite3"
        self.config = home / "mail_config.json"
        self.ready = self.worker_started = False
        self.lock = threading.RLock()

        self.mail = {}

    def prepare(self):
        for subdir in ("uploads", "final", "outbox", "exports"):
            (self.data / subdir).mkdir(parents=True, exist_ok=True)
        self.load_mail()

    def load_mail(self):
        try:
            data = json.loads(self.config.read_text(encoding="utf-8")) if self.config.exists() else {}
        except (OSError, ValueError):
            data = {}

        def setting(key, default=""):
            return str(data.get(key) or default).strip()

        self.mail = {
            "imap_host": setting("imap_host"), "imap_port": int(setting("imap_port", 993)),
            "imap_user": setting("imap_user"), "imap_password": setting("imap_password"),
            "smtp_host": setting("smtp_host"), "smtp_port": int(setting("smtp_port", 465)),
            "smtp_user": setting("smtp_user"), "smtp_password": setting("smtp_password"),
        }
        self.max_mb = int(setting("max_pdf_mb", 50))

    def save_mail(self, updates):
        with self.lock:
            data = json.loads(self.config.read_text(encoding="utf-8")) if self.config.exists() else {}
            data.update({k: v for k, v in updates.items() if v is not None and str(v).strip()})
            tmp = self.config.with_suffix(".json.tmp")
            tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
            tmp.replace(self.config)
            self.load_mail()

    def stats(self):
        with closing(sqlite3.connect(self.db.as_uri() + "?mode=ro", uri=True)) as con:
            return con.execute("""
                SELECT (SELECT count(*) FROM students), (SELECT count(*) FROM assignments),
                       (SELECT value FROM app_settings WHERE key='term_start')
            """).fetchone()


class Semesters:
    def __init__(self, home, name):
        self.folder = home / "semesters"
        self.lock = threading.RLock()
        main = Semester("main", name, home)
        self.current = ContextVar("semester", default=main)
        self.items = {main.key: main}
        if self.folder.is_dir():
            for path in sorted(self.folder.iterdir(), key=lambda p: p.stat().st_mtime, reverse=True):
                if not re.fullmatch("[a-f0-9]{16}", path.name):
                    continue
                db = path / "data/gradeflow.sqlite3"
                if not db.is_file():
                    continue
                with closing(sqlite3.connect(db.as_uri() + "?mode=ro", uri=True)) as con:
                    row = con.execute("SELECT value FROM app_settings WHERE key='term_name'").fetchone()
                if row:
                    self.items[path.name] = Semester(path.name, row[0], path)

    def create(self, name, source, start):
        name = " ".join(name.split())
        if not 1 <= len(name) <= 40 or re.search(r"[\x00-\x1f]", name):
            raise ValueError("请填写 1 至 40 个字的学期名称。")
        try:
            start = date.fromisoformat(start).isoformat()
        except ValueError:
            raise ValueError("请选择有效的收件起始日。") from None
        with self.lock:
            if any(s.name.casefold() == name.casefold() for s in self.items.values()):
                raise ValueError("学期名称已存在，请直接打开已有学期，或换一个名称。")
            if source == "empty":
                rows = []
            elif source in self.items:
                rows = read_roster(self.items[source].db)
            else:
                raise ValueError("请选择有效的名单来源。")
            key = hashlib.sha256(name.casefold().encode()).hexdigest()[:16]
            term = Semester(key, name, self.folder / key)
            if term.home.exists():
                raise ValueError("已有同名学期目录，未覆盖任何数据。")
            term.home.mkdir(parents=True)
            term.data.mkdir()
            # Only publish a complete database. No source attachments, log or credentials.
            pending = term.data / "building.sqlite3"
            with closing(sqlite3.connect(pending)) as con:
                database.create_tables(con)
                with con:
                    con.executemany("INSERT INTO app_settings(key,value) VALUES (?,?)",
                                    [("term_name", name), ("term_start", start)])
                    con.executemany("""
                        INSERT INTO students(student_no,name,class_name,email,group_name)
                        VALUES (?,?,?,?,?)
                    """, rows)
            pending.rename(term.db)
            self.items[key] = term
            return term

    def mount(self, app, get_teacher):
        # Bind before Flask matches the request. url_for then includes the same prefix
        # for every form, attachment, static asset and AJAX request in the tab.
        inner = app.wsgi_app

        def dispatch(environ, start_response):
            path = environ.get("PATH_INFO", "")
            key = "main"
            if path.startswith("/t/"):
                key, _, remainder = path[3:].partition("/")
                if key == "main" or key not in self.items:
                    return NotFound()(environ, start_response)
                environ["SCRIPT_NAME"] = environ.get("SCRIPT_NAME", "") + "/t/" + key
                environ["PATH_INFO"] = "/" + remainder
            token = self.current.set(self.items[key])
            try:
                return inner(environ, start_response)
            finally:
                self.current.reset(token)

        app.wsgi_app = dispatch

        @app.get("/terms")
        def terms_page():
            active = self.current.get()
            entries = []
            with self.lock:
                terms = list(self.items.values())
            for term in terms:
                total, assignments, start = term.stats()
                if term.key == active.key:
                    active_total = total
                if term.key == "main" and not total and not assignments:
                    continue
                entries.append(dict(key=term.key, name=term.name, url=term.prefix + "/",
                                    total=total, assignments=assignments, start=start))
            return render_template("terms.html", teacher=get_teacher(), entries=entries,
                                   active_key=active.key, active_total=active_total, today=date.today().isoformat())

        @app.post("/terms")
        def terms_create():
            try:
                created = self.create(request.form.get("name", ""),
                                      request.form.get("source", ""),
                                      request.form.get("term_start", ""))
            except ValueError as exc:
                flash(str(exc), "error")
                return redirect(url_for("terms_page"))
            except (OSError, sqlite3.Error):
                app.logger.exception("Semester creation failed")
                flash("创建未完成。请检查磁盘空间、写入权限和名单来源，原学期已保留。", "error")
                return redirect(url_for("terms_page"))
            flash(f"已创建并打开「{created.name}」。请核对名单后创建第一次作业。", "success")
            return redirect(created.prefix + "/", code=303)
