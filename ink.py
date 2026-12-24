"""Local, editable PDF ink. Coordinates and pen diameters are PDF user units."""
import hashlib
import io
import json
import math
import re
import sqlite3
from datetime import datetime
from functools import lru_cache
from pathlib import Path

from pypdf import PdfReader, PdfWriter
from pypdf.errors import PdfReadError
from pypdf.generic import ArrayObject, DecodedStreamObject, NameObject, NullObject


SCHEMA = """
CREATE TABLE IF NOT EXISTS ink_pages (
    submission_id INTEGER NOT NULL REFERENCES submissions(id) ON DELETE CASCADE,
    source_key TEXT NOT NULL,
    page_no INTEGER NOT NULL,
    revision INTEGER NOT NULL,
    strokes TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (submission_id, source_key, page_no)
);
"""
COLORS = {"red": "0.88 0.10 0.17", "blue": "0.10 0.33 0.86"}


class Conflict(Exception):
    pass


def source_key(sub):
    # Resubmissions can reuse the same submission id and filename.
    path = Path(sub["stored_path"])
    stat = path.stat()
    identity = [sub["assignment_id"], sub["student_id"], str(path), sub["submitted_at"],
                sub["size"], stat.st_size, stat.st_mtime_ns]
    return hashlib.sha256(json.dumps(identity).encode()).hexdigest()


def document_key(sub, base):
    stat = base.stat()
    return f"{source_key(sub)}-{stat.st_mtime_ns}-{stat.st_size}"


def read(con, sub):
    pages = {}
    revision = 0
    for row in con.execute(
        "SELECT page_no, revision, strokes FROM ink_pages WHERE submission_id=? AND source_key=?",
        (sub["id"], source_key(sub)),
    ):
        revision = max(revision, row["revision"])
        if row["strokes"] != "[]":
            pages[row["page_no"]] = json.loads(row["strokes"])
    return {"revision": revision, "pages": pages}


def _reader(stream):
    """Work around empty final cross-reference sections in incremental PDFs."""
    try:
        return PdfReader(stream)
    except PdfReadError:
        # Some scanners append 'xref\ntrailer' with no subsection. Only
        # touch the table addressed by the final startxref, never stream data.
        stream.seek(0, 2)
        stream.seek(max(0, stream.tell() - 4096))
        pointer = re.search(rb"startxref\s+(\d{1,20})\s+%%EOF\s*\Z", stream.read())
        if not pointer:
            raise
        offset = int(pointer[1])
        if offset >= stream.tell():
            raise
        stream.seek(offset)
        empty = re.match(rb"xref\s+(?=trailer\b)", stream.read(128))
        if not empty:
            raise
        # Explicitly declare zero entries. This preserves /Prev and all
        # prior object offsets, leaving the on-disk file and revision intact.
        stream.seek(0)
        copy = io.BytesIO(stream.read(offset + empty.end()))
        copy.seek(0, 2)
        copy.write(b"0 0\n")
        copy.write(stream.read())
        copy.seek(0)
        return PdfReader(copy)


@lru_cache(maxsize=32)
def page_count(path, document):
    # Only cache the integer. Never retain the scanned PDF in memory.
    with path.open("rb") as stream:
        return len(_reader(stream).pages)


def validate(pages, count):
    if not isinstance(pages, dict) or not pages:
        raise ValueError
    budget = 250_000
    for page, strokes in pages.items():
        if not page.isdecimal() or not 1 <= int(page) <= count or str(int(page)) != page:
            raise ValueError
        if not isinstance(strokes, list):
            raise ValueError
        for stroke in strokes:
            if not isinstance(stroke, dict) or set(stroke) != {"color", "points"}:
                raise ValueError
            if stroke["color"] not in ("red", "blue"):
                raise ValueError
            points = stroke["points"]
            if not isinstance(points, list) or not points:
                raise ValueError
            budget -= len(points)
            if budget < 0:
                raise ValueError
            for point in points:
                if not isinstance(point, list) or len(point) != 3:
                    raise ValueError
                if not all(type(v) in (int, float) and abs(v) <= 1e7 and math.isfinite(v) for v in point):
                    raise ValueError
                if not 0 < point[2] <= 1000:
                    raise ValueError


def write(con: sqlite3.Connection, sub, base, payload):
    key = source_key(sub)
    doc = document_key(sub, base)
    if not isinstance(payload, dict) or type(payload.get("revision")) is not int:
        raise ValueError
    if payload.get("document") != doc:
        raise Conflict("作业底稿已更换，请重新打开。")
    pages = payload.get("pages")
    validate(pages, page_count(base, doc))
    values = [(int(n), json.dumps(strokes, separators=(",", ":"))) for n, strokes in pages.items()]
    with con:
        con.execute("BEGIN IMMEDIATE")
        current = con.execute("SELECT * FROM submissions WHERE id=?", (sub["id"],)).fetchone()
        if not current or document_key(current, base) != doc:
            raise Conflict("提交已更新，请重新打开。")
        revision = con.execute(
            "SELECT COALESCE(MAX(revision),0) FROM ink_pages WHERE submission_id=? AND source_key=?",
            (sub["id"], key),
        ).fetchone()[0]
        if payload["revision"] != revision:
            raise Conflict("另一窗口已修改批注，已阻止覆盖。")
        now = datetime.now().isoformat(" ", timespec="microseconds")
        con.executemany("""
            INSERT INTO ink_pages(submission_id,source_key,page_no,revision,strokes,updated_at)
            VALUES (?,?,?,?,?,?)
            ON CONFLICT(submission_id,source_key,page_no) DO UPDATE SET
                revision=excluded.revision, strokes=excluded.strokes, updated_at=excluded.updated_at
        """, [(sub["id"], key, n, revision+1, data, now) for n, data in values])
    return revision + 1


def commands(strokes):
    # Round caps make pressure changes smooth and keep a single tap visible.
    yield "q 1 J 1 j"
    for stroke in strokes:
        yield COLORS[stroke["color"]] + " RG"
        points = stroke["points"]
        x, y, diameter = points[0]
        for nx, ny, width in points[1:] or points:
            yield (f"{(diameter+width)/2:.4f} w {x:.4f} {y:.4f} m "
                   f"{nx:.4f} {ny:.4f} l S")
            x, y, diameter = nx, ny, width
    yield "Q"


def flatten(source, destination, pages):
    """Append vector drawing commands without rasterizing or decoding page images."""
    with source.open("rb") as stream:
        writer = PdfWriter(clone_from=_reader(stream))
        for number, strokes in pages.items():
            page = writer.pages[number-1]
            contents = page.get("/Contents")
            contents = contents.get_object() if contents is not None else None
            if contents is None or isinstance(contents, NullObject):
                contents = []
            elif not isinstance(contents, ArrayObject):
                contents = [page.raw_get("/Contents")]
            # Isolate the original graphics state, including its crop and transform.
            prefix = DecodedStreamObject()
            prefix.set_data(b"q\n")
            overlay = DecodedStreamObject()
            overlay.set_data(("\nQ\n" + "\n".join(commands(strokes)) + "\n").encode("ascii"))
            page[NameObject("/Contents")] = ArrayObject([
                writer._add_object(prefix), *contents, writer._add_object(overlay.flate_encode())
            ])
        writer.write(str(destination))
