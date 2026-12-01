"""The study library: reads PowerPoints, PDFs, Word files and text files,
stores their text in a SQLite full-text index, and answers searches.

Files never move or get copied. The index only remembers where they are and
what text is on each slide or page.
"""

from __future__ import annotations

import difflib
import hashlib
import os
import subprocess
import re
import sqlite3
import threading
import time
from dataclasses import dataclass, field

import ocr

SUPPORTED = {".pptx", ".pdf", ".docx", ".txt", ".md"}
OLD_FORMATS = {".ppt": ".pptx", ".doc": ".docx"}

# Markers the search snippet puts around a matched word. The UI splits on
# them and builds <mark> elements, so file text never goes through innerHTML.
HIT_OPEN = "\u0002"
HIT_CLOSE = "\u0003"

SCHEMA = """
CREATE TABLE IF NOT EXISTS folders (
    id INTEGER PRIMARY KEY,
    path TEXT NOT NULL UNIQUE,
    name TEXT NOT NULL,
    added REAL NOT NULL
);
CREATE TABLE IF NOT EXISTS files (
    id INTEGER PRIMARY KEY,
    folder_id INTEGER NOT NULL REFERENCES folders(id) ON DELETE CASCADE,
    path TEXT NOT NULL UNIQUE,
    name TEXT NOT NULL,
    kind TEXT NOT NULL,
    mtime REAL NOT NULL,
    size INTEGER NOT NULL,
    parts INTEGER NOT NULL DEFAULT 0,
    problem TEXT,
    ocr_ready INTEGER NOT NULL DEFAULT 1
);
CREATE TABLE IF NOT EXISTS parts (
    id INTEGER PRIMARY KEY,
    file_id INTEGER NOT NULL REFERENCES files(id) ON DELETE CASCADE,
    num INTEGER NOT NULL,
    label TEXT NOT NULL,
    title TEXT NOT NULL,
    body TEXT NOT NULL,
    notes TEXT NOT NULL,
    ocr TEXT NOT NULL DEFAULT ''
);
CREATE INDEX IF NOT EXISTS parts_file ON parts(file_id);
-- Where each word read by OCR sits, as fractions of its picture.
-- pic is the picture's place on the slide, or -1 for a whole scanned page.
CREATE TABLE IF NOT EXISTS ocr_boxes (
    part_id INTEGER NOT NULL REFERENCES parts(id) ON DELETE CASCADE,
    pic INTEGER NOT NULL,
    word TEXT NOT NULL,
    x REAL NOT NULL, y REAL NOT NULL, w REAL NOT NULL, h REAL NOT NULL
);
CREATE INDEX IF NOT EXISTS ocr_boxes_part ON ocr_boxes(part_id);
CREATE VIRTUAL TABLE IF NOT EXISTS parts_fts USING fts5(
    title, body, notes, ocr,
    content='parts', content_rowid='id',
    tokenize='unicode61 remove_diacritics 2'
);
CREATE TRIGGER IF NOT EXISTS parts_ai AFTER INSERT ON parts BEGIN
    INSERT INTO parts_fts(rowid, title, body, notes, ocr)
    VALUES (new.id, new.title, new.body, new.notes, new.ocr);
END;
CREATE TRIGGER IF NOT EXISTS parts_ad AFTER DELETE ON parts BEGIN
    INSERT INTO parts_fts(parts_fts, rowid, title, body, notes, ocr)
    VALUES ('delete', old.id, old.title, old.body, old.notes, old.ocr);
    DELETE FROM ocr_boxes WHERE part_id = old.id;
END;
CREATE VIRTUAL TABLE IF NOT EXISTS vocab USING fts5vocab(parts_fts, 'row');
"""

# Bump when the index layout changes. Older libraries keep their folders and
# re-read every file on the next scan.
SCHEMA_VERSION = 4
INDEX_TABLES = ["vocab", "parts_fts", "ocr_boxes", "parts", "files"]

# A PDF page with less text than this is treated as a scan and read with OCR.
SCANNED_PAGE_CHARS = 40
# Pictures on a typed page smaller than this (in points, 72 to an inch) are
# icons or decoration and are not read.
MIN_FIGURE_PT = 72


# ---------------------------------------------------------------- extraction

@dataclass
class Part:
    num: int        # slide or page number, 1-based
    label: str      # "Slide 4", "Page 212", "Section 3"
    title: str
    body: str
    notes: str = ""
    ocr: str = ""
    # (pic, word, x, y, w, h) for each word OCR found
    boxes: list = field(default_factory=list)


def subdir_of(path: str, root: str) -> list[str]:
    """The folders between an added folder and a file, like ["Business Law", "Chapter 3"]."""
    if not os.path.isdir(root):
        return []  # added as a single file
    rel = os.path.relpath(os.path.dirname(path), root)
    return [] if rel in (".", "") or rel.startswith("..") else rel.split(os.sep)


def _clean(text: str) -> str:
    # PDFium marks a word split by a line-end hyphen with U+FFFE ("com￾puter");
    # joining the halves lets a search for "computer" find it. Soft hyphens too.
    text = re.sub("[￾\xad][ \t\r\n]*", "", text)
    text = text.replace("\r", "\n").replace("\x0b", "\n")
    # Other control characters come from PDFs with odd font encodings. They
    # show as boxes, split words, and \x02/\x03 would clash with snippet markers.
    text = re.sub("[\x00-\x08\x0c\x0e-\x1f\x7f￿]", " ", text)
    text = re.sub(r"[ \t ]+", " ", text)
    text = re.sub(r"\n\s*\n+", "\n", text)
    return text.strip()


def _shape_text(shape) -> list[str]:
    out: list[str] = []
    if shape.shape_type == 6 and hasattr(shape, "shapes"):  # group
        for s in shape.shapes:
            out.extend(_shape_text(s))
        return out
    if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
        for p in shape.text_frame.paragraphs:
            t = "".join(r.text for r in p.runs).strip()
            if t:
                out.append(t)
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            cells = [c.text.strip() for c in row.cells if c.text.strip()]
            if cells:
                out.append(" | ".join(cells))
    return out


def _pictures(shapes) -> list[bytes]:
    """Every picture on a slide, in a fixed order (groups included).
    The preview walks the slide the same way, so indexes line up."""
    out = []
    for shape in shapes:
        try:
            if shape.shape_type == 6 and hasattr(shape, "shapes"):  # group
                out.extend(_pictures(shape.shapes))
                continue
            image = getattr(shape, "image", None)  # pictures and picture placeholders
            if image is not None:
                out.append(image.blob)
        except Exception:
            continue
    return out


def slide_pictures(path: str, slide_num: int) -> list[bytes]:
    from pptx import Presentation

    prs = Presentation(path)
    return _pictures(prs.slides[slide_num - 1].shapes)


def read_pptx(path: str, report=None) -> list[Part]:
    from pptx import Presentation

    prs = Presentation(path)
    parts = []
    total = len(prs.slides)
    for i, slide in enumerate(prs.slides, start=1):
        title = ""
        try:
            if slide.shapes.title is not None:
                title = slide.shapes.title.text.strip()
        except Exception:
            pass
        lines = []
        for shape in slide.shapes:
            try:
                lines.extend(_shape_text(shape))
            except Exception:
                continue
        if title and lines and lines[0] == title:
            lines = lines[1:]
        notes = ""
        try:
            if slide.has_notes_slide:
                notes = slide.notes_slide.notes_text_frame.text
        except Exception:
            pass
        texts, boxes = [], []
        pics = _pictures(slide.shapes)
        if pics and ocr.available():
            if report:
                report(f"slide {i} of {total}")
            seen = set()
            for n, blob in enumerate(pics):
                if blob in seen:
                    continue  # the same logo on every slide only needs one read
                seen.add(blob)
                r = ocr.read_image_bytes(blob)
                if r.text:
                    texts.append(r.text)
                    boxes.extend((n, *b) for b in r.boxes)
        parts.append(Part(i, f"Slide {i}", _clean(title), _clean("\n".join(lines)), _clean(notes),
                          _clean("\n".join(texts)), boxes))
    return parts


def _pdf_figures(page, index: int, total: int, report=None) -> tuple[str, list]:
    """OCR the figures on a page that already has typed text, such as a
    labeled diagram in a textbook. Each figure's area is rendered from the
    page (so masks and rotation come out right) and read on its own; word
    boxes are stored as fractions of the whole page."""
    import pypdfium2.raw as pdfium_c

    W, H = page.get_size()
    texts, boxes, seen = [], [], set()
    try:
        objs = list(page.get_objects(filter=(pdfium_c.FPDF_PAGEOBJ_IMAGE,), max_depth=2))
    except Exception:
        return "", []
    for obj in objs:
        try:
            l, b, r, t = obj.get_bounds()
        except Exception:
            continue
        l, b, r, t = max(l, 0), max(b, 0), min(r, W), min(t, H)
        fw, fh = r - l, t - b
        if fw < MIN_FIGURE_PT or fh < MIN_FIGURE_PT:
            continue  # icons, bullets, rules
        if fw * fh > 0.85 * W * H:
            continue  # a scan that already has a text layer
        key = (round(l), round(b), round(r), round(t))
        if key in seen:
            continue
        seen.add(key)
        if report:
            report(f"figures on page {index + 1} of {total}")
        scale = min(4.0, 1600 / max(fw, fh))
        try:
            img = page.render(scale=scale, crop=(l, b, W - r, H - t)).to_pil()
        except Exception:
            continue
        res = ocr.read_image(img)
        if not res.text:
            continue
        texts.append(res.text)
        for word, x, y, w, h in res.boxes:
            boxes.append((-1, word, (l + x * fw) / W, (H - t + y * fh) / H, w * fw / W, h * fh / H))
    return _clean("\n".join(texts)), boxes


def read_pdf(path: str, report=None) -> list[Part]:
    import pypdfium2 as pdfium

    pdf = pdfium.PdfDocument(path)
    parts = []
    total = len(pdf)
    try:
        for i in range(total):
            page = pdf[i]
            scanned, boxes = "", []
            try:
                tp = page.get_textpage()
                text = _clean(tp.get_text_range())
                tp.close()
                if len(text) < SCANNED_PAGE_CHARS and ocr.available():
                    if report:
                        report(f"scanned page {i + 1} of {total}")
                    w, h = page.get_size()
                    img = page.render(scale=min(3.0, 2400 / max(w, h, 1))).to_pil()
                    r = ocr.read_image(img)
                    scanned = _clean(r.text)
                    boxes = [(-1, *b) for b in r.boxes]
                elif ocr.available():
                    scanned, boxes = _pdf_figures(page, i, total, report)
            finally:
                page.close()
            shown = text or scanned
            first = shown.split("\n", 1)[0][:120] if shown else ""
            parts.append(Part(i + 1, f"Page {i + 1}", first, text, "", scanned, boxes))
    finally:
        pdf.close()
    return parts


def _picture_ids(element) -> list[str]:
    """Relationship IDs of pictures inside a paragraph: modern pictures
    (a:blip) and pictures from old Word versions (VML imagedata)."""
    ids = list(element.xpath(".//a:blip/@r:embed"))
    ids += element.xpath('.//*[local-name()="imagedata"]/@*[local-name()="id"]')
    return [str(i) for i in ids]


def _docx_paragraphs(d):
    """Body paragraphs, then table cell paragraphs: the order read_docx uses."""
    yield from d.paragraphs
    for table in d.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs


def docx_pictures(path: str) -> list[bytes]:
    """Every picture in a Word file, in reading order, each listed once.
    read_docx numbers pictures the same way, so indexes line up."""
    import docx

    d = docx.Document(path)
    order, blobs = [], []
    for p in _docx_paragraphs(d):
        for rid in _picture_ids(p._p):
            if rid in order:
                continue
            order.append(rid)
            try:
                blobs.append(d.part.related_parts[rid].blob)
            except (KeyError, AttributeError):
                blobs.append(b"")  # a linked picture that isn't inside the file
    return blobs


def read_docx(path: str, report=None) -> list[Part]:
    import docx

    d = docx.Document(path)
    parts: list[Part] = []
    title, buf, words = "", [], 0
    pic_text, pic_boxes = [], []
    pic_order: list[str] = []
    use_ocr = ocr.available()

    def flush():
        nonlocal title, buf, words, pic_text, pic_boxes
        if buf or title or pic_text:
            n = len(parts) + 1
            parts.append(Part(n, f"Section {n}", _clean(title), _clean("\n".join(buf)), "",
                              _clean("\n".join(pic_text)), pic_boxes))
        title, buf, words, pic_text, pic_boxes = "", [], 0, [], []

    def read_pictures(p):
        for rid in _picture_ids(p._p):
            if rid in pic_order:
                continue
            pic_order.append(rid)
            if not use_ocr:
                continue
            n = len(pic_order) - 1
            try:
                blob = d.part.related_parts[rid].blob
            except (KeyError, AttributeError):
                continue
            if report:
                report(f"picture {n + 1}")
            r = ocr.read_image_bytes(blob)
            if r.text:
                pic_text.append(r.text)
                pic_boxes.extend((n, *b) for b in r.boxes)

    for p in d.paragraphs:
        read_pictures(p)
        t = p.text.strip()
        if not t:
            continue
        style = (p.style.name or "").lower() if p.style is not None else ""
        if style.startswith("heading") or style == "title":
            flush()
            title = t
            continue
        buf.append(t)
        words += len(t.split())
        if words > 350:
            keep = title
            flush()
            title = keep
    for table in d.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    read_pictures(p)
            cells = [c.text.strip() for c in row.cells if c.text.strip()]
            if cells:
                buf.append(" | ".join(cells))
    flush()
    return parts


def read_text(path: str, report=None) -> list[Part]:
    with open(path, "r", encoding="utf-8", errors="replace") as f:
        text = f.read()
    parts, chunk, words = [], [], 0
    for line in text.splitlines():
        chunk.append(line)
        words += len(line.split())
        if words > 350:
            n = len(parts) + 1
            parts.append(Part(n, f"Section {n}", "", _clean("\n".join(chunk))))
            chunk, words = [], 0
    if chunk:
        n = len(parts) + 1
        parts.append(Part(n, f"Section {n}", "", _clean("\n".join(chunk))))
    return parts


READERS = {".pptx": read_pptx, ".pdf": read_pdf, ".docx": read_docx, ".txt": read_text, ".md": read_text}
KIND = {".pptx": "slides", ".pdf": "pdf", ".docx": "word", ".txt": "text", ".md": "text",
        ".ppt": "slides", ".doc": "word"}

# Old .ppt and .doc files are binary formats no Python library reads well.
# When PowerPoint or Word is installed, they save a modern copy into the
# app's cache (opened read-only; the original is never touched).
_CONVERT = {
    ".ppt": ("$a=New-Object -ComObject PowerPoint.Application;"
             "$p=$a.Presentations.Open($env:SF_IN,-1,0,0);$p.SaveAs($env:SF_OUT,24);$p.Close();"
             "if($a.Presentations.Count -eq 0){$a.Quit()}"),
    ".doc": ("$a=New-Object -ComObject Word.Application;$a.Visible=$false;$a.DisplayAlerts=0;"
             "$d=$a.Documents.Open($env:SF_IN,$false,$true);$d.SaveAs2($env:SF_OUT,16);$d.Close(0);"
             "if($a.Documents.Count -eq 0){$a.Quit()}"),
}


def convert_old(path: str, ext: str, cache_dir: str, mtime: float) -> str | None:
    os.makedirs(cache_dir, exist_ok=True)
    key = hashlib.sha1(f"{path}|{mtime}".encode("utf-8", "replace")).hexdigest()
    out = os.path.join(cache_dir, key + OLD_FORMATS[ext])
    if os.path.isfile(out):
        return out
    env = dict(os.environ, SF_IN=path, SF_OUT=out)
    try:
        subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command",
                        "$ErrorActionPreference='Stop';" + _CONVERT[ext]],
                       env=env, capture_output=True, timeout=120, creationflags=0x08000000)
    except (OSError, subprocess.TimeoutExpired):
        return None
    return out if os.path.isfile(out) else None


# ---------------------------------------------------------------- the library

class Library:
    def __init__(self, db_path: str):
        self.db_path = db_path
        self.cache_dir = os.path.join(os.path.dirname(db_path), "converted")
        self._local = threading.local()
        self._write_lock = threading.Lock()
        self.progress = {"running": False, "done": 0, "total": 0, "current": "", "skipped": []}
        c = self._db()
        version = c.execute("PRAGMA user_version").fetchone()[0]
        has_index = c.execute("SELECT 1 FROM sqlite_master WHERE name = 'parts'").fetchone()
        if has_index and version < SCHEMA_VERSION:
            with c:
                for t in INDEX_TABLES:
                    c.execute(f"DROP TABLE IF EXISTS {t}")
        with c:
            c.executescript(SCHEMA)
            c.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")

    def _db(self) -> sqlite3.Connection:
        c = getattr(self._local, "conn", None)
        if c is None:
            c = sqlite3.connect(self.db_path, timeout=30)
            c.row_factory = sqlite3.Row
            c.execute("PRAGMA journal_mode=WAL")
            c.execute("PRAGMA foreign_keys=ON")
            self._local.conn = c
        return c

    # ---- folders

    def folders(self) -> list[dict]:
        rows = self._db().execute(
            """SELECT f.id, f.path, f.name,
                      COUNT(x.id) AS files,
                      COALESCE(SUM(x.parts), 0) AS parts,
                      SUM(CASE WHEN x.problem IS NOT NULL THEN 1 ELSE 0 END) AS problems
               FROM folders f LEFT JOIN files x ON x.folder_id = f.id
               GROUP BY f.id ORDER BY f.name COLLATE NOCASE"""
        ).fetchall()
        out = []
        for r in rows:
            d = dict(r)
            d["missing"] = not os.path.isdir(r["path"]) and not os.path.isfile(r["path"])
            out.append(d)
        return out

    def add_folder(self, path: str) -> dict:
        path = os.path.normpath(os.path.abspath(path))
        if not (os.path.isdir(path) or (os.path.isfile(path) and os.path.splitext(path)[1].lower() in SUPPORTED | set(OLD_FORMATS))):
            return {"ok": False, "message": "That isn't a folder or a file Study Buddy can read."}
        c = self._db()
        if c.execute("SELECT 1 FROM folders WHERE path = ?", (path,)).fetchone():
            return {"ok": True, "message": "Already in your library."}
        # A folder inside one that's already added is covered by its parent.
        for r in c.execute("SELECT path FROM folders").fetchall():
            parent = r["path"]
            if os.path.isdir(parent) and (path + os.sep).lower().startswith(parent.rstrip(os.sep).lower() + os.sep):
                return {"ok": True, "message": f"Already included in “{os.path.basename(parent)}”."}
        name = os.path.splitext(os.path.basename(path))[0] if os.path.isfile(path) else os.path.basename(path) or path
        with self._write_lock, c:
            c.execute("INSERT INTO folders(path, name, added) VALUES (?, ?, ?)", (path, name, time.time()))
        return {"ok": True, "message": ""}

    def remove_folder(self, folder_id: int) -> None:
        c = self._db()
        with self._write_lock, c:
            ids = [r[0] for r in c.execute("SELECT id FROM files WHERE folder_id = ?", (folder_id,))]
            for fid in ids:
                c.execute("DELETE FROM parts WHERE file_id = ?", (fid,))
            c.execute("DELETE FROM files WHERE folder_id = ?", (folder_id,))
            c.execute("DELETE FROM folders WHERE id = ?", (folder_id,))

    def rename_folder(self, folder_id: int, name: str) -> None:
        name = name.strip()[:80]
        if name:
            with self._write_lock, self._db() as c:
                c.execute("UPDATE folders SET name = ? WHERE id = ?", (name, folder_id))

    # ---- scanning

    def _walk(self, root: str):
        if os.path.isfile(root):
            yield root
            return
        for dirpath, dirnames, filenames in os.walk(root):
            dirnames[:] = [d for d in dirnames if not d.startswith((".", "$", "~"))]
            for fn in filenames:
                if fn.startswith(("~$", ".")):
                    continue  # Office lock files and hidden files
                full = os.path.join(dirpath, fn)
                if os.path.islink(full):
                    continue
                yield full

    def scan(self) -> None:
        """Bring the index up to date with every folder. Runs in a thread."""
        if self.progress["running"]:
            return
        self.progress = {"running": True, "done": 0, "total": 0, "current": "Looking for files…", "skipped": []}
        try:
            c = self._db()
            todo = []  # (folder_id, path, ext, mtime, size, existing_file_id)
            ocr.reset()  # text recognition may have been installed since last time
            ocr_now = ocr.available()
            seen = set()
            for folder in c.execute("SELECT id, path FROM folders").fetchall():
                if not os.path.exists(folder["path"]):
                    continue  # drive unplugged: keep what we have
                known = {r["path"]: r for r in c.execute(
                    "SELECT id, path, mtime, size, ocr_ready FROM files WHERE folder_id = ?", (folder["id"],))}
                for path in self._walk(folder["path"]):
                    ext = os.path.splitext(path)[1].lower()
                    if ext not in SUPPORTED and ext not in OLD_FORMATS:
                        continue
                    try:
                        st = os.stat(path)
                    except OSError:
                        continue
                    seen.add(path)
                    old = known.get(path)
                    if (old and abs(old["mtime"] - st.st_mtime) < 1 and old["size"] == st.st_size
                            and (old["ocr_ready"] or not ocr_now)):
                        continue  # unchanged, and no newly installed OCR to add
                    todo.append((folder["id"], path, ext, st.st_mtime, st.st_size, old["id"] if old else None))
                # Files that were deleted or moved out of the folder
                gone = [r["id"] for p, r in known.items() if p not in seen]
                if gone:
                    with self._write_lock, c:
                        for fid in gone:
                            c.execute("DELETE FROM parts WHERE file_id = ?", (fid,))
                            c.execute("DELETE FROM files WHERE id = ?", (fid,))

            self.progress["total"] = len(todo)
            for folder_id, path, ext, mtime, size, old_id in todo:
                name = os.path.basename(path)
                self.progress["current"] = name

                def report(detail, name=name):
                    self.progress["current"] = f"{name}, reading text in pictures ({detail})"
                problem = None
                try:
                    if ext in OLD_FORMATS:
                        new = convert_old(path, ext, self.cache_dir, mtime)
                        if new:
                            parts = READERS[OLD_FORMATS[ext]](new, report)
                        else:
                            parts = []
                            problem = (f"Old {ext} format, and {'PowerPoint' if ext == '.ppt' else 'Word'} isn't "
                                       f"installed to convert it. Open it and save as {OLD_FORMATS[ext]} to include it.")
                    else:
                        parts = READERS[ext](path, report)
                except Exception as e:  # damaged, password-protected, etc.
                    parts = []
                    problem = _friendly_error(e)
                if not problem and parts and not any(p.body or p.title or p.notes or p.ocr for p in parts):
                    if ocr.available():
                        problem = "No text found, even in its pictures."
                    else:
                        problem = ("No text found. It may be scanned pages. Click \u201cTurn on text reading\u201d "
                                   "above to let Study Buddy read them.")
                with self._write_lock, c:
                    if old_id:
                        c.execute("DELETE FROM parts WHERE file_id = ?", (old_id,))
                        c.execute("DELETE FROM files WHERE id = ?", (old_id,))
                    cur = c.execute(
                        "INSERT INTO files(folder_id, path, name, kind, mtime, size, parts, problem, ocr_ready) "
                        "VALUES (?,?,?,?,?,?,?,?,?)",
                        (folder_id, path, os.path.basename(path), KIND[ext], mtime, size, len(parts), problem,
                         int(ocr_now)))
                    fid = cur.lastrowid
                    for p in parts:
                        pid = c.execute(
                            "INSERT INTO parts(file_id, num, label, title, body, notes, ocr) VALUES (?,?,?,?,?,?,?)",
                            (fid, p.num, p.label, p.title, p.body, p.notes, p.ocr)).lastrowid
                        if p.boxes:
                            c.executemany(
                                "INSERT INTO ocr_boxes(part_id, pic, word, x, y, w, h) VALUES (?,?,?,?,?,?,?)",
                                [(pid, *b) for b in p.boxes])
                if problem:
                    self.progress["skipped"].append({"name": os.path.basename(path), "why": problem})
                self.progress["done"] += 1
            with self._write_lock, c:
                c.execute("INSERT INTO parts_fts(parts_fts) VALUES ('optimize')")
        finally:
            self.progress["running"] = False
            self.progress["current"] = ""

    def stats(self) -> dict:
        r = self._db().execute(
            "SELECT COUNT(*) AS files, COALESCE(SUM(parts), 0) AS parts FROM files").fetchone()
        return {"files": r["files"], "parts": r["parts"],
                "folders": self._db().execute("SELECT COUNT(*) FROM folders").fetchone()[0]}

    # ---- searching

    @staticmethod
    def build_query(text: str) -> tuple[str, list[str]]:
        """Turn what a person typed into a safe FTS5 query.

        Words match as prefixes, so "tibia" also finds "tibial" and "tibiae".
        Text in quotes must appear as that exact phrase.
        """
        clauses, words = [], []
        for phrase, word in re.findall(r'"([^"]+)"|(\S+)', text):
            if phrase:
                toks = re.findall(r"\w+", phrase.lower())
                if toks:
                    clauses.append('"' + " ".join(toks) + '"')
                    words.append(" ".join(toks))
            else:
                for t in re.findall(r"\w+", word.lower()):
                    clauses.append(f'"{t}"*')
                    words.append(t)
        return " AND ".join(clauses), words

    def folder_tree(self) -> list[dict]:
        """Each added folder with the subfolders that hold readable files, and
        how many files sit in each subfolder, counting the ones below it."""
        c = self._db()
        out = []
        for d in c.execute("SELECT id, name, path FROM folders ORDER BY name COLLATE NOCASE").fetchall():
            counts: dict[tuple, int] = {}
            for (path,) in c.execute("SELECT path FROM files WHERE folder_id = ? AND parts > 0", (d["id"],)):
                sub = subdir_of(path, d["path"])
                for i in range(1, len(sub) + 1):
                    counts[tuple(sub[:i])] = counts.get(tuple(sub[:i]), 0) + 1
            dirs = [{"path": list(k), "files": n}
                    for k, n in sorted(counts.items(), key=lambda kv: [p.lower() for p in kv[0]])]
            out.append({"id": d["id"], "name": d["name"], "dirs": dirs})
        return out

    def search(self, text: str, folder_id: int | None = None, kind: str | None = None, limit: int = 300,
               subdir: list[str] | None = None) -> dict:
        query, words = self.build_query(text)
        if not query:
            return {"results": [], "words": [], "suggestion": None, "total": 0, "files": 0}
        # A subfolder narrows the search to files under that folder's path.
        prefix = None
        if folder_id and subdir:
            row = self._db().execute("SELECT path FROM folders WHERE id = ?", (folder_id,)).fetchone()
            if row and os.path.isdir(row["path"]):
                prefix = os.path.join(row["path"], *subdir) + os.sep
        sql = f"""
            SELECT p.id, p.num, p.label, p.title, length(p.body) AS blen, f.id AS file_id, f.name AS file, f.kind, f.path,
                   d.name AS folder, d.id AS folder_id, d.path AS root,
                   snippet(parts_fts, 1, '{HIT_OPEN}', '{HIT_CLOSE}', '…', 28) AS snip_body,
                   snippet(parts_fts, 2, '{HIT_OPEN}', '{HIT_CLOSE}', '…', 20) AS snip_notes,
                   snippet(parts_fts, 0, '{HIT_OPEN}', '{HIT_CLOSE}', '…', 20) AS snip_title,
                   snippet(parts_fts, 3, '{HIT_OPEN}', '{HIT_CLOSE}', '…', 24) AS snip_ocr,
                   bm25(parts_fts, 4.0, 1.0, 0.6, 0.9) AS score
            FROM parts_fts
            JOIN parts p ON p.id = parts_fts.rowid
            JOIN files f ON f.id = p.file_id
            JOIN folders d ON d.id = f.folder_id
            WHERE parts_fts MATCH ?
              {"AND d.id = ?" if folder_id else ""}
              {"AND f.kind = ?" if kind else ""}
              {"AND substr(f.path, 1, ?) = ?" if prefix else ""}
            ORDER BY score
            LIMIT ?"""
        args: list = [query]
        if folder_id:
            args.append(folder_id)
        if kind:
            args.append(kind)
        if prefix:
            args += [len(prefix), prefix]
        args.append(limit)
        try:
            rows = self._db().execute(sql, args).fetchall()
        except sqlite3.OperationalError:
            rows = []
        results = []
        for r in rows:
            snip = r["snip_body"] if HIT_OPEN in (r["snip_body"] or "") else None
            where = "body"
            if not snip and HIT_OPEN in (r["snip_notes"] or ""):
                snip, where = r["snip_notes"], "notes"
            if not snip and HIT_OPEN in (r["snip_ocr"] or ""):
                snip, where = r["snip_ocr"], "ocr"
            if not snip:
                snip, where = r["snip_title"], "title"
            results.append({
                "id": r["id"], "num": r["num"], "label": r["label"], "title": r["title"],
                "file_id": r["file_id"], "file": r["file"], "kind": r["kind"],
                "folder": r["folder"], "folder_id": r["folder_id"], "subdir": subdir_of(r["path"], r["root"]),
                "snippet": snip or "", "where": where, "scanned": (r["blen"] or 0) < SCANNED_PAGE_CHARS,
            })
        # Prefix matching finds "tibial" for "tibia". Put places that use the
        # exact word first, keeping the index's order within each group.
        exact = {w for w in words}
        def has_exact(r):
            hits = re.findall(HIT_OPEN + "(.*?)" + HIT_CLOSE, r["snippet"], flags=re.S)
            return any(h.lower() in exact for h in hits)
        results.sort(key=lambda r: 0 if has_exact(r) else 1)
        # Keep each file's results together, in page or slide order. Files come
        # in the order of their best match, so the most relevant file is first.
        first = {}
        for i, r in enumerate(results):
            first.setdefault(r["file_id"], i)
        results.sort(key=lambda r: (first[r["file_id"]], r["num"]))
        count_sql = """SELECT COUNT(*), COUNT(DISTINCT p.file_id) FROM parts_fts
                       JOIN parts p ON p.id = parts_fts.rowid WHERE parts_fts MATCH ?"""
        try:
            total, nfiles = self._db().execute(count_sql, (query,)).fetchone()
        except sqlite3.OperationalError:
            total, nfiles = 0, 0
        suggestion = None
        if not results:
            suggestion = self.suggest(words)
        return {"results": results, "words": words, "suggestion": suggestion,
                "total": total if not (folder_id or kind or prefix) else len(results), "files": nfiles}

    def suggest(self, words: list[str]) -> str | None:
        """Closest spelling that is actually in the library, for typos."""
        fixed, changed = [], False
        c = self._db()
        for w in words:
            if " " in w or len(w) < 3:
                fixed.append(w)
                continue
            if c.execute("SELECT 1 FROM vocab WHERE term >= ? AND term < ? LIMIT 1", (w, w + "￿")).fetchone():
                fixed.append(w)
                continue
            cands = [r[0] for r in c.execute(
                "SELECT term FROM vocab WHERE length(term) BETWEEN ? AND ? AND substr(term,1,1) IN (?, ?)",
                (len(w) - 2, len(w) + 2, w[0], w[1] if len(w) > 1 else w[0]))]
            best = difflib.get_close_matches(w, cands, n=1, cutoff=0.72)
            if best:
                fixed.append(best[0])
                changed = True
            else:
                fixed.append(w)
        return " ".join(fixed) if changed else None

    def part(self, part_id: int) -> dict | None:
        r = self._db().execute(
            """SELECT p.*, f.path, f.mtime, f.name AS file, f.kind, d.name AS folder, d.path AS root
               FROM parts p JOIN files f ON f.id = p.file_id JOIN folders d ON d.id = f.folder_id
               WHERE p.id = ?""", (part_id,)).fetchone()
        if not r:
            return None
        return dict(r, subdir=subdir_of(r["path"], r["root"]))

    def file_path(self, file_id: int) -> str | None:
        r = self._db().execute("SELECT path FROM files WHERE id = ?", (file_id,)).fetchone()
        return r["path"] if r else None

    def problems(self) -> list[dict]:
        return [dict(r) for r in self._db().execute(
            "SELECT name, problem AS why FROM files WHERE problem IS NOT NULL ORDER BY name")]


def _friendly_error(e: Exception) -> str:
    msg = str(e).lower()
    if "password" in msg or "encrypt" in msg:
        return "It's password-protected."
    if "permission" in msg or isinstance(e, PermissionError):
        return "Windows wouldn't let Study Buddy open it. Close it in other programs and try again."
    if "zip" in msg or "package" in msg or "data format" in msg:
        return "The file looks damaged or isn't really that type of file."
    return "Couldn't read it."


def _norm(word: str) -> str:
    return re.sub(r"[^\w]", "", word.lower())


def matching_boxes(lib: "Library", part_id: int, words: list[str]) -> dict[int, list[list[float]]]:
    """OCR word boxes on this slide or page that match the search, by picture."""
    tokens = [_norm(t) for w in words for t in w.split()]
    tokens = [t for t in tokens if t]
    out: dict[int, list[list[float]]] = {}
    if not tokens:
        return out
    for r in lib._db().execute("SELECT pic, word, x, y, w, h FROM ocr_boxes WHERE part_id = ?", (part_id,)):
        word = _norm(r["word"])
        if any(word.startswith(t) for t in tokens):
            out.setdefault(r["pic"], []).append([r["x"], r["y"], r["w"], r["h"]])
    return out
