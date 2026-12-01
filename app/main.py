"""Study Buddy: search every slide, page and note you've collected.

Run from source:  python app/main.py
Built app:        Study Buddy.exe  (see build.ps1)
"""

from __future__ import annotations

import base64
import io
import json
import os
import subprocess
import sys
import threading

import webview
from webview.dom import DOMEventHandler

import installer
import ocr
from library import OLD_FORMATS, Library, convert_old, docx_pictures, matching_boxes, slide_pictures

APP_NAME = "Study Buddy"
# STUDY_BUDDY_DATA lets tests use a throwaway library instead of the real one.
DATA_DIR = os.environ.get("STUDY_BUDDY_DATA") or os.path.join(
    os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), APP_NAME)
SETTINGS = os.path.join(DATA_DIR, "settings.json")


def resource(*parts: str) -> str:
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, *parts)


def load_settings() -> dict:
    try:
        with open(SETTINGS, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_settings(s: dict) -> None:
    os.makedirs(DATA_DIR, exist_ok=True)
    tmp = SETTINGS + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(s, f, indent=2)
    os.replace(tmp, SETTINGS)


NO_WINDOW = 0x08000000  # CREATE_NO_WINDOW


class Api:
    """Every function the window's JavaScript can call. Nothing else is exposed."""

    def __init__(self, lib: Library):
        self._lib = lib
        self._window: webview.Window | None = None
        self.relaunch = False

    # ---- library

    def overview(self):
        return {"stats": self._lib.stats(), "folders": self._lib.folders(), "ocr": ocr.available(),
                "progress": self._lib.progress, "install": installer.state(load_settings()),
                "version": installer.VERSION}

    # ---- help

    def guide(self):
        """The guide is one HTML file shared with the download website."""
        with open(resource("ui", "guide.html"), encoding="utf-8") as f:
            return f.read()

    def open_link(self, key):
        """Open one of Study Buddy's own web pages in the browser. The page
        sends a name, never an address, so it can only open these."""
        url = LINKS.get(key)
        if not url:
            return False
        os.startfile(url)
        return True

    def progress(self):
        return self._lib.progress

    def pick_folder(self):
        paths = self._window.create_file_dialog(webview.FileDialog.FOLDER)
        return self._add(paths or [])

    def pick_files(self):
        types = ("Study files (*.pptx;*.ppt;*.pdf;*.docx;*.doc;*.txt;*.md)",)
        paths = self._window.create_file_dialog(webview.FileDialog.OPEN, allow_multiple=True, file_types=types)
        return self._add(paths or [])

    def _add(self, paths):
        messages = []
        added = False
        for p in paths:
            r = self._lib.add_folder(p)
            if r["message"]:
                messages.append(r["message"])
            added = added or (r["ok"] and not r["message"])
        if added:
            self.rescan()
        return {"added": added, "messages": messages}

    def remove_folder(self, folder_id):
        self._lib.remove_folder(int(folder_id))
        return self.overview()

    def rename_folder(self, folder_id, name):
        self._lib.rename_folder(int(folder_id), str(name))
        return self.overview()

    def rescan(self):
        threading.Thread(target=self._lib.scan, daemon=True).start()
        return True

    def install_ocr(self):
        r = ocr.install_language()
        if r["ok"] and not r.get("restart"):
            self.rescan()  # read the pictures that were skipped before
        return r

    def problems(self):
        return self._lib.problems()

    # ---- searching

    def search(self, text, folder_id=None, kind=None, subdir=None):
        # Subfolder names only: no separators, no "." or "..", so it can't point outside the folder.
        parts = [str(p) for p in (subdir or [])][:40] if isinstance(subdir, list) else []
        if any(p in ("", ".", "..") or "/" in p or "\\" in p for p in parts):
            parts = []
        return self._lib.search(str(text)[:300], int(folder_id) if folder_id else None, kind or None,
                                subdir=parts or None)

    def folder_tree(self):
        return self._lib.folder_tree()

    def preview(self, part_id, words):
        p = self._lib.part(int(part_id))
        if not p:
            return None
        out = {"id": p["id"], "label": p["label"], "title": p["title"], "body": p["body"],
               "notes": p["notes"], "file": p["file"], "kind": p["kind"], "folder": p["folder"], "subdir": p["subdir"],
               "slide_jump": p["kind"] == "slides" and powerpoint_installed(),
               "file_id": p["file_id"], "num": p["num"], "image": None, "boxes": [],
               "ocr": p["ocr"], "pictures": []}
        words = [str(w) for w in words][:10]
        hits = matching_boxes(self._lib, p["id"], words)
        if p["kind"] == "pdf" and os.path.isfile(p["path"]):
            try:
                out.update(render_pdf_page(p["path"], p["num"] - 1, words))
                # Add OCR boxes (scanned pages, figures) where the text layer has none.
                out["boxes"] += [b for b in hits.get(-1, []) if not any(_overlap(b, t) for t in out["boxes"])]
            except Exception:
                pass  # fall back to the text view
        elif p["kind"] in ("slides", "word") and hits:
            out["pictures"] = picture_previews(self._lib, p, hits)
        return out

    # ---- opening files (only files that are in the library)

    def open_file(self, file_id, num=None):
        path = self._lib.file_path(int(file_id))
        if not path or not os.path.isfile(path):
            return {"ok": False, "message": "That file isn't where it used to be. It may have been moved or deleted."}
        ext = os.path.splitext(path)[1].lower()
        num = int(num) if num else None
        try:
            if ext in (".pptx", ".ppt") and num and open_powerpoint_at(path, num):
                return {"ok": True}
            if ext == ".pdf" and num and open_pdf_at(path, num):
                return {"ok": True}
            os.startfile(path)
            if ext in (".pptx", ".ppt") and num:
                # Only PowerPoint can be sent to a slide, so say where to go.
                return {"ok": True, "note": f"Opened at the start. Go to slide {num}."
                        + ("" if powerpoint_installed() else
                           " Study Buddy can jump straight to the slide when PowerPoint is installed.")}
            return {"ok": True}
        except OSError:
            return {"ok": False, "message": "Windows has no program set up to open this kind of file."}

    def show_in_folder(self, file_id):
        path = self._lib.file_path(int(file_id))
        if path and os.path.exists(path):
            subprocess.Popen(["explorer", "/select,", path])
            return True
        return False

    # ---- installing

    def install(self, desktop_shortcut=True):
        s = load_settings()
        r = installer.install(bool(desktop_shortcut))
        if r["ok"]:
            s["install_choice"] = "installed"
            save_settings(s)
            # The installed copy starts once this window has closed, so the
            # two never share the window's browser data.
            self.relaunch = True
            threading.Timer(0.4, self._window.destroy).start()
        return r

    def skip_install(self):
        s = load_settings()
        s["install_choice"] = "portable"
        save_settings(s)
        return True


# ---------------------------------------------------------------- previews

def render_pdf_page(path: str, index: int, words: list[str]) -> dict:
    import pypdfium2 as pdfium

    pdf = pdfium.PdfDocument(path)
    try:
        page = pdf[index]
        w, h = page.get_size()
        scale = min(2.0, 1400 / max(w, 1))
        img = page.render(scale=scale).to_pil().convert("RGB")
        buf = io.BytesIO()
        img.save(buf, "JPEG", quality=82)
        boxes = []
        tp = page.get_textpage()
        for word in words:
            if not word:
                continue
            s = tp.search(word, match_case=False)
            for _ in range(200):
                hit = s.get_next()
                if not hit:
                    break
                idx, count = hit
                for i in range(tp.count_rects(idx, count)):
                    l, b, r, t = tp.get_rect(i)
                    boxes.append([l / w, 1 - t / h, (r - l) / w, (t - b) / h])
            s.close()
        tp.close()
        page.close()
        return {"image": "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode(),
                "aspect": h / w, "boxes": boxes}
    finally:
        pdf.close()


def _overlap(a, b) -> bool:
    """True when two [x, y, w, h] boxes cover mostly the same spot."""
    ix = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    iy = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return ix > 0 and iy > 0 and ix * iy > 0.4 * min(a[2] * a[3], b[2] * b[3])


def picture_previews(lib: Library, p: dict, hits: dict) -> list[dict]:
    """The pictures on a slide or in a Word section whose text matched,
    with the matches boxed."""
    from PIL import Image

    path = p["path"]
    ext = os.path.splitext(path)[1].lower()
    if ext in OLD_FORMATS:
        path = convert_old(path, ext, lib.cache_dir, p["mtime"])  # already cached by the scan
    if not path or not os.path.isfile(path):
        return []
    try:
        pics = slide_pictures(path, p["num"]) if p["kind"] == "slides" else docx_pictures(path)
    except Exception:
        return []
    out = []
    for n in sorted(hits)[:4]:
        if n < 0 or n >= len(pics):
            continue
        try:
            img = Image.open(io.BytesIO(pics[n]))
            img.load()
            if img.mode in ("RGBA", "LA", "P"):
                img = img.convert("RGBA")
                bg = Image.new("RGBA", img.size, "white")
                bg.alpha_composite(img)
                img = bg
            img = img.convert("RGB")
            img.thumbnail((1400, 1400))
            buf = io.BytesIO()
            img.save(buf, "JPEG", quality=85)
        except Exception:
            continue
        out.append({"image": "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode(),
                    "boxes": hits[n]})
    return out


# Study Buddy's web pages. Nothing else can be opened from the app.
SITE = "https://goodtimespm.github.io/study-buddy/"
LINKS = {
    "download": SITE,
    "guide": SITE + "#start",
}


def powerpoint_installed() -> bool:
    """Desktop PowerPoint (including Microsoft 365) registers this COM class.
    Other slide programs can't be told which slide to show."""
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CLSID"))
        return True
    except OSError:
        return False


def open_powerpoint_at(path: str, slide: int) -> bool:
    """Open the deck in PowerPoint on the right slide. Returns False if that
    fails, so the caller can open it the normal way.
    The path travels in an environment variable, never inside the script."""
    if not powerpoint_installed():
        return False
    script = (
        "$ErrorActionPreference='Stop';"
        "$pp=New-Object -ComObject PowerPoint.Application;$pp.Visible=-1;"
        # Reuse the deck if it's already open, instead of opening a second copy.
        "$p=$null;foreach($x in $pp.Presentations){if($x.FullName -ieq $env:SF_PATH){$p=$x}};"
        "if(-not $p){$p=$pp.Presentations.Open($env:SF_PATH)};"
        "if($p.Windows.Count -lt 1){[void]$p.NewWindow()};"
        "$w=$p.Windows.Item(1);"
        "$n=[Math]::Max(1,[Math]::Min([int]$env:SF_SLIDE,$p.Slides.Count));"
        "$w.Activate();$w.View.GotoSlide($n);"
        "if($w.WindowState -eq 2){$w.WindowState=1}"  # un-minimize
    )
    env = dict(os.environ, SF_PATH=path, SF_SLIDE=str(slide))
    try:
        import ctypes  # Let PowerPoint take the foreground; Windows blocks that otherwise.
        ctypes.windll.user32.AllowSetForegroundWindow(-1)
    except Exception:
        pass
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
                           env=env, creationflags=NO_WINDOW, capture_output=True, timeout=45)
        return r.returncode == 0
    except (OSError, subprocess.TimeoutExpired):
        return False


def open_pdf_at(path: str, page: int) -> bool:
    """Edge ships with Windows and can open a PDF on a given page."""
    from pathlib import Path

    for base in (os.environ.get("ProgramFiles(x86)"), os.environ.get("ProgramFiles")):
        if not base:
            continue
        edge = os.path.join(base, "Microsoft", "Edge", "Application", "msedge.exe")
        if os.path.isfile(edge):
            subprocess.Popen([edge, Path(path).as_uri() + f"#page={page}"])
            return True
    return False


# ---------------------------------------------------------------- window

_mutex = None


def claim_single_instance() -> bool:
    """A second copy can't share the window's browser data and would open
    blank, so double-clicking again just brings the open window forward."""
    import ctypes

    global _mutex
    k32, u32 = ctypes.windll.kernel32, ctypes.windll.user32
    import hashlib
    name = "Local\\StudyBuddy-" + hashlib.sha1(os.path.normcase(DATA_DIR).encode()).hexdigest()[:16]
    _mutex = k32.CreateMutexW(None, False, name)
    if k32.GetLastError() != 183:  # ERROR_ALREADY_EXISTS
        return True
    hwnd = u32.FindWindowW(None, APP_NAME)
    if hwnd:
        u32.ShowWindow(hwnd, 9)  # SW_RESTORE
        u32.SetForegroundWindow(hwnd)
    return False


def main():
    if "--uninstall" in sys.argv:
        installer.uninstall(DATA_DIR)
        return

    if not claim_single_instance():
        return

    os.makedirs(DATA_DIR, exist_ok=True)
    lib = Library(os.path.join(DATA_DIR, "library.db"))
    api = Api(lib)

    window = webview.create_window(
        APP_NAME, url=resource("ui", "index.html"), js_api=api,
        width=1280, height=820, min_size=(820, 560), background_color="#F7F6F3",
    )
    api._window = window

    def on_drop(e):
        files = e.get("dataTransfer", {}).get("files", [])
        paths = [f.get("pywebviewFullPath") for f in files if f.get("pywebviewFullPath")]
        r = api._add(paths)
        window.evaluate_js(f"window.onDropped({json.dumps(r)})")

    def on_loaded():
        doc = window.dom.document
        doc.events.dragover += DOMEventHandler(lambda e: None, prevent_default=True)
        doc.events.drop += DOMEventHandler(on_drop, prevent_default=True)
        api.rescan()  # pick up anything added to the folders since last time

    window.events.loaded += on_loaded
    webview.start(private_mode=True, storage_path=os.path.join(DATA_DIR, "webview"))

    if api.relaunch:
        import ctypes
        ctypes.windll.kernel32.CloseHandle(_mutex)
        installer.launch_installed()


if __name__ == "__main__":
    main()
