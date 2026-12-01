"""Reads text out of pictures with the OCR engine built into Windows 10 and 11.

Nothing to download and nothing leaves the PC. The engine uses the languages
installed in Windows; if none of them support OCR, `available()` is False and
the app says so instead of failing.
"""

from __future__ import annotations

import asyncio
import base64
import ctypes
import io
import os
import re
import subprocess
import threading
from dataclasses import dataclass, field

_engine = None
_engine_lock = threading.Lock()
_checked = False

MIN_SIDE = 80        # pictures smaller than this are icons and bullets
TARGET_LONG = 2400   # small pictures are scaled up toward this, big ones down


@dataclass
class OcrResult:
    text: str = ""
    # One box per word, as fractions of the picture: (word, x, y, w, h)
    boxes: list[tuple[str, float, float, float, float]] = field(default_factory=list)


def _get_engine():
    global _engine, _checked
    with _engine_lock:
        if not _checked:
            _checked = True
            _engine = None
            if os.environ.get("STUDY_BUDDY_NO_OCR"):
                return None  # tests: act like a PC without text recognition
            try:
                from winrt.windows.media.ocr import OcrEngine
                _engine = OcrEngine.try_create_from_user_profile_languages()
                if _engine is None:
                    # The display language has no OCR pack, but another
                    # installed language might (English is the usual one).
                    for lang in OcrEngine.available_recognizer_languages:
                        _engine = OcrEngine.try_create_from_language(lang)
                        if _engine is not None:
                            break
            except Exception:
                _engine = None
        return _engine


def reset() -> None:
    """Check again, for example after the language pack was installed."""
    global _checked
    with _engine_lock:
        _checked = False


def available() -> bool:
    return _get_engine() is not None


def _prepare(img):
    """Scale so text is a size the engine reads well, within its limits."""
    from PIL import Image
    from winrt.windows.media.ocr import OcrEngine

    img = img.convert("RGB")
    w, h = img.size
    longest = max(w, h)
    limit = min(OcrEngine.max_image_dimension, 4000)
    scale = 1.0
    if longest < TARGET_LONG / 2:
        scale = min(2.0, (TARGET_LONG / 2) / longest)
    if longest * scale > limit:
        scale = limit / longest
    if scale != 1.0:
        img = img.resize((max(1, round(w * scale)), max(1, round(h * scale))), Image.LANCZOS)
    return img


async def _recognize(img):
    from winrt.windows.graphics.imaging import BitmapAlphaMode, BitmapPixelFormat, SoftwareBitmap
    from winrt.windows.storage.streams import DataWriter

    writer = DataWriter()
    writer.write_bytes(img.convert("RGBA").tobytes("raw", "BGRA"))
    bmp = SoftwareBitmap.create_copy_from_buffer(
        writer.detach_buffer(), BitmapPixelFormat.BGRA8, img.width, img.height, BitmapAlphaMode.PREMULTIPLIED)
    return await _get_engine().recognize_async(bmp)


def read_image(img) -> OcrResult:
    """OCR a PIL image. Returns empty text if OCR isn't available."""
    if _get_engine() is None:
        return OcrResult()
    if min(img.size) < MIN_SIDE:
        return OcrResult()
    img = _prepare(img)
    try:
        result = asyncio.run(_recognize(img))
    except Exception:
        return OcrResult()
    W, H = img.size
    lines, boxes = [], []
    for line in result.lines:
        lines.append(line.text)
        for word in line.words:
            r = word.bounding_rect
            boxes.append((word.text, r.x / W, r.y / H, r.width / W, r.height / H))
    return OcrResult("\n".join(lines), boxes)


def read_image_bytes(blob: bytes) -> OcrResult:
    from PIL import Image

    try:
        img = Image.open(io.BytesIO(blob))
        img.load()
    except Exception:
        return OcrResult()  # formats Pillow can't open, such as some WMF/EMF
    if img.mode in ("RGBA", "LA", "P"):
        # Transparent areas would turn black; put the picture on white.
        img = img.convert("RGBA")
        bg = Image.new("RGBA", img.size, "white")
        bg.alpha_composite(img)
        img = bg
    return read_image(img)


# ---------------------------------------------------------------- installing

def _locale_tag() -> str:
    buf = ctypes.create_unicode_buffer(85)
    if ctypes.windll.kernel32.GetUserDefaultLocaleName(buf, 85):
        tag = buf.value
        if re.fullmatch(r"[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8}){0,3}", tag):
            return tag
    return "en-US"


def install_script(tag: str) -> str:
    """The PowerShell that runs as administrator: add Windows' OCR pack for
    the PC's language, or English if Windows has none for that language."""
    if not re.fullmatch(r"[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8}){0,3}", tag):
        tag = "en-US"
    return (
        "$ErrorActionPreference='Stop';"
        "$all=Get-WindowsCapability -Online | Where-Object { $_.Name -like 'Language.OCR~~~*' };"
        f"$c=$all | Where-Object {{ $_.Name -like 'Language.OCR~~~{tag}~*' }} | Select-Object -First 1;"
        "if(-not $c){$c=$all | Where-Object { $_.Name -like 'Language.OCR~~~en-US~*' } | Select-Object -First 1};"
        "if(-not $c){exit 2};"
        "if($c.State -ne 'Installed'){Add-WindowsCapability -Online -Name $c.Name | Out-Null};"
        "exit 0"
    )


def install_language() -> dict:
    """Ask Windows (with its administrator prompt) to add text recognition.
    It downloads a small language pack from Windows Update, once."""
    encoded = base64.b64encode(install_script(_locale_tag()).encode("utf-16-le")).decode()
    # The script travels as an encoded argument, so nothing in it is parsed twice.
    launcher = ("try{$p=Start-Process powershell -Verb RunAs -Wait -PassThru -WindowStyle Hidden "
                "-ArgumentList '-NoProfile','-NonInteractive','-EncodedCommand',$env:SF_CMD;exit $p.ExitCode}"
                "catch{exit 1223}")
    env = dict(os.environ, SF_CMD=encoded)
    try:
        r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", launcher],
                           env=env, capture_output=True, timeout=1800, creationflags=0x08000000)
        code = r.returncode
    except subprocess.TimeoutExpired:
        return {"ok": False, "message": "It took too long. Check the internet connection and try again."}
    except OSError:
        code = -1
    if code == 1223:
        return {"ok": False, "message": "Windows didn't get permission, so nothing was installed."}
    if code == 2:
        return {"ok": False, "message": "Windows doesn't offer text recognition on this PC."}
    if code != 0:
        return {"ok": False, "message": "The install didn't finish. It downloads from Microsoft, "
                                        "so check the internet connection and try again."}
    reset()
    if not available():
        return {"ok": True, "restart": True,
                "message": "Installed. Close and reopen Study Buddy to start reading pictures."}
    return {"ok": True, "restart": False, "message": ""}
