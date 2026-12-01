"""Build the download website (site/index.html) from the in-app guide.

app/ui/guide.html is the one copy of the guide. Parts marked data-only="app"
only make sense inside the app and are left out here; the app does the
opposite with data-only="web".

    .venv\\Scripts\\python tools\\build_site.py
"""

from __future__ import annotations

import html
import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "app"))

from installer import VERSION  # noqa: E402

REPO = "https://github.com/GoodTimesPM/study-buddy"
# GitHub sends this link to the newest release's file, so it never goes stale.
# A zip, because Edge holds back a new .exe as "not commonly downloaded" more often.
DOWNLOAD = REPO + "/releases/latest/download/Study-Buddy.zip"


def build() -> str:
    guide = open(os.path.join(ROOT, "app", "ui", "guide.html"), encoding="utf-8").read()
    guide = re.sub(r"<!--.*?-->\s*", "", guide, flags=re.S)
    # Marked elements are leaf-level (a p, li or button), never nested in their own tag.
    guide = re.sub(r'\s*<(\w+)[^>]*\bdata-only="app"[^>]*>.*?</\1>', "", guide, flags=re.S)
    guide = guide.replace(' data-only="web"', "")
    if "data-only" in guide or "data-link" in guide or "data-fill" in guide:
        raise SystemExit("guide.html has an app-only part this script can't remove")

    toc = "\n    ".join(
        f'<li><a href="#{sid}">{title}</a></li>'
        for sid, title in re.findall(r'<section id="([\w-]+)">\s*<h2>(.*?)</h2>', guide, re.S)
    )
    exe = os.path.join(ROOT, "dist", "Study Buddy.exe")
    # Compression barely shrinks the exe (PyInstaller already packs it), so its size is close.
    size = round(os.path.getsize(exe) / 1e6) if os.path.isfile(exe) else 30

    page = open(os.path.join(ROOT, "site", "template.html"), encoding="utf-8").read()
    for key, value in {"DOWNLOAD": html.escape(DOWNLOAD), "VERSION": VERSION, "SIZE": str(size),
                       "TOC": f"<ul>\n    {toc}\n    </ul>", "GUIDE": guide.strip()}.items():
        page = page.replace("{{" + key + "}}", value)
    return page


if __name__ == "__main__":
    out = os.path.join(ROOT, "site", "index.html")
    with open(out, "w", encoding="utf-8", newline="\n") as f:
        f.write(build())
    print("Wrote", out)
