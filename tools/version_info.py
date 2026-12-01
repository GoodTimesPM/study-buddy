"""Write build/version_info.txt for PyInstaller's --version-file.

Windows shows these details under the exe's Properties > Details, and
SignPath checks the product name before it signs.
"""

from __future__ import annotations

import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "app"))

from installer import VERSION  # noqa: E402

parts = tuple(int(p) for p in VERSION.split(".")) + (0,) * (4 - len(VERSION.split(".")))

TEXT = f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers={parts}, prodvers={parts}, mask=0x3f, flags=0x0, OS=0x40004,
                    fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable('040904B0', [
      StringStruct('CompanyName', 'Study Buddy'),
      StringStruct('FileDescription', 'Study Buddy'),
      StringStruct('FileVersion', '{VERSION}'),
      StringStruct('InternalName', 'Study Buddy'),
      StringStruct('LegalCopyright', 'MIT License'),
      StringStruct('OriginalFilename', 'Study-Buddy.exe'),
      StringStruct('ProductName', 'Study Buddy'),
      StringStruct('ProductVersion', '{VERSION}')])]),
    VarFileInfo([VarStruct('Translation', [1033, 1200])])
  ]
)
"""

if __name__ == "__main__":
    out = os.path.join(ROOT, "build", "version_info.txt")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8") as f:
        f.write(TEXT)
    print("Wrote", out)
