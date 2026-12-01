"""Per-user install with no admin prompt.

The download is one file, Study Buddy.exe. On first run it offers to install
itself: it copies into %LOCALAPPDATA%\\Programs\\Study Buddy, adds Start menu
and desktop shortcuts, and registers with Settings > Apps so it can be removed
like any other program. Choosing "just run it" leaves the exe where it is.
"""

from __future__ import annotations

import ctypes
import os
import shutil
import subprocess
import sys

APP_NAME = "Study Buddy"
EXE_NAME = "Study Buddy.exe"
VERSION = "1.6.1"
UNINSTALL_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\StudyBuddy"
NO_WINDOW = 0x08000000


def install_dir() -> str:
    return os.path.join(os.environ["LOCALAPPDATA"], "Programs", APP_NAME)


def installed_exe() -> str:
    return os.path.join(install_dir(), EXE_NAME)


def _shortcut_paths() -> list[str]:
    appdata = os.environ.get("APPDATA", "")
    start = os.path.join(appdata, "Microsoft", "Windows", "Start Menu", "Programs", APP_NAME + ".lnk")
    return [start, os.path.join(_desktop(), APP_NAME + ".lnk")]


def _desktop() -> str:
    # Desktop can be redirected to OneDrive, so ask Windows where it is.
    buf = ctypes.create_unicode_buffer(260)
    if ctypes.windll.shell32.SHGetFolderPathW(None, 0x10, None, 0, buf) == 0:
        return buf.value
    return os.path.join(os.path.expanduser("~"), "Desktop")


def state(settings: dict) -> dict:
    frozen = getattr(sys, "frozen", False)
    here = os.path.normcase(os.path.abspath(sys.executable))
    is_installed = frozen and here == os.path.normcase(installed_exe())
    ask = frozen and not is_installed and settings.get("install_choice") not in ("portable",)
    return {"frozen": frozen, "installed": is_installed, "ask": ask,
            "elsewhere": frozen and not is_installed and os.path.isfile(installed_exe())}


def _make_shortcut(lnk: str, target: str) -> None:
    os.makedirs(os.path.dirname(lnk), exist_ok=True)
    script = ("$s=(New-Object -ComObject WScript.Shell).CreateShortcut($env:SF_LNK);"
              "$s.TargetPath=$env:SF_TARGET;$s.WorkingDirectory=$env:SF_DIR;"
              "$s.IconLocation=$env:SF_TARGET+',0';$s.Save()")
    env = dict(os.environ, SF_LNK=lnk, SF_TARGET=target, SF_DIR=os.path.dirname(target))
    subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
                   env=env, creationflags=NO_WINDOW, capture_output=True, timeout=30)


def install(desktop: bool = True) -> dict:
    if not getattr(sys, "frozen", False):
        return {"ok": False, "message": "Installing only works from the built app."}
    try:
        os.makedirs(install_dir(), exist_ok=True)
        shutil.copy2(sys.executable, installed_exe())
    except PermissionError:
        return {"ok": False, "message": "Study Buddy is already open from its installed copy. Close it and try again."}
    except OSError as e:
        return {"ok": False, "message": f"Couldn't copy the program: {e.strerror or e}"}

    start, desk = _shortcut_paths()
    _make_shortcut(start, installed_exe())
    if desktop:
        _make_shortcut(desk, installed_exe())

    import winreg
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY) as k:
        exe = installed_exe()
        winreg.SetValueEx(k, "DisplayName", 0, winreg.REG_SZ, APP_NAME)
        winreg.SetValueEx(k, "DisplayVersion", 0, winreg.REG_SZ, VERSION)
        winreg.SetValueEx(k, "Publisher", 0, winreg.REG_SZ, APP_NAME)
        winreg.SetValueEx(k, "DisplayIcon", 0, winreg.REG_SZ, exe)
        winreg.SetValueEx(k, "InstallLocation", 0, winreg.REG_SZ, install_dir())
        winreg.SetValueEx(k, "UninstallString", 0, winreg.REG_SZ, f'"{exe}" --uninstall')
        winreg.SetValueEx(k, "NoModify", 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(k, "NoRepair", 0, winreg.REG_DWORD, 1)
        try:
            winreg.SetValueEx(k, "EstimatedSize", 0, winreg.REG_DWORD, os.path.getsize(exe) // 1024)
        except OSError:
            pass
    return {"ok": True}


def launch_installed() -> None:
    subprocess.Popen([installed_exe()], cwd=install_dir(), close_fds=True)


def _ask(text: str, flags: int) -> int:
    return ctypes.windll.user32.MessageBoxW(None, text, APP_NAME, flags)


def uninstall(data_dir: str) -> None:
    MB_YESNO, MB_ICONQ, YES = 0x04, 0x20, 6
    if _ask("Remove Study Buddy from this PC?\n\nYour own files are never touched.", MB_YESNO | MB_ICONQ) != YES:
        return
    keep = _ask("Keep your library so it's ready if you install Study Buddy again?\n\n"
                "Choose No to also delete the search index.", MB_YESNO | MB_ICONQ) == YES

    # Close the open window and wait for its process to exit, so its files
    # (the library and the program) are no longer in use.
    u32, k32 = ctypes.windll.user32, ctypes.windll.kernel32
    hwnd = u32.FindWindowW(None, APP_NAME)
    if hwnd:
        pid = ctypes.c_ulong()
        u32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        proc = k32.OpenProcess(0x00100000, False, pid.value)  # SYNCHRONIZE
        u32.PostMessageW(hwnd, 0x0010, 0, 0)  # WM_CLOSE
        if proc:
            k32.WaitForSingleObject(proc, 15000)
            k32.CloseHandle(proc)

    for lnk in _shortcut_paths():
        try:
            os.remove(lnk)
        except OSError:
            pass
    try:
        import winreg
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, UNINSTALL_KEY)
    except OSError:
        pass
    _ask("Study Buddy has been removed.", 0x40)

    # A running exe can't delete itself. A hidden PowerShell waits for this
    # process and the launcher that unpacked it (its parent) to exit, then
    # deletes the program folder and, if asked, the library. Paths travel in
    # environment variables, never inside the script text.
    targets = []
    if os.path.normcase(os.path.dirname(os.path.abspath(sys.executable))) == os.path.normcase(install_dir()):
        targets.append(install_dir())
    if not keep:
        targets.append(data_dir)
    if targets:
        script = ("$ids=$env:SF_PIDS -split ',';"
                  "foreach($i in $ids){try{Wait-Process -Id ([int]$i) -Timeout 60 -ErrorAction Stop}catch{}};"
                  "foreach($t in ($env:SF_TARGETS -split '\\|')){"
                  "for($n=0;$n -lt 10 -and (Test-Path -LiteralPath $t);$n++){"
                  "Remove-Item -LiteralPath $t -Recurse -Force -ErrorAction SilentlyContinue;Start-Sleep 1}}")
        env = dict(os.environ, SF_PIDS=f"{os.getpid()},{os.getppid()}", SF_TARGETS="|".join(targets))
        subprocess.Popen(["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
                         env=env, creationflags=NO_WINDOW, close_fds=True,
                         cwd=os.environ.get("TEMP", "C:\\"))
