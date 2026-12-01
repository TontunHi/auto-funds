"""Self-update from GitHub Releases: check for a newer .exe, download it, swap it in, relaunch.

Flow: the running (old) app calls check_for_update() -> UI shows a banner -> user clicks update ->
start_download() fetches the new exe next to the old one -> apply_and_restart() launches a tiny
batch script that waits for this process to exit, replaces the exe and starts it again.
"""

import hashlib
import json
import os
import re
import subprocess
import sys
import threading
import time
import urllib.request
from pathlib import Path

from app_paths import DATA_DIR, FROZEN
from version import EXE_ASSET_NAME, GITHUB_REPO, __version__

CHECK_TTL_SECONDS = 600
HTTP_TIMEOUT = 8

_lock = threading.Lock()
_state: dict = {
    "current_version": __version__,
    "checked_at": 0.0,
    "available": False,
    "latest_version": None,
    "notes": "",
    "release_url": None,
    "asset_url": None,
    "asset_size": 0,
    "asset_sha256": None,
    "check_error": None,
    "can_self_update": FROZEN,
    "download": {"status": "idle", "downloaded": 0, "total": 0, "error": None},
}


def _repo() -> str:
    return os.environ.get("KTB_UPDATE_REPO", GITHUB_REPO)


def parse_version(text: str) -> tuple[int, ...]:
    """'v1.2.10' -> (1, 2, 10). Non-numeric suffixes (e.g. '-beta') are ignored."""
    nums = re.findall(r"\d+", str(text).split("-")[0])
    return tuple(int(n) for n in nums) or (0,)


def is_newer(latest: str, current: str) -> bool:
    return parse_version(latest) > parse_version(current)


def _get_json(url: str):
    req = urllib.request.Request(
        url, headers={"Accept": "application/vnd.github+json", "User-Agent": "ktb-autofunds-updater"}
    )
    with urllib.request.urlopen(req, timeout=HTTP_TIMEOUT) as resp:
        return json.loads(resp.read().decode("utf-8"))


def check_for_update(force: bool = False) -> dict:
    """Ask GitHub for the latest release (cached for CHECK_TTL_SECONDS). Never raises."""
    with _lock:
        fresh = time.time() - _state["checked_at"] < CHECK_TTL_SECONDS
        if fresh and not force:
            return dict(_state)
        if _state["download"]["status"] in ("downloading", "ready"):
            return dict(_state)

    repo = _repo()
    try:
        if "/" not in repo or repo.startswith("OWNER/"):
            raise RuntimeError("ยังไม่ได้ตั้งค่า GITHUB_REPO ใน version.py")
        api = os.environ.get("KTB_UPDATE_API", "https://api.github.com")  # override only for tests
        rel = _get_json(f"{api}/repos/{repo}/releases/latest")
        tag = rel.get("tag_name") or ""
        asset = next((a for a in rel.get("assets", []) if a.get("name") == EXE_ASSET_NAME), None)
        digest = (asset or {}).get("digest") or ""
        update = {
            "latest_version": tag.lstrip("vV"),
            "notes": (rel.get("body") or "").strip()[:2000],
            "release_url": rel.get("html_url"),
            "asset_url": (asset or {}).get("browser_download_url"),
            "asset_size": (asset or {}).get("size", 0),
            "asset_sha256": digest.split(":", 1)[1].lower() if digest.startswith("sha256:") else None,
            "available": bool(tag and asset and is_newer(tag, __version__)),
            "check_error": None,
        }
    except Exception as exc:  # offline / rate-limited / bad config: keep the app usable
        update = {"available": False, "check_error": str(exc)}

    with _lock:
        _state.update(update)
        _state["checked_at"] = time.time()
        return dict(_state)


def get_state() -> dict:
    with _lock:
        return dict(_state)


def _new_exe_path() -> Path:
    return Path(sys.executable).with_name(EXE_ASSET_NAME + ".new")


def _download_worker(url: str, size: int, expected_sha: str | None) -> None:
    dest = _new_exe_path()
    sha = hashlib.sha256()
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "ktb-autofunds-updater"})
        with urllib.request.urlopen(req, timeout=30) as resp, open(dest, "wb") as fh:
            total = int(resp.headers.get("Content-Length") or size or 0)
            with _lock:
                _state["download"].update(total=total, downloaded=0)
            while chunk := resp.read(256 * 1024):
                fh.write(chunk)
                sha.update(chunk)
                with _lock:
                    _state["download"]["downloaded"] += len(chunk)
        if expected_sha and sha.hexdigest().lower() != expected_sha:
            raise RuntimeError("ไฟล์ที่ดาวน์โหลดไม่ตรงกับ checksum (SHA-256) ของ release")
        with _lock:
            _state["download"]["status"] = "ready"
    except Exception as exc:
        dest.unlink(missing_ok=True)
        with _lock:
            _state["download"].update(status="error", error=str(exc))


def start_download() -> dict:
    """Begin downloading the new exe in the background. Raises RuntimeError if not possible."""
    with _lock:
        if not _state["can_self_update"]:
            raise RuntimeError("อัพเดทอัตโนมัติใช้ได้เฉพาะเมื่อเปิดจากไฟล์ .exe (ตอนนี้รันจากซอร์สโค้ด)")
        if not (_state["available"] and _state["asset_url"]):
            raise RuntimeError("ไม่มีเวอร์ชันใหม่ให้อัพเดท")
        if _state["download"]["status"] == "downloading":
            return dict(_state)
        _state["download"] = {"status": "downloading", "downloaded": 0, "total": 0, "error": None}
        url, size, sha = _state["asset_url"], _state["asset_size"], _state["asset_sha256"]
    threading.Thread(target=_download_worker, args=(url, size, sha), daemon=True).start()
    return get_state()


def apply_and_restart() -> None:
    """Launch the swap script and exit the app. Call only when download status is 'ready'."""
    with _lock:
        if _state["download"]["status"] != "ready":
            raise RuntimeError("ยังดาวน์โหลดไม่เสร็จ")
    exe = Path(sys.executable)
    new = _new_exe_path()
    if not new.exists():
        raise RuntimeError("ไม่พบไฟล์อัพเดทที่ดาวน์โหลดไว้")

    script = DATA_DIR / "_apply_update.bat"
    # Wait until the old exe is unlocked, replace it, relaunch, then delete this script.
    script.write_text(
        "@echo off\r\n"
        "set tries=0\r\n"
        ":retry\r\n"
        "set /a tries+=1\r\n"
        "if %tries% GTR 60 exit /b 1\r\n"
        "timeout /t 1 /nobreak >nul\r\n"
        f'move /y "{new}" "{exe}" >nul 2>&1\r\n'
        "if errorlevel 1 goto retry\r\n"
        f'start "" "{exe}"\r\n'
        '(goto) 2>nul & del "%~f0"\r\n',
        encoding="ascii",
    )
    env = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1")
    subprocess.Popen(
        ["cmd", "/c", str(script)],
        env=env,
        cwd=str(DATA_DIR),
        creationflags=subprocess.CREATE_NEW_PROCESS_GROUP | subprocess.DETACHED_PROCESS | subprocess.CREATE_NO_WINDOW,
        close_fds=True,
    )
    # Give the HTTP response a moment to flush, then terminate so the exe file is released.
    threading.Timer(0.7, lambda: os._exit(0)).start()
