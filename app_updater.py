"""
Auto-Updater via GitHub Releases & update.json untuk Siskeudes AutoBot Pro.

Terinspirasi dari pola auto-update KantorKu Office:
- Mendukung GitHub Releases API (releases/latest) sekaligus file update.json.
- Jika GitHub API terkena rate-limit (HTTP 403/429), otomatis fallback ke
  raw.githubusercontent.com/.../update.json agar selalu andal di jaringan kantor desa.
- Mendukung unduhan dengan progress bar live, validasi header PE Windows ('MZ'),
  dan penggantian .exe otomatis + restart saat dijalankan sebagai binary portabel.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import urllib.error
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

APP_VERSION_NUM = "2.1.0"
APP_VERSION = f"v{APP_VERSION_NUM}"

GITHUB_OWNER = "deathhc"
GITHUB_REPO = "siskeudes-autobot-pro"

DEFAULT_UPDATE_URL = f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/releases/latest"
FALLBACK_UPDATE_JSON_URL = f"https://raw.githubusercontent.com/{GITHUB_OWNER}/{GITHUB_REPO}/main/update.json"
RELEASES_PAGE_URL = f"https://github.com/{GITHUB_OWNER}/{GITHUB_REPO}/releases/latest"

USER_AGENT = f"SiskeudesAutoBotPro/{APP_VERSION_NUM}"
MIN_VALID_EXE_BYTES = 5 * 1024 * 1024  # 5 MB sanity threshold for PyInstaller .exe


@dataclass
class UpdateSettings:
    manifest_url: str = DEFAULT_UPDATE_URL
    auto_check: bool = True


@dataclass
class UpdateCheckResult:
    ok: bool
    has_update: bool = False
    current_version: str = APP_VERSION_NUM
    remote_version: str = ""
    download_url: str = ""
    asset_name: str = ""
    asset_size: int = 0
    changelog: str = ""
    release_url: str = RELEASES_PAGE_URL
    source: str = ""
    error: str = ""


def _settings_path() -> Path:
    base = os.environ.get("LOCALAPPDATA") or str(Path.home())
    return Path(base) / "SiskeudesAutoBotPro" / "update_settings.json"


def load_update_settings() -> UpdateSettings:
    p = _settings_path()
    if not p.exists():
        return UpdateSettings()
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        url = str(data.get("manifest_url") or DEFAULT_UPDATE_URL).strip() or DEFAULT_UPDATE_URL
        auto_chk = bool(data.get("auto_check", True))
        return UpdateSettings(manifest_url=url, auto_check=auto_chk)
    except Exception:
        return UpdateSettings()


def save_update_settings(settings: UpdateSettings) -> None:
    p = _settings_path()
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "manifest_url": (settings.manifest_url or DEFAULT_UPDATE_URL).strip() or DEFAULT_UPDATE_URL,
            "auto_check": bool(settings.auto_check),
        }
        p.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    except Exception:
        pass


def parse_semver(version_str: str) -> tuple[int, int, int]:
    """Parse 'v2.1.0', '2.1', 'v2.1.0-beta' -> (2, 1, 0)."""
    cleaned = (version_str or "").strip().lstrip("vV")
    nums = [int(x) for x in re.findall(r"\d+", cleaned)[:3]]
    while len(nums) < 3:
        nums.append(0)
    return (nums[0], nums[1], nums[2])


def is_newer_version(remote_ver: str, current_ver: str) -> bool:
    return parse_semver(remote_ver) > parse_semver(current_ver)


def _fetch_json(url: str, timeout: float = 10.0) -> tuple[int, dict | None, str]:
    req = urllib.request.Request(
        url.strip(),
        headers={
            "Accept": "application/vnd.github+json, application/json",
            "User-Agent": USER_AGENT,
        },
        method="GET",
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
            return resp.status, json.loads(raw), ""
    except urllib.error.HTTPError as exc:
        return exc.code, None, f"Server mengembalikan HTTP {exc.code}"
    except urllib.error.URLError as exc:
        return 0, None, f"Tidak dapat terhubung ke internet / GitHub ({exc.reason})"
    except Exception as exc:
        return 0, None, f"Gagal membaca informasi update: {exc}"


def _parse_manifest_payload(
    data: dict,
    current_version: str,
    source_label: str,
) -> UpdateCheckResult:
    remote_ver = ""
    download_url = ""
    asset_name = ""
    asset_size = 0
    changelog = ""
    release_url = RELEASES_PAGE_URL

    # Format 1: Custom update.json (mirip KantorKu Office)
    if "version" in data or "versionName" in data:
        remote_ver = str(data.get("version") or data.get("versionName") or "").strip().lstrip("vV")
        download_url = str(data.get("downloadUrl") or data.get("exeUrl") or data.get("url") or "").strip()
        asset_name = str(data.get("assetName") or (Path(download_url).name if download_url else "")).strip()
        asset_size = int(data.get("assetSize") or 0)
        changelog = str(data.get("changelog") or "").strip()
        release_url = str(data.get("releaseUrl") or RELEASES_PAGE_URL).strip() or RELEASES_PAGE_URL

    # Format 2: GitHub Releases API JSON (releases/latest)
    if not remote_ver and "tag_name" in data:
        remote_ver = str(data.get("tag_name") or "").strip().lstrip("vV")
        changelog = str(data.get("body") or "").strip()
        release_url = str(data.get("html_url") or RELEASES_PAGE_URL).strip() or RELEASES_PAGE_URL
        assets = data.get("assets") or []
        chosen = None
        for asset in assets:
            if not isinstance(asset, dict):
                continue
            name = str(asset.get("name") or "")
            low = name.lower()
            if not low.endswith(".exe"):
                continue
            if "pribadi" in low or "keygen" in low:
                continue
            if low == "siskeudes_autobot_pro.exe":
                chosen = asset
                break
            if chosen is None:
                chosen = asset
        if chosen is not None:
            download_url = str(chosen.get("browser_download_url") or "").strip()
            asset_name = str(chosen.get("name") or "").strip()
            asset_size = int(chosen.get("size") or 0)

    if not remote_ver:
        return UpdateCheckResult(
            ok=False,
            current_version=current_version.lstrip("vV"),
            source=source_label,
            error="Format manifest pembaruan tidak dikenali (versi tidak ditemukan).",
        )

    cur_clean = current_version.strip().lstrip("vV")
    return UpdateCheckResult(
        ok=True,
        has_update=is_newer_version(remote_ver, cur_clean),
        current_version=cur_clean,
        remote_version=remote_ver,
        download_url=download_url,
        asset_name=asset_name or "Siskeudes_AutoBot_Pro.exe",
        asset_size=asset_size,
        changelog=changelog,
        release_url=release_url,
        source=source_label,
    )


def check_for_update(
    current_version: str = APP_VERSION_NUM,
    manifest_url: str | None = None,
    timeout: float = 10.0,
) -> UpdateCheckResult:
    """Check GitHub Releases (with automatic fallback to raw update.json on rate limit)."""
    url = (manifest_url or DEFAULT_UPDATE_URL).strip()
    if not url.startswith(("https://", "http://")):
        return UpdateCheckResult(
            ok=False,
            current_version=current_version.lstrip("vV"),
            error="URL pembaruan harus diawali https:// atau http://",
        )

    code, data, err = _fetch_json(url, timeout=timeout)
    if code in range(200, 300) and isinstance(data, dict):
        return _parse_manifest_payload(data, current_version, source_label=url)

    # Automatic fallback to raw update.json if default GitHub API failed or rate-limited
    if url == DEFAULT_UPDATE_URL and FALLBACK_UPDATE_JSON_URL:
        fb_code, fb_data, fb_err = _fetch_json(FALLBACK_UPDATE_JSON_URL, timeout=timeout)
        if fb_code in range(200, 300) and isinstance(fb_data, dict):
            return _parse_manifest_payload(fb_data, current_version, source_label=FALLBACK_UPDATE_JSON_URL)
        err = err or fb_err

    return UpdateCheckResult(
        ok=False,
        current_version=current_version.lstrip("vV"),
        source=url,
        error=err or "Gagal memeriksa pembaruan dari GitHub.",
    )


def download_update_exe(
    download_url: str,
    dest_dir: Path | None = None,
    filename: str = "Siskeudes_AutoBot_Pro_update.exe",
    on_progress: Callable[[int, int, int], None] | None = None,
    cancel_event: threading.Event | None = None,
    timeout: float = 30.0,
) -> tuple[bool, Path | None, str]:
    """Download updated .exe with progress callback (pct, downloaded_bytes, total_bytes) and PE verification."""
    url = (download_url or "").strip()
    if not url.startswith(("https://", "http://")):
        return False, None, "Tautan unduhan file .exe tidak valid."

    out_dir = dest_dir if dest_dir is not None else Path(tempfile.gettempdir()) / "SiskeudesAutoBotPro_Update"
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
        # Test write access; fallback to %TEMP% if app folder is read-only (e.g. Program Files)
        probe = out_dir / ".write_probe"
        probe.write_bytes(b"ok")
        probe.unlink(missing_ok=True)
    except Exception:
        out_dir = Path(tempfile.gettempdir()) / "SiskeudesAutoBotPro_Update"
        out_dir.mkdir(parents=True, exist_ok=True)

    target_path = out_dir / filename
    part_path = out_dir / f"{filename}.part"

    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT}, method="GET")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            total = int(resp.headers.get("Content-Length") or 0)
            downloaded = 0
            last_pct = -1
            with part_path.open("wb") as f:
                while True:
                    if cancel_event and cancel_event.is_set():
                        part_path.unlink(missing_ok=True)
                        return False, None, "Unduhan dibatalkan oleh pengguna."
                    chunk = resp.read(64 * 1024)
                    if not chunk:
                        break
                    f.write(chunk)
                    downloaded += len(chunk)
                    if on_progress:
                        pct = int((downloaded * 100) / total) if total > 0 else 0
                        pct = max(0, min(100, pct))
                        if pct != last_pct or total == 0:
                            last_pct = pct
                            on_progress(pct, downloaded, total)

        # Verify downloaded binary integrity: must be a valid Windows PE ('MZ') and >= 5 MB
        size = part_path.stat().st_size
        with part_path.open("rb") as f:
            magic = f.read(2)
        if magic != b"MZ" or size < MIN_VALID_EXE_BYTES:
            part_path.unlink(missing_ok=True)
            return (
                False,
                None,
                f"File yang diunduh bukan executable Windows yang valid (ukuran {size:,} bytes). Unduhan dibatalkan demi keamanan.",
            )

        if target_path.exists():
            target_path.unlink(missing_ok=True)
        shutil.move(str(part_path), str(target_path))
        if on_progress:
            on_progress(100, size, size)
        return True, target_path, "Unduhan selesai dan lolos verifikasi file .exe."
    except Exception as exc:
        part_path.unlink(missing_ok=True)
        return False, None, f"Gagal mengunduh pembaruan: {exc}"


def apply_windows_self_update(
    new_exe_path: Path,
    current_exe_path: Path | None = None,
) -> tuple[bool, bool, str]:
    """
    Replace the running frozen .exe via a detached temporary .bat updater and relaunch.
    Returns (ok, should_exit_app, message).
    """
    if not new_exe_path.is_file():
        return False, False, f"File pembaruan tidak ditemukan: {new_exe_path}"

    is_frozen = getattr(sys, "frozen", False)
    if not is_frozen:
        # Dev mode (.py): never overwrite python.exe; show downloaded exe folder instead
        return (
            True,
            False,
            f"Mode pengembangan (.py): file .exe terbaru tersimpan di:\n{new_exe_path}",
        )

    target_exe = (current_exe_path or Path(sys.executable)).resolve()
    new_exe = new_exe_path.resolve()
    bak_exe = target_exe.with_suffix(".exe.old")
    pid = os.getpid()

    bat_path = Path(tempfile.gettempdir()) / f"skd_autobot_updater_{pid}.bat"
    # Safe Windows batch script: waits for PID exit, retries move up to 20x, restores backup on failure, relaunches
    bat_content = (
        "@echo off\r\n"
        "setlocal enableextensions\r\n"
        f'set "TARGET={target_exe}"\r\n'
        f'set "NEWFILE={new_exe}"\r\n'
        f'set "BACKUP={bak_exe}"\r\n'
        f"set PID={pid}\r\n"
        "set /a TRIES=0\r\n"
        ":WAIT_EXIT\r\n"
        'tasklist /FI "PID eq %PID%" 2>NUL | find /I "%PID%" >NUL\r\n'
        "if not errorlevel 1 (\r\n"
        "  set /a TRIES+=1\r\n"
        "  if %TRIES% GEQ 30 goto DO_SWAP\r\n"
        "  timeout /t 1 /nobreak >NUL\r\n"
        "  goto WAIT_EXIT\r\n"
        ")\r\n"
        ":DO_SWAP\r\n"
        "set /a SWAP_TRIES=0\r\n"
        ":SWAP_LOOP\r\n"
        'if exist "%BACKUP%" del /f /q "%BACKUP%" >NUL 2>&1\r\n'
        'move /y "%TARGET%" "%BACKUP%" >NUL 2>&1\r\n'
        "if errorlevel 1 (\r\n"
        "  set /a SWAP_TRIES+=1\r\n"
        "  if %SWAP_TRIES% GEQ 15 goto RESTORE\r\n"
        "  timeout /t 1 /nobreak >NUL\r\n"
        "  goto SWAP_LOOP\r\n"
        ")\r\n"
        'move /y "%NEWFILE%" "%TARGET%" >NUL 2>&1\r\n'
        "if errorlevel 1 goto RESTORE\r\n"
        'if exist "%BACKUP%" del /f /q "%BACKUP%" >NUL 2>&1\r\n'
        'start "" "%TARGET%"\r\n'
        'del /f /q "%~f0" >NUL 2>&1\r\n'
        "exit /b 0\r\n"
        ":RESTORE\r\n"
        'if not exist "%TARGET%" if exist "%BACKUP%" move /y "%BACKUP%" "%TARGET%" >NUL 2>&1\r\n'
        'start "" "%TARGET%"\r\n'
        'del /f /q "%~f0" >NUL 2>&1\r\n'
        "exit /b 1\r\n"
    )
    bat_path.write_text(bat_content, encoding="utf-8")

    creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000) | getattr(subprocess, "DETACHED_PROCESS", 0x00000008)
    subprocess.Popen(
        ["cmd.exe", "/c", str(bat_path)],
        creationflags=creation_flags,
        close_fds=True,
    )
    return True, True, "Pembaruan siap dipasang! Aplikasi akan dimulai ulang secara otomatis."
