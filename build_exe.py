"""
Build file Windows .exe portabel dengan PyInstaller:
  1. Siskeudes_AutoBot_Pro_UPLOAD/Siskeudes_AutoBot_Pro.exe  (Versi Publik — 100% Gratis + Auto-Update GitHub)
  2. PRIBADI_PEMILIK/Siskeudes_AutoBot_Pribadi.exe           (Versi Pribadi Pemilik — jika app_pro_pribadi.py tersedia)
"""

from __future__ import annotations

import shutil
import subprocess
import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
PYTHON = sys.executable

PUBLIC_DIR = BASE_DIR / "Siskeudes_AutoBot_Pro_UPLOAD"
PRIBADI_DIR = BASE_DIR / "PRIBADI_PEMILIK"
DIST_DIR = BASE_DIR / "dist"


def run_pyinstaller(args: list[str], label: str) -> None:
    print(f"\n{'=' * 64}\n  BUILDING: {label}\n{'=' * 64}")
    cmd = [PYTHON, "-m", "PyInstaller", *args]
    res = subprocess.run(cmd, cwd=BASE_DIR)
    if res.returncode != 0:
        raise RuntimeError(f"PyInstaller gagal saat build {label} (exit code {res.returncode})")


def audit_binary(exe_path: Path, forbidden: list[bytes]) -> None:
    data = exe_path.read_bytes()
    hits = [tok.decode("utf-8", errors="replace") for tok in forbidden if tok in data]
    if hits:
        raise RuntimeError(f"AUDIT GAGAL pada {exe_path.name}: ditemukan marker terlarang -> {hits}")


def main() -> None:
    app_icon = str(BASE_DIR / "assets" / "app_icon.ico")
    app_logo = str(BASE_DIR / "assets" / "app_logo.png")
    qris_img = str(BASE_DIR / "assets" / "qris_payment.png")

    for req in (app_icon, app_logo, qris_img):
        if not Path(req).is_file():
            raise FileNotFoundError(f"Asset wajib tidak ditemukan: {req}")

    PUBLIC_DIR.mkdir(parents=True, exist_ok=True)
    DIST_DIR.mkdir(parents=True, exist_ok=True)

    common_excludes = [
        "--exclude-module", "admin_signer",
        "--exclude-module", "admin_keygen_gui",
        "--exclude-module", "license_core",
        "--exclude-module", "cryptography",
        "--exclude-module", "numpy",
        "--exclude-module", "imageio",
        "--exclude-module", "imageio_ffmpeg",
    ]
    common_hidden = [
        "--hidden-import", "pywinauto",
        "--hidden-import", "pywinauto.controls.win32_controls",
        "--hidden-import", "pywinauto.controls.common_controls",
        "--hidden-import", "openpyxl",
        "--hidden-import", "PIL._tkinter_finder",
    ]

    # 1. Build Siskeudes_AutoBot_Pro.exe (Versi Publik — 100% Gratis + Auto-Update GitHub + Donasi Saweria)
    run_pyinstaller(
        [
            "--onefile",
            "--noconsole",
            "--clean",
            "--noconfirm",
            "--name", "Siskeudes_AutoBot_Pro",
            "--icon", app_icon,
            "--distpath", str(PUBLIC_DIR),
            "--workpath", str(BASE_DIR / "build" / "pro_public"),
            "--specpath", str(BASE_DIR / "build"),
            "--collect-data", "customtkinter",
            "--add-data", f"{app_icon};assets",
            "--add-data", f"{app_logo};assets",
            "--add-data", f"{qris_img};assets",
            *common_excludes,
            "--exclude-module", "app_pro_pribadi",
            *common_hidden,
            str(BASE_DIR / "app_pro.py"),
        ],
        "Siskeudes_AutoBot_Pro.exe (Versi Publik — 100% Gratis + Auto-Update)",
    )

    pub_exe = PUBLIC_DIR / "Siskeudes_AutoBot_Pro.exe"
    shutil.copy2(pub_exe, DIST_DIR / "Siskeudes_AutoBot_Pro.exe")

    forbidden_markers = [b"PRIVATE KEY", b"admin_signer", b"license_core"]
    audit_binary(pub_exe, forbidden_markers)

    # 2. Build Siskeudes_AutoBot_Pribadi.exe jika file lokal app_pro_pribadi.py tersedia
    pribadi_src = BASE_DIR / "app_pro_pribadi.py"
    pribadi_exe: Path | None = None
    if pribadi_src.is_file():
        PRIBADI_DIR.mkdir(parents=True, exist_ok=True)
        run_pyinstaller(
            [
                "--onefile",
                "--noconsole",
                "--clean",
                "--noconfirm",
                "--name", "Siskeudes_AutoBot_Pribadi",
                "--icon", app_icon,
                "--distpath", str(PRIBADI_DIR),
                "--workpath", str(BASE_DIR / "build" / "pro_pribadi"),
                "--specpath", str(BASE_DIR / "build"),
                "--collect-data", "customtkinter",
                "--add-data", f"{app_icon};assets",
                "--add-data", f"{app_logo};assets",
                *common_excludes,
                *common_hidden,
                str(pribadi_src),
            ],
            "Siskeudes_AutoBot_Pribadi.exe (KHUSUS PRIBADI PEMILIK)",
        )
        pribadi_exe = PRIBADI_DIR / "Siskeudes_AutoBot_Pribadi.exe"
        audit_binary(pribadi_exe, forbidden_markers)

    print("\n" + "=" * 64)
    print("  BUILD SUKSES & LOLOS AUDIT KEAMANAN!")
    print(f"  1. Publik Gratis   : {pub_exe} ({pub_exe.stat().st_size / (1024*1024):.1f} MB)")
    if pribadi_exe is not None:
        print(f"  2. Edisi Pribadi   : {pribadi_exe} ({pribadi_exe.stat().st_size / (1024*1024):.1f} MB)")
    print("=" * 64)


if __name__ == "__main__":
    main()
