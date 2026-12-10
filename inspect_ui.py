"""
Read-only UI Inspector for Siskeudes (SimKeuDesaV21.exe).
Run directly on the user's desktop via 1_INSPEKSI_FORM.bat.
Captures:
  1. ui_snapshot.json  - Complete Win32 + UIA control tree (class, text, parent,
                         WS_TABSTOP, ES_READONLY, enabled/visible, absolute & relative rects)
  2. siskeudes_form.png - Screenshot of the main visible Siskeudes window (via PrintWindow / ImageGrab)
"""

import ctypes
from ctypes import wintypes
import json
import subprocess
import sys
import time
from pathlib import Path

from PIL import Image, ImageGrab

user32 = ctypes.windll.user32
gdi32 = ctypes.windll.gdi32

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)  # Per-monitor DPI aware
except Exception:
    try:
        user32.SetProcessDPIAware()
    except Exception:
        pass

GWL_STYLE = -16
WS_TABSTOP = 0x00010000
ES_READONLY = 0x0800
PW_RENDERFULLCONTENT = 0x00000002


def is_admin() -> bool:
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def get_siskeudes_pids() -> list[int]:
    out = subprocess.check_output(
        [
            "powershell",
            "-NoProfile",
            "-Command",
            "Get-Process -Name 'SimKeuDesa*' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id",
        ],
        text=True,
    ).strip()
    return [int(line.strip()) for line in out.splitlines() if line.strip().isdigit()]


def get_window_style(hwnd: int) -> int:
    return user32.GetWindowLongW(hwnd, GWL_STYLE)


def get_parent_hwnd(hwnd: int) -> int:
    return user32.GetParent(hwnd)


def capture_window_png(hwnd: int, rect: tuple[int, int, int, int], out_path: Path) -> str:
    """Try PrintWindow first (captures even if occluded), fallback to ImageGrab."""
    left, top, right, bottom = rect
    width = max(1, right - left)
    height = max(1, bottom - top)

    try:
        # Try PrintWindow
        hwnd_dc = user32.GetWindowDC(hwnd)
        mfc_dc = gdi32.CreateCompatibleDC(hwnd_dc)
        bitmap = gdi32.CreateCompatibleBitmap(hwnd_dc, width, height)
        old_obj = gdi32.SelectObject(mfc_dc, bitmap)

        res = user32.PrintWindow(hwnd, mfc_dc, PW_RENDERFULLCONTENT)
        if not res:
            res = user32.PrintWindow(hwnd, mfc_dc, 0)

        if res:
            class BITMAPINFOHEADER(ctypes.Structure):
                _fields_ = [
                    ("biSize", wintypes.DWORD),
                    ("biWidth", wintypes.LONG),
                    ("biHeight", wintypes.LONG),
                    ("biPlanes", wintypes.WORD),
                    ("biBitCount", wintypes.WORD),
                    ("biCompression", wintypes.DWORD),
                    ("biSizeImage", wintypes.DWORD),
                    ("biXPelsPerMeter", wintypes.LONG),
                    ("biYPelsPerMeter", wintypes.LONG),
                    ("biClrUsed", wintypes.DWORD),
                    ("biClrImportant", wintypes.DWORD),
                ]

            bmi = BITMAPINFOHEADER()
            bmi.biSize = ctypes.sizeof(BITMAPINFOHEADER)
            bmi.biWidth = width
            bmi.biHeight = -height  # top-down
            bmi.biPlanes = 1
            bmi.biBitCount = 32
            bmi.biCompression = 0  # BI_RGB

            buf = ctypes.create_string_buffer(width * height * 4)
            bits = gdi32.GetDIBits(mfc_dc, bitmap, 0, height, buf, ctypes.byref(bmi), 0)
            gdi32.SelectObject(mfc_dc, old_obj)
            gdi32.DeleteObject(bitmap)
            gdi32.DeleteDC(mfc_dc)
            user32.ReleaseDC(hwnd, hwnd_dc)

            if bits:
                img = Image.frombuffer("RGBA", (width, height), buf, "raw", "BGRA", 0, 1).convert("RGB")
                # Check if image is completely black (PrintWindow failed silently)
                extrema = img.getextrema()
                if any(hi > 0 for _, hi in extrema):
                    img.save(out_path)
                    return "PrintWindow"
        else:
            gdi32.SelectObject(mfc_dc, old_obj)
            gdi32.DeleteObject(bitmap)
            gdi32.DeleteDC(mfc_dc)
            user32.ReleaseDC(hwnd, hwnd_dc)
    except Exception:
        pass

    # Fallback: screen region grab
    try:
        img = ImageGrab.grab(bbox=(left, top, right, bottom), all_screens=True)
        img.save(out_path)
        return "ImageGrab"
    except Exception as exc:
        return f"FAILED: {exc}"


def inspect_win32(pids: list[int]) -> list[dict]:
    from pywinauto import Desktop

    results = []
    desktop = Desktop(backend="win32")
    for w in desktop.windows():
        try:
            pid = w.process_id()
            if pid not in pids:
                continue
            rect = w.rectangle()
            w_rect = [rect.left, rect.top, rect.right, rect.bottom]
            info = {
                "pid": pid,
                "handle": w.handle,
                "title": w.window_text(),
                "class": w.class_name(),
                "visible": w.is_visible(),
                "enabled": w.is_enabled(),
                "rect": w_rect,
                "children": [],
            }
            if w.is_visible():
                for idx, child in enumerate(w.descendants()):
                    try:
                        if not child.is_visible():
                            continue
                        crect = child.rectangle()
                        style = get_window_style(child.handle)
                        info["children"].append(
                            {
                                "idx": idx,
                                "handle": child.handle,
                                "parent": get_parent_hwnd(child.handle),
                                "class": child.class_name(),
                                "control_id": child.control_id(),
                                "text": (child.window_text() or "")[:150],
                                "enabled": child.is_enabled(),
                                "tabstop": bool(style & WS_TABSTOP),
                                "readonly_bit": bool(style & ES_READONLY),
                                "rect": [crect.left, crect.top, crect.right, crect.bottom],
                                "rel_rect": [
                                    crect.left - rect.left,
                                    crect.top - rect.top,
                                    crect.right - rect.left,
                                    crect.bottom - rect.top,
                                ],
                            }
                        )
                    except Exception:
                        continue
            results.append(info)
        except Exception as exc:
            results.append({"error": str(exc)})
    return results


def inspect_uia(pids: list[int]) -> list[dict]:
    from pywinauto import Desktop

    results = []
    desktop = Desktop(backend="uia")
    for w in desktop.windows():
        try:
            pid = w.process_id()
            if pid not in pids:
                continue
            rect = w.rectangle()
            info = {
                "pid": pid,
                "title": w.window_text(),
                "class": w.class_name(),
                "control_type": w.element_info.control_type,
                "visible": w.is_visible(),
                "rect": [rect.left, rect.top, rect.right, rect.bottom],
                "children": [],
            }
            if w.is_visible():
                for idx, child in enumerate(w.descendants()):
                    try:
                        crect = child.rectangle()
                        if crect.width() <= 0 or crect.height() <= 0:
                            continue
                        info["children"].append(
                            {
                                "idx": idx,
                                "control_type": child.element_info.control_type,
                                "class": child.class_name(),
                                "automation_id": child.element_info.automation_id,
                                "name": (child.window_text() or "")[:150],
                                "enabled": child.is_enabled(),
                                "rect": [crect.left, crect.top, crect.right, crect.bottom],
                                "rel_rect": [
                                    crect.left - rect.left,
                                    crect.top - rect.top,
                                    crect.right - rect.left,
                                    crect.bottom - rect.top,
                                ],
                            }
                        )
                    except Exception:
                        continue
            results.append(info)
        except Exception as exc:
            results.append({"error": str(exc)})
    return results


def main():
    print("=" * 60)
    print("  INSPEKTOR UI SISKEUDES (MODE BACA SAJA - AMAN)")
    print("=" * 60)
    print(f"Status Admin script ini : {'YA (Administrator)' if is_admin() else 'TIDAK (User biasa)'}")

    pids = get_siskeudes_pids()
    print(f"Proses SimKeuDesa ditemukan: {pids}")
    if not pids:
        print("\n[!] SimKeuDesaV21.exe tidak ditemukan sedang berjalan.")
        print("    Buka Siskeudes dulu sampai ke form target, lalu jalankan ulang file ini.")
        sys.exit(1)

    print("\nMembaca struktur kontrol Win32 dan UIA...")
    win32_data = inspect_win32(pids)
    uia_data = inspect_uia(pids)

    base_dir = Path(__file__).parent
    out_json = base_dir / "ui_snapshot.json"
    out_png = base_dir / "siskeudes_form.png"

    # Capture screenshot of the active/enabled visible Siskeudes form window (preferring modal dialogs over TFormUtama)
    visible_wins = [
        w for w in win32_data
        if isinstance(w, dict) and w.get("visible") and (w["rect"][2] - w["rect"][0]) > 200
    ]
    capture_status = "SKIPPED (tidak ada jendela Siskeudes yang tampil)"
    if visible_wins:
        enabled_non_main = [w for w in visible_wins if w.get("enabled") and w.get("class") != "TFormUtama"]
        enabled_any = [w for w in visible_wins if w.get("enabled")]
        if enabled_non_main:
            target_win = max(enabled_non_main, key=lambda w: (w["rect"][2] - w["rect"][0]) * (w["rect"][3] - w["rect"][1]))
        elif enabled_any:
            target_win = max(enabled_any, key=lambda w: (w["rect"][2] - w["rect"][0]) * (w["rect"][3] - w["rect"][1]))
        else:
            target_win = max(visible_wins, key=lambda w: (w["rect"][2] - w["rect"][0]) * (w["rect"][3] - w["rect"][1]))
        capture_status = capture_window_png(target_win["handle"], tuple(target_win["rect"]), out_png)
        print(f"Screenshot form aktif ({target_win['class']} - {target_win['title']}) -> {capture_status}")

    payload = {
        "captured_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "inspector_is_admin": is_admin(),
        "pids": pids,
        "screenshot_status": capture_status,
        "win32": win32_data,
        "uia": uia_data,
    }
    out_json.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")

    print(f"\nHasil disimpan ke:\n  - {out_json}")
    if out_png.exists():
        print(f"  - {out_png}")

    total_win32_children = sum(len(w.get("children", [])) for w in win32_data if isinstance(w, dict))
    total_uia_children = sum(len(w.get("children", [])) for w in uia_data if isinstance(w, dict))
    print(f"\nRingkasan:")
    print(f"  Jendela Win32 : {len(win32_data)} (total {total_win32_children} elemen terlihat)")
    print(f"  Jendela UIA   : {len(uia_data)} (total {total_uia_children} elemen terlihat)")

    if len(win32_data) == 0 or (total_win32_children == 0 and total_uia_children == 0):
        print("\n[PERINGATAN] Elemen UI belum terbaca.")
        print("Kemungkinan Siskeudes berjalan sebagai Administrator atau sedang di-minimize.")
        print("Coba: tampilkan jendela Siskeudes, lalu klik kanan 1_INSPEKSI_FORM.bat -> Run as administrator.")
    else:
        print("\n[SUKSES] Struktur UI berhasil dipetakan! Silakan kembali ke chat dan balas 'sudah jalan bang'.")


if __name__ == "__main__":
    main()
