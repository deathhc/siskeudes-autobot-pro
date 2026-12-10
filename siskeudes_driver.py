"""
Win32 UI Automation Driver for Siskeudes 2026 v2.09
Target Form: .:: SPP Pelaksana Kegiatan (TFormMenuSPP) -> Tab ':: Bukti Pengeluaran ::'

Key safety guarantees:
- Zero hardcoded Win32 handles or absolute screen coordinates.
- Waits on real Siskeudes button state transitions (Tambah <-> Simpan) to tolerate VPN / SQL Server latency.
- Uses real focus + keyboard input / clipboard paste so Delphi VCL TDBEdit/TDBMemo DataLink.Modified triggers reliably.
- Reads back Nama & No.Rek Bank after picking from '...' lookup panel; NEVER saves a mismatched recipient!
- Monitors unexpected Siskeudes pop-up dialogs (TMessageForm / #32770) and global ESC emergency stop.
"""

from __future__ import annotations

import calendar
import ctypes
import datetime as dt
import re
import threading
import time
from dataclasses import dataclass
from typing import Callable

import pyperclip
from pywinauto import Desktop, keyboard, mouse

user32 = ctypes.windll.user32

# Make process DPI-aware so Win32 rects and mouse clicks match 1:1 on scaled displays
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        user32.SetProcessDPIAware()
    except Exception:
        pass

GWL_STYLE = -16
ES_READONLY = 0x0800
VK_ESCAPE = 0x1B
BM_CLICK = 0x00F5


class BotStoppedError(Exception):
    """Raised when user triggers emergency stop (STOP button or ESC key)."""


class SiskeudesPopupError(Exception):
    """Raised when Siskeudes displays an unexpected modal warning/error dialog."""


class SiskeudesNotReadyError(Exception):
    """Raised when the target Siskeudes form or controls are not ready."""


@dataclass
class SpeedProfile:
    name: str
    step_delay: float        # Delay between field actions
    search_delay: float      # Delay after typing in lookup search box
    after_enter_delay: float # Delay after pressing Enter / Find Next in lookup
    server_timeout: float    # Max seconds to wait for SQL Server / VPN on Tambah / Simpan / Lookup


SPEED_PROFILES: dict[str, SpeedProfile] = {
    "Cepat (Lokal / VPN Lancar)": SpeedProfile(
        name="Cepat",
        step_delay=0.12,
        search_delay=0.45,
        after_enter_delay=0.30,
        server_timeout=18.0,
    ),
    "Normal (Disarankan - Online)": SpeedProfile(
        name="Normal",
        step_delay=0.22,
        search_delay=0.65,
        after_enter_delay=0.45,
        server_timeout=25.0,
    ),
    "Lambat (VPN / Server Padat)": SpeedProfile(
        name="Lambat",
        step_delay=0.40,
        search_delay=1.00,
        after_enter_delay=0.70,
        server_timeout=40.0,
    ),
}


@dataclass
class RowExecutionResult:
    status: str           # SUKSES | SIMULASI | PENERIMA BELUM TERDAFTAR | ERROR
    no_bukti: str = ""
    nama_terpilih: str = ""
    rek_terpilih: str = ""
    catatan: str = ""


def normalize_name(text: str) -> str:
    """Normalize recipient name for robust case/whitespace-insensitive comparison."""
    cleaned = re.sub(r"\s+", " ", (text or "").strip().lower())
    return cleaned


def normalize_digits(text: str) -> str:
    """Extract only digits from an account number for comparison."""
    return re.sub(r"\D+", "", text or "")


def names_match(expected_name: str, actual_name: str, strict: bool = True) -> bool:
    """Check if Siskeudes-populated recipient name matches the Excel target."""
    exp = normalize_name(expected_name)
    act = normalize_name(actual_name)
    if not exp or not act:
        return False
    if exp == act:
        return True
    if not strict:
        exp_tokens = [t for t in exp.split(" ") if t]
        return all(tok in act for tok in exp_tokens)
    return False


def is_esc_pressed() -> bool:
    """Check if the ESC key is currently pressed (global hardware state)."""
    return bool(user32.GetAsyncKeyState(VK_ESCAPE) & 0x8000)


def _get_parent_hwnd(hwnd: int) -> int:
    return user32.GetParent(hwnd)


def _is_readonly_edit(hwnd: int) -> bool:
    style = user32.GetWindowLongW(hwnd, GWL_STYLE)
    return bool(style & ES_READONLY)


def _parse_id_currency(text: str) -> float | None:
    s = (text or "").strip()
    if not s:
        return None
    s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def calendar_cell_for_date(year: int, month: int, day: int) -> tuple[int, int]:
    """Return (row_1_to_6, col_0_to_6) in Sunday-first 7x7 Delphi TCalendar grid (row 0 is Sun..Sat header)."""
    weeks = calendar.Calendar(firstweekday=6).monthdayscalendar(year, month)
    for w_idx, week in enumerate(weeks):
        for c_idx, d in enumerate(week):
            if d == day:
                return w_idx + 1, c_idx
    raise ValueError(f"Tanggal tidak valid: {day:02d}/{month:02d}/{year}")


@dataclass
class BuktiFormControls:
    window: object
    pid: int
    main_group: object
    penerima_group: object
    btn_tambah: object
    btn_simpan: object
    btn_batal: object
    btn_kalender: object
    ed_no_bukti: object
    ed_tgl_bukti: object
    memo_uraian: object
    ed_nilai: object
    ed_nama: object
    ed_alamat: object
    ed_kode_bank: object
    ed_no_rek: object
    ed_nama_bank: object
    ed_npwp: object


class SiskeudesDriver:
    """Controls Siskeudes 2026 ':: Bukti Pengeluaran ::' form safely."""

    def __init__(
        self,
        stop_event: threading.Event | None = None,
        pause_event: threading.Event | None = None,
        log_cb: Callable[[str], None] | None = None,
        speed: SpeedProfile | None = None,
    ):
        self.stop_event = stop_event or threading.Event()
        self.pause_event = pause_event or threading.Event()
        self.log_cb = log_cb or (lambda msg: None)
        self.speed = speed or SPEED_PROFILES["Normal (Disarankan - Online)"]
        self.controls: BuktiFormControls | None = None

    def log(self, msg: str) -> None:
        self.log_cb(msg)

    def _guard(self) -> None:
        """Check stop / ESC / pause state before every step."""
        if self.stop_event.is_set() or is_esc_pressed():
            self.stop_event.set()
            raise BotStoppedError("Dihentikan oleh pengguna (STOP / tombol ESC).")
        while self.pause_event.is_set():
            if self.stop_event.is_set() or is_esc_pressed():
                self.stop_event.set()
                raise BotStoppedError("Dihentikan oleh pengguna saat Pause.")
            time.sleep(0.1)

    def _sleep(self, seconds: float) -> None:
        end = time.monotonic() + seconds
        while time.monotonic() < end:
            self._guard()
            time.sleep(min(0.05, max(0.0, end - time.monotonic())))

    def _find_spp_window(self):
        desktop = Desktop(backend="win32")
        for w in desktop.windows():
            try:
                if w.is_visible() and w.class_name() == "TFormMenuSPP":
                    return w
            except Exception:
                continue
        return None

    def detect_unexpected_dialog(self, pid: int, spp_handle: int) -> tuple[str, str] | None:
        """Return (title, body_text) if Siskeudes popped up a warning/error dialog."""
        desktop = Desktop(backend="win32")
        for w in desktop.windows():
            try:
                if w.process_id() != pid or not w.is_visible():
                    continue
                if w.handle == spp_handle:
                    continue
                cls = w.class_name()
                if cls in ("TFormUtama", "TApplication", "TPUtilWindow", "IME", "MSCTFIME UI"):
                    continue
                # Skip tiny invisible/helper windows
                rect = w.rectangle()
                if rect.width() < 80 or rect.height() < 50:
                    continue
                title = (w.window_text() or "").strip()
                parts = []
                for ch in w.descendants():
                    try:
                        if ch.is_visible():
                            t = (ch.window_text() or "").strip()
                            if t and t not in parts and t != title:
                                parts.append(t)
                    except Exception:
                        continue
                body = " | ".join(parts[:8])
                return title or cls, body
            except Exception:
                continue
        return None

    def connect(self) -> BuktiFormControls:
        """Locate TFormMenuSPP and structurally resolve all controls of ':: Bukti Pengeluaran ::'."""
        win = self._find_spp_window()
        if win is None:
            raise SiskeudesNotReadyError(
                "Jendela '.:: SPP Pelaksana Kegiatan' (TFormMenuSPP) tidak ditemukan. "
                "Buka Siskeudes -> Data Entri -> Penatausahaan -> SPP Kegiatan -> SPP Definitif -> Bukti Pengeluaran."
            )

        pid = win.process_id()
        descendants = [c for c in win.descendants() if self._safe_visible(c)]

        # 1. Find active tab ':: Bukti Pengeluaran ::'
        bukti_tab = None
        for c in descendants:
            if c.class_name() == "TTabSheet" and "bukti pengeluaran" in (c.window_text() or "").lower():
                bukti_tab = c
                break
        if bukti_tab is None:
            raise SiskeudesNotReadyError(
                "Tab ':: Bukti Pengeluaran ::' tidak aktif/terlihat. "
                "Klik dulu tab 'Bukti Pengeluaran' di jendela SPP Pelaksana Kegiatan."
            )

        # 2. Main TGroupBox directly inside bukti_tab
        main_gb = None
        for c in descendants:
            if c.class_name() == "TGroupBox" and _get_parent_hwnd(c.handle) == bukti_tab.handle:
                main_gb = c
                break
        if main_gb is None:
            raise SiskeudesNotReadyError("Container utama (TGroupBox) tab Bukti Pengeluaran tidak ditemukan.")

        # 3. Direct children of main_gb
        main_children = [c for c in descendants if _get_parent_hwnd(c.handle) == main_gb.handle]

        # 3a. Action buttons
        buttons: dict[str, object] = {}
        for c in main_children:
            if c.class_name() == "TBitBtn":
                cap = (c.window_text() or "").replace("&", "").strip().lower()
                if cap:
                    buttons[cap] = c

        for req_btn in ("tambah", "simpan", "batal"):
            if req_btn not in buttons:
                raise SiskeudesNotReadyError(f"Tombol '{req_btn.title()}' tidak ditemukan pada tab Bukti Pengeluaran.")

        # 3b. Penerima TGroupBox
        penerima_gb = None
        for c in main_children:
            if c.class_name() == "TGroupBox" and "penerima" in (c.window_text() or "").lower():
                penerima_gb = c
                break
        if penerima_gb is None:
            raise SiskeudesNotReadyError("Kotak grup 'Penerima' tidak ditemukan.")

        # 3c. 6 TDBEdit fields inside Penerima sorted top-to-bottom
        penerima_edits = [
            c for c in descendants
            if _get_parent_hwnd(c.handle) == penerima_gb.handle and c.class_name() == "TDBEdit"
        ]
        penerima_edits.sort(key=lambda c: c.rectangle().top)
        if len(penerima_edits) < 6:
            raise SiskeudesNotReadyError(
                f"Jumlah kolom di grup Penerima ({len(penerima_edits)}) kurang dari 6 (format Siskeudes berbeda)."
            )

        # 3d. Left-column controls inside main_gb (to the left of Penerima group)
        penerima_left = penerima_gb.rectangle().left
        left_edits = [
            c for c in main_children
            if c.class_name() == "TDBEdit" and c.rectangle().left < penerima_left
        ]
        left_edits.sort(key=lambda c: c.rectangle().top)
        if len(left_edits) < 3:
            raise SiskeudesNotReadyError(
                f"Kolom kiri (No Bukti / Tgl Bukti / Nilai) tidak lengkap (ditemukan {len(left_edits)})."
            )

        left_memos = [
            c for c in main_children
            if c.class_name() == "TDBMemo" and c.rectangle().left < penerima_left
        ]
        if not left_memos:
            raise SiskeudesNotReadyError("Kolom 'Uraian' (TDBMemo) tidak ditemukan.")

        # 3e. Calendar TBitBtn directly to the right of Tgl Bukti (left half, blank caption)
        tgl_rect = left_edits[1].rectangle()
        cal_btns = [
            c for c in main_children
            if c.class_name() == "TBitBtn"
            and not (c.window_text() or "").strip()
            and c.rectangle().left < penerima_left
            and abs(c.rectangle().top - tgl_rect.top) <= 15
        ]
        if not cal_btns:
            raise SiskeudesNotReadyError("Tombol ikon Kalender di sebelah Tgl Bukti tidak ditemukan.")

        self.controls = BuktiFormControls(
            window=win,
            pid=pid,
            main_group=main_gb,
            penerima_group=penerima_gb,
            btn_tambah=buttons["tambah"],
            btn_simpan=buttons["simpan"],
            btn_batal=buttons["batal"],
            btn_kalender=cal_btns[0],
            ed_no_bukti=left_edits[0],
            ed_tgl_bukti=left_edits[1],
            memo_uraian=left_memos[0],
            ed_nilai=left_edits[-1],
            ed_nama=penerima_edits[0],
            ed_alamat=penerima_edits[1],
            ed_kode_bank=penerima_edits[2],
            ed_no_rek=penerima_edits[3],
            ed_nama_bank=penerima_edits[4],
            ed_npwp=penerima_edits[5],
        )
        return self.controls

    @staticmethod
    def _safe_visible(ctrl) -> bool:
        try:
            return bool(ctrl.is_visible())
        except Exception:
            return False

    def find_lookup_popup(self) -> tuple[object, object, object] | None:
        """
        Return (panel_ctrl, grid_ctrl, search_edit_ctrl) if the Penerima lookup TPanel is currently open.
        Otherwise return None.
        """
        assert self.controls is not None
        win = self.controls.window
        main_gb = self.controls.main_group

        search_edit = None
        grid = None
        for ch in win.descendants():
            try:
                if not ch.is_visible():
                    continue
                cls = ch.class_name()
                if cls == "TDBGridSearchPanelTextEditEh":
                    search_edit = ch
                elif cls == "TDBGridEh":
                    grid = ch
            except Exception:
                continue

        if search_edit is None or grid is None:
            return None

        # Walk up from grid to the TPanel direct child of main_gb
        panel = None
        for ch in win.descendants():
            try:
                if (
                    ch.is_visible()
                    and ch.class_name() == "TPanel"
                    and _get_parent_hwnd(ch.handle) == main_gb.handle
                ):
                    pr = ch.rectangle()
                    gr = grid.rectangle()
                    if pr.left <= gr.left and pr.top <= gr.top and pr.right >= gr.right and pr.bottom >= gr.bottom:
                        panel = ch
                        break
            except Exception:
                continue

        if panel is None:
            return None
        return panel, grid, search_edit

    def preflight_check(self) -> tuple[bool, str]:
        """Verify Siskeudes is open, connected, and ready to accept automated input."""
        try:
            ctrl = self.connect()
        except SiskeudesNotReadyError as exc:
            return False, str(exc)
        except Exception as exc:
            return False, f"Gagal membaca jendela Siskeudes: {exc}"

        dlg = self.detect_unexpected_dialog(ctrl.pid, ctrl.window.handle)
        if dlg:
            return False, f"Ada jendela pop-up terbuka di Siskeudes: [{dlg[0]}] {dlg[1]}. Tutup dulu sebelum mulai."

        popup = self.find_lookup_popup()
        if popup is not None:
            return False, "Panel pencarian nama penerima masih terbuka di Siskeudes. Klik 'Tutup' pada panel pencarian dulu."

        tambah_on = ctrl.btn_tambah.is_enabled()
        simpan_on = ctrl.btn_simpan.is_enabled()
        if not tambah_on and simpan_on:
            return (
                False,
                "Form Bukti Pengeluaran sedang dalam mode pengisian (tombol Simpan aktif, Tambah nonaktif). "
                "Klik 'Simpan' atau 'Batal' dulu di Siskeudes agar posisi form bersih sebelum bot mulai.",
            )
        if not tambah_on:
            return False, "Tombol 'Tambah' sedang tidak aktif. Pastikan Anda berada di SPP Definitif yang masih bisa diinput."

        return True, "SIAP! Terhubung ke '.:: SPP Pelaksana Kegiatan -> Bukti Pengeluaran' (tombol Tambah aktif)."

    def _bring_to_front(self) -> None:
        assert self.controls is not None
        try:
            self.controls.window.set_focus()
        except Exception:
            try:
                user32.SetForegroundWindow(self.controls.window.handle)
            except Exception:
                pass
        self._sleep(0.15)

    def _wait_until(self, predicate: Callable[[], bool], timeout: float, label: str, check_dialog: bool = True) -> None:
        assert self.controls is not None
        start = time.monotonic()
        deadline = start + timeout
        warned_slow = False
        while time.monotonic() < deadline:
            self._guard()
            if check_dialog:
                dlg = self.detect_unexpected_dialog(self.controls.pid, self.controls.window.handle)
                if dlg:
                    raise SiskeudesPopupError(f"Siskeudes menampilkan pesan: [{dlg[0]}] {dlg[1]}")
            try:
                if predicate():
                    return
            except Exception:
                pass
            if not warned_slow and (time.monotonic() - start) >= 3.5:
                warned_slow = True
                self.log(f"   ... menunggu respons Siskeudes ({label})...")
            time.sleep(0.08)
        raise TimeoutError(f"Waktu habis ({timeout:.0f} detik) menunggu: {label}")

    def _click_xy(self, x: int, y: int) -> None:
        self._guard()
        mouse.click(button="left", coords=(int(x), int(y)))

    def _human_click_control(self, ctrl) -> tuple[int, int]:
        """Move mouse to control center and perform deliberate press-hold-release click (reliable on Delphi TBitBtn)."""
        self._guard()
        rect = ctrl.rectangle()
        cx = (rect.left + rect.right) // 2
        cy = (rect.top + rect.bottom) // 2
        mouse.move(coords=(cx, cy))
        self._sleep(0.08)
        mouse.press(button="left", coords=(cx, cy))
        self._sleep(0.08)
        mouse.release(button="left", coords=(cx, cy))
        return cx, cy

    def _click_simpan_and_wait(self) -> None:
        """
        Click Simpan reliably with focus settle + automatic retry.
        Note: In Siskeudes v2.09, Simpan stays enabled even after saving; the true
        post-save signal is btn_tambah transitioning from disabled -> enabled.
        """
        assert self.controls is not None
        ctrl = self.controls

        # Give Delphi a brief beat after lookup TPanel closes and ensure main form is focused
        self._sleep(0.30)
        self._bring_to_front()

        cx, cy = self._human_click_control(ctrl.btn_simpan)
        self.log(f"   Klik Simpan di ({cx}, {cy})...")

        # Wait up to 2.5s for btn_tambah to become enabled again (commit complete)
        retry_deadline = time.monotonic() + 2.5
        while time.monotonic() < retry_deadline:
            self._guard()
            dlg = self.detect_unexpected_dialog(ctrl.pid, ctrl.window.handle)
            if dlg:
                raise SiskeudesPopupError(f"Siskeudes menampilkan pesan: [{dlg[0]}] {dlg[1]}")
            try:
                if ctrl.btn_tambah.is_enabled():
                    self._sleep(self.speed.step_delay)
                    return
            except Exception:
                pass
            time.sleep(0.08)

        # If btn_tambah is STILL disabled after 2.5s (no popup), retry click + BM_CLICK once
        try:
            still_editing = not ctrl.btn_tambah.is_enabled()
        except Exception:
            still_editing = False

        if still_editing:
            self.log("   [Retry Simpan] Tombol Tambah belum aktif — mencoba klik ulang + BM_CLICK...")
            self._bring_to_front()
            self._human_click_control(ctrl.btn_simpan)
            self._sleep(0.25)
            try:
                if not ctrl.btn_tambah.is_enabled():
                    user32.PostMessageW(ctrl.btn_simpan.handle, BM_CLICK, 0, 0)
            except Exception:
                pass

        # Wait for SQL Server commit (Tambah becomes enabled again)
        self._wait_until(
            lambda: ctrl.btn_tambah.is_enabled(),
            timeout=self.speed.server_timeout,
            label="server Siskeudes selesai menyimpan (tombol Tambah aktif kembali)",
        )
        self._sleep(self.speed.step_delay)

    def _focus_clear_and_paste(self, ctrl, text: str) -> None:
        self._guard()
        ctrl.click_input()
        self._sleep(0.08)
        keyboard.send_keys("^a{BACKSPACE}", pause=0.02)
        self._sleep(0.06)
        pyperclip.copy(text)
        keyboard.send_keys("^v", pause=0.02)
        self._sleep(self.speed.step_delay)

    def _focus_clear_and_type(self, ctrl, text: str, press_tab: bool = True) -> None:
        self._guard()
        ctrl.click_input()
        self._sleep(0.08)
        keyboard.send_keys("^a{BACKSPACE}", pause=0.02)
        self._sleep(0.06)
        keyboard.send_keys(text, with_spaces=True, pause=0.02)
        if press_tab:
            self._sleep(0.06)
            keyboard.send_keys("{TAB}", pause=0.02)
        self._sleep(self.speed.step_delay)

    def _find_calendar_window(self):
        assert self.controls is not None
        desktop = Desktop(backend="win32")
        for w in desktop.windows():
            try:
                if w.process_id() == self.controls.pid and w.is_visible() and w.class_name() == "TFormKalender":
                    return w
            except Exception:
                continue
        return None

    def _open_calendar(self):
        assert self.controls is not None
        self.controls.btn_kalender.click_input()
        holder: list[object] = []

        def _ready() -> bool:
            w = self._find_calendar_window()
            if w is not None:
                holder.append(w)
                return True
            return False

        self._wait_until(_ready, timeout=self.speed.server_timeout, label="jendela Kalender (TFormKalender)", check_dialog=False)
        self._sleep(0.12)
        return holder[-1]

    def _click_calendar_pilih(self, cal_win) -> None:
        pilih_btn = None
        for ch in cal_win.descendants():
            try:
                if ch.is_visible() and ch.class_name() == "TButton":
                    cap = (ch.window_text() or "").replace("&", "").strip().lower()
                    if cap == "pilih":
                        pilih_btn = ch
                        break
            except Exception:
                continue
        if pilih_btn is None:
            raise SiskeudesNotReadyError("Tombol 'Pilih' pada jendela Kalender tidak ditemukan.")
        pilih_btn.click_input()
        self._wait_until(
            lambda: self._find_calendar_window() is None,
            timeout=self.speed.server_timeout,
            label="jendela Kalender menutup",
            check_dialog=False,
        )
        self._sleep(self.speed.step_delay)

    def _pick_date_via_calendar(self, target_ddmmyyyy: str) -> tuple[bool, str]:
        """
        Set Tgl Bukti using Siskeudes's native TFormKalender popup (avoids Delphi EditMask errors).
        Fast path: if Kalender already defaults to target date (e.g. today), takes just 2 clicks.
        If target date differs, navigates exact Year/Month arrows and clicks the exact TCalendar day cell.
        """
        assert self.controls is not None
        target_dt = dt.datetime.strptime(target_ddmmyyyy, "%d/%m/%Y").date()

        # Pass 1: click calendar icon -> click Pilih directly (handles default/same-day date in 2 clicks)
        cal_win = self._open_calendar()
        self._click_calendar_pilih(cal_win)
        actual_tgl = (self.controls.ed_tgl_bukti.window_text() or "").strip()
        if actual_tgl == target_ddmmyyyy:
            return True, actual_tgl

        # Pass 2: navigate exact delta from actual_tgl -> target_dt
        try:
            current_dt = dt.datetime.strptime(actual_tgl, "%d/%m/%Y").date()
        except ValueError:
            current_dt = dt.date.today()

        cal_win = self._open_calendar()
        arrows = []
        cal_grid = None
        for ch in cal_win.descendants():
            try:
                if not ch.is_visible():
                    continue
                cls = ch.class_name()
                if cls == "TBitBtn":
                    arrows.append(ch)
                elif cls == "TCalendar":
                    cal_grid = ch
            except Exception:
                continue

        arrows.sort(key=lambda c: c.rectangle().left)
        if len(arrows) < 4 or cal_grid is None:
            self._click_calendar_pilih(cal_win)
            return False, (self.controls.ed_tgl_bukti.window_text() or "").strip()

        prev_month, next_month, prev_year, next_year = arrows[0], arrows[1], arrows[2], arrows[3]

        year_diff = target_dt.year - current_dt.year
        for _ in range(abs(year_diff)):
            (next_year if year_diff > 0 else prev_year).click_input()
            self._sleep(0.08)

        month_diff = target_dt.month - current_dt.month
        for _ in range(abs(month_diff)):
            (next_month if month_diff > 0 else prev_month).click_input()
            self._sleep(0.08)

        row_idx, col_idx = calendar_cell_for_date(target_dt.year, target_dt.month, target_dt.day)
        cr = cal_grid.rectangle()
        cell_w = cr.width() / 7.0
        cell_h = cr.height() / 7.0
        cx = cr.left + int((col_idx + 0.5) * cell_w)
        cy = cr.top + int((row_idx + 0.5) * cell_h)
        self._click_xy(cx, cy)
        self._sleep(0.1)

        self._click_calendar_pilih(cal_win)
        actual_tgl = (self.controls.ed_tgl_bukti.window_text() or "").strip()
        return (actual_tgl == target_ddmmyyyy), actual_tgl

    def _open_penerima_lookup(self) -> tuple[object, object, object]:
        assert self.controls is not None
        kb_rect = self.controls.ed_kode_bank.rectangle()
        # Measured exact offset from screenshot: '...' center is 13px right of Kode Bank TDBEdit right edge
        dots_x = kb_rect.right + 13
        dots_y = (kb_rect.top + kb_rect.bottom) // 2
        self._click_xy(dots_x, dots_y)

        popup_holder: list[tuple[object, object, object]] = []

        def _ready() -> bool:
            found = self.find_lookup_popup()
            if found is not None:
                popup_holder.append(found)
                return True
            return False

        self._wait_until(_ready, timeout=self.speed.server_timeout, label="panel pencarian nama penerima ('...')")
        self._sleep(0.15)
        return popup_holder[-1]

    def _click_lookup_button(self, panel, which: str) -> None:
        """Click 'Pilih' or 'Tutup' TSpeedButton inside the lookup TPanel using exact measured proportions."""
        pr = panel.rectangle()
        w = max(1, pr.width())
        h = max(1, pr.height())
        if which == "pilih":
            x = pr.left + round(w * 282 / 405)
            y = pr.top + round(h * 180 / 211)
        else:
            x = pr.left + round(w * 343 / 405)
            y = pr.top + round(h * 180 / 211)
        self._click_xy(x, y)

    def _wait_lookup_closed(self) -> None:
        self._wait_until(
            lambda: self.find_lookup_popup() is None,
            timeout=self.speed.server_timeout,
            label="panel pencarian nama menutup",
        )
        self._sleep(self.speed.step_delay)

    def _select_penerima(
        self,
        target_name: str,
        target_rek: str = "",
        strict_name: bool = True,
        max_candidates: int = 30,
    ) -> tuple[bool, str, str, list[str]]:
        """
        Pick recipient using '...' lookup and verify the populated Nama & No.Rek Bank.
        Handles ambiguous/short names (e.g. 'YONO' when 'Adi Setyono', 'Pracoyono',
        'Sumariyono', 'Yuyono', 'Yono' all exist) by cycling forward with EhLib's
        Find Next (Down Arrow) icon until exact match or until all matches wrap around.
        Returns (matched, filled_name, filled_rek, seen_names).
        """
        assert self.controls is not None
        keyword = target_rek.strip() if target_rek.strip() else target_name.strip()

        def _is_match(filled_name: str, filled_rek: str) -> bool:
            if target_rek.strip():
                if normalize_digits(target_rek) and normalize_digits(target_rek) == normalize_digits(filled_rek):
                    return True
            return names_match(target_name, filled_name, strict=strict_name)

        seen_keys: set[tuple[str, str]] = set()
        seen_names: list[str] = []
        last_name, last_rek = "", ""

        for step in range(max_candidates):
            self._guard()
            panel, grid, search_edit = self._open_penerima_lookup()

            # Reset grid to row 1 deterministically before searching
            gr = grid.rectangle()
            self._click_xy(gr.left + 80, gr.top + 60)
            self._sleep(0.08)
            keyboard.send_keys("^{HOME}", pause=0.02)
            self._sleep(0.10)

            # Paste search keyword into TDBGridSearchPanelTextEditEh and confirm Match #1 with Enter
            self._focus_clear_and_paste(search_edit, keyword)
            self._sleep(self.speed.search_delay)
            keyboard.send_keys("{ENTER}", pause=0.02)
            self._sleep(0.18)

            # Advance 'step' times via Find Next (Down Arrow icon 38px right of search_edit)
            if step > 0:
                sr = search_edit.rectangle()
                down_x = sr.right + 38
                down_y = (sr.top + sr.bottom) // 2
                for _ in range(step):
                    self._click_xy(down_x, down_y)
                    self._sleep(0.14)
                self._sleep(0.15)

            self._click_lookup_button(panel, "pilih")
            self._wait_lookup_closed()

            last_name = (self.controls.ed_nama.window_text() or "").strip()
            last_rek = (self.controls.ed_no_rek.window_text() or "").strip()

            if _is_match(last_name, last_rek):
                if step > 0:
                    self.log(f"   [Ketemu di kandidat #{step + 1}] '{last_name}' (Rek: {last_rek})")
                return True, last_name, last_rek, seen_names

            candidate_key = (normalize_name(last_name), normalize_digits(last_rek))
            if candidate_key in seen_keys:
                self.log(
                    f"   [Selesai cek] Semua {len(seen_keys)} hasil pencarian untuk '{keyword}' sudah diperiksa, tidak ada yang cocok persis."
                )
                break

            seen_keys.add(candidate_key)
            if last_name and last_name not in seen_names:
                seen_names.append(last_name)

            self.log(
                f"   [Kandidat #{step + 1}] '{last_name}' (Rek: {last_rek}) bukan '{target_name}' -> cek hasil berikutnya..."
            )

        return False, last_name, last_rek, seen_names

    def _abort_current_draft(self) -> None:
        """Click Batal and wait until Tambah is enabled again."""
        assert self.controls is not None
        # Make sure lookup panel is closed first if somehow open
        popup = self.find_lookup_popup()
        if popup is not None:
            self._click_lookup_button(popup[0], "tutup")
            self._wait_lookup_closed()

        if self.controls.btn_batal.is_enabled():
            self.controls.btn_batal.click_input()
            self._wait_until(
                lambda: self.controls.btn_tambah.is_enabled(),
                timeout=self.speed.server_timeout,
                label="pembatalan baris (tombol Tambah aktif kembali)",
            )
            self._sleep(self.speed.step_delay)

    def input_single_row(
        self,
        *,
        tanggal: str,
        uraian: str,
        nilai_str: str,
        nilai_float: float,
        nama_penerima: str,
        no_rekening_opsional: str = "",
        strict_name: bool = True,
        on_missing_penerima: str = "skip",  # "skip" | "pause"
        dry_run: bool = False,
    ) -> RowExecutionResult:
        """Execute a complete Bukti Pengeluaran row entry with full verification."""
        ctrl = self.connect()
        self._bring_to_front()

        # 1. Click Tambah -> wait until Simpan becomes enabled
        if not ctrl.btn_tambah.is_enabled():
            raise SiskeudesNotReadyError("Tombol 'Tambah' tidak aktif sebelum mulai input baris.")
        ctrl.btn_tambah.click_input()
        self._wait_until(
            lambda: ctrl.btn_simpan.is_enabled() and not ctrl.btn_tambah.is_enabled(),
            timeout=self.speed.server_timeout,
            label="mode Tambah aktif (tombol Simpan menyala)",
        )
        self._sleep(self.speed.step_delay)

        no_bukti = (ctrl.ed_no_bukti.window_text() or "").strip()

        # 2. Pick Tgl Bukti via native TFormKalender popup (immune to Delphi EditMask issues)
        tgl_ok, actual_tgl = self._pick_date_via_calendar(tanggal)
        if not tgl_ok:
            self._abort_current_draft()
            return RowExecutionResult(
                status="ERROR",
                no_bukti=no_bukti,
                catatan=f"Tanggal gagal dipilih lewat Kalender (target '{tanggal}', terbaca '{actual_tgl}').",
            )

        # 3. Fill Uraian
        self._focus_clear_and_paste(ctrl.memo_uraian, uraian)
        actual_uraian = re.sub(r"\r\n|\r", "\n", ctrl.memo_uraian.window_text() or "").strip()
        expected_uraian = re.sub(r"\r\n|\r", "\n", uraian or "").strip()
        if actual_uraian != expected_uraian:
            self._abort_current_draft()
            return RowExecutionResult(
                status="ERROR",
                no_bukti=no_bukti,
                catatan="Kolom Uraian tidak sesuai setelah ditempel. Baris dibatalkan demi keamanan.",
            )

        # 4. Fill Nilai
        self._focus_clear_and_type(ctrl.ed_nilai, nilai_str, press_tab=True)
        actual_nilai_txt = (ctrl.ed_nilai.window_text() or "").strip()
        actual_nilai_val = _parse_id_currency(actual_nilai_txt)
        if actual_nilai_val is None or abs(actual_nilai_val - round(nilai_float, 2)) > 0.01:
            self._abort_current_draft()
            return RowExecutionResult(
                status="ERROR",
                no_bukti=no_bukti,
                catatan=f"Nilai tidak cocok (target {nilai_float:,.2f}, terbaca '{actual_nilai_txt}'). Baris dibatalkan.",
            )

        # 5. Pick Penerima via '...' lookup & verify (cycles through multiple matches automatically)
        matched, filled_name, filled_rek, seen_names = self._select_penerima(
            target_name=nama_penerima,
            target_rek=no_rekening_opsional,
            strict_name=strict_name,
        )

        if not matched:
            seen_preview = ", ".join(seen_names[:6])
            if len(seen_names) > 6:
                seen_preview += f", ... (+{len(seen_names) - 6} lainnya)"
            if on_missing_penerima == "pause":
                return RowExecutionResult(
                    status="PENERIMA BELUM TERDAFTAR (PAUSED)",
                    no_bukti=no_bukti,
                    nama_terpilih=filled_name,
                    rek_terpilih=filled_rek,
                    catatan=(
                        f"Dicari '{nama_penerima}' tidak ketemu persis di Siskeudes "
                        f"(nama mirip yang dicek: {seen_preview or filled_name}). Bot berhenti TANPA Simpan."
                    ),
                )
            # Default safe behavior: abort row and mark in Excel
            self._abort_current_draft()
            return RowExecutionResult(
                status="PENERIMA BELUM TERDAFTAR",
                no_bukti="",
                nama_terpilih="",
                rek_terpilih="",
                catatan=(
                    f"Nama '{nama_penerima}'"
                    + (f" / Rek '{no_rekening_opsional}'" if no_rekening_opsional else "")
                    + f" tidak ditemukan persis di Siskeudes (dicek: {seen_preview or filled_name})."
                ),
            )

        # 6. Dry-run stop BEFORE Simpan
        if dry_run:
            return RowExecutionResult(
                status="SIMULASI",
                no_bukti=no_bukti,
                nama_terpilih=filled_name,
                rek_terpilih=filled_rek,
                catatan="Mode simulasi: semua kolom sudah terisi & cocok. Silakan cek layar Siskeudes lalu klik Simpan/Batal sendiri.",
            )

        # 7. Click Simpan & wait for SQL Server commit (Tambah becomes enabled again)
        self.log(f"   Menyimpan ke server ({filled_name} | Rek: {filled_rek})...")
        self._click_simpan_and_wait()

        return RowExecutionResult(
            status="SUKSES",
            no_bukti=no_bukti,
            nama_terpilih=filled_name,
            rek_terpilih=filled_rek,
            catatan=f"Tersimpan {time.strftime('%Y-%m-%d %H:%M:%S')}",
        )
