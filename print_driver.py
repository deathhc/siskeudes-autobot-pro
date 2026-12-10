"""
Win32 UI Automation Driver for Auto-Printing Kuitansi (Bukti Pengeluaran) in Siskeudes 2026 v2.09.

Exact pipeline mapped directly from Siskeudes v2.09:
  1. TFormMenuSPP ('.:: SPP Pelaksana Kegiatan') -> Tab ':: Bukti Pengeluaran ::'
     - Reads current row metadata from data-bound TDBEdit/TDBMemo (No Bukti, Nama, Nilai, Uraian)
     - Clicks '&Cetak' (TBitBtn)
  2. Confirmation dialog '#32770' ('Konfirmasi': 'Mau mencetak Bukti Pengeluaran ini..?')
     - Clicks '&Yes' (Button, control_id=6)
  3. ReportBuilder Preview 'TppPrintPreview' ('Print Preview')
     - Clicks Printer icon on 'TppToolbar' (left + 14px, center_y)
  4. ReportBuilder Print Dialog 'TppPrintDialog' ('Print')
     - Reads selected printer name (e.g. 'EPSON L3250 Series')
     - Sets Copies if > 1
     - Dry-run: clicks 'Cancel' (no paper printed); Real mode: clicks 'OK'
     - Waits until print dialog & any ReportBuilder spooling progress close (TppPrintPreview enabled again)
  5. Closes 'TppPrintPreview' via 'Close' on 'TppToolbar' (right - 22px, center_y) and waits for TFormMenuSPP enabled
  6. Moves TDBGrid down 1 row (focuses grid without changing selection, sends {DOWN}), verifies No Bukti changed.
     When No Bukti no longer changes, end of SPP receipt list is reached -> stops cleanly!
"""

from __future__ import annotations

import ctypes
import threading
import time
from dataclasses import dataclass
from typing import Callable

from pywinauto import Desktop, keyboard, mouse

user32 = ctypes.windll.user32

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        user32.SetProcessDPIAware()
    except Exception:
        pass

VK_ESCAPE = 0x1B
WM_CLOSE = 0x0010


class PrintBotStoppedError(Exception):
    """Raised when user triggers STOP or presses ESC."""


class PrintNotReadyError(Exception):
    """Raised when Siskeudes form or expected window is not ready."""


@dataclass
class ReceiptInfo:
    no_bukti: str
    tanggal: str
    uraian: str
    nilai: str
    penerima: str
    no_rek: str


@dataclass
class PrintRowResult:
    status: str  # TERCETAK | SIMULASI | DILEWATI | ERROR
    receipt: ReceiptInfo
    printer_name: str = ""
    catatan: str = ""


@dataclass
class PrintFormControls:
    window: object
    pid: int
    main_group: object
    grid: object
    btn_cetak: object
    btn_tambah: object | None
    ed_no_bukti: object
    ed_tgl_bukti: object
    memo_uraian: object
    ed_nilai: object
    ed_nama: object
    ed_no_rek: object


def is_esc_pressed() -> bool:
    return bool(user32.GetAsyncKeyState(VK_ESCAPE) & 0x8000)


def _get_parent_hwnd(hwnd: int) -> int:
    return user32.GetParent(hwnd)


class SiskeudesPrintDriver:
    """Drives Siskeudes 2026 ':: Bukti Pengeluaran ::' batch receipt printing safely."""

    def __init__(
        self,
        stop_event: threading.Event | None = None,
        pause_event: threading.Event | None = None,
        log_cb: Callable[[str], None] | None = None,
        server_timeout: float = 25.0,
    ):
        self.stop_event = stop_event or threading.Event()
        self.pause_event = pause_event or threading.Event()
        self.log_cb = log_cb or (lambda msg: None)
        self.server_timeout = server_timeout
        self.controls: PrintFormControls | None = None

    def log(self, msg: str) -> None:
        self.log_cb(msg)

    def _guard(self) -> None:
        if self.stop_event.is_set() or is_esc_pressed():
            self.stop_event.set()
            raise PrintBotStoppedError("Dihentikan oleh pengguna (STOP / tombol ESC).")
        while self.pause_event.is_set():
            if self.stop_event.is_set() or is_esc_pressed():
                self.stop_event.set()
                raise PrintBotStoppedError("Dihentikan oleh pengguna saat Pause.")
            time.sleep(0.1)

    def _sleep(self, seconds: float) -> None:
        end = time.monotonic() + seconds
        while time.monotonic() < end:
            self._guard()
            time.sleep(min(0.05, max(0.0, end - time.monotonic())))

    @staticmethod
    def _safe_visible(ctrl) -> bool:
        try:
            return bool(ctrl.is_visible())
        except Exception:
            return False

    def _find_window_by_class(self, class_name: str, pid: int | None = None, must_be_enabled: bool = False):
        desktop = Desktop(backend="win32")
        for w in desktop.windows():
            try:
                if not w.is_visible():
                    continue
                if pid is not None and w.process_id() != pid:
                    continue
                if w.class_name() != class_name:
                    continue
                if must_be_enabled and not w.is_enabled():
                    continue
                return w
            except Exception:
                continue
        return None

    def _find_confirm_dialog(self, pid: int):
        """Find '#32770' Konfirmasi dialog ('Mau mencetak Bukti Pengeluaran ini..?')."""
        desktop = Desktop(backend="win32")
        for w in desktop.windows():
            try:
                if w.process_id() != pid or not w.is_visible():
                    continue
                if w.class_name() == "#32770":
                    title = (w.window_text() or "").strip().lower()
                    if "konfirmasi" in title or "confirm" in title:
                        return w
                    # Also match by body text just in case
                    for ch in w.descendants():
                        try:
                            if "mencetak" in (ch.window_text() or "").lower():
                                return w
                        except Exception:
                            continue
            except Exception:
                continue
        return None

    def connect(self) -> PrintFormControls:
        win = self._find_window_by_class("TFormMenuSPP")
        if win is None:
            raise PrintNotReadyError(
                "Jendela '.:: SPP Pelaksana Kegiatan' (TFormMenuSPP) tidak ditemukan. "
                "Buka Siskeudes -> SPP Kegiatan -> SPP Definitif -> tab Bukti Pengeluaran."
            )

        pid = win.process_id()
        descendants = [c for c in win.descendants() if self._safe_visible(c)]

        bukti_tab = None
        for c in descendants:
            if c.class_name() == "TTabSheet" and "bukti pengeluaran" in (c.window_text() or "").lower():
                bukti_tab = c
                break
        if bukti_tab is None:
            raise PrintNotReadyError("Tab ':: Bukti Pengeluaran ::' tidak aktif. Klik tab Bukti Pengeluaran dulu.")

        main_gb = None
        for c in descendants:
            if c.class_name() == "TGroupBox" and _get_parent_hwnd(c.handle) == bukti_tab.handle:
                main_gb = c
                break
        if main_gb is None:
            raise PrintNotReadyError("Container utama tab Bukti Pengeluaran tidak ditemukan.")

        main_children = [c for c in descendants if _get_parent_hwnd(c.handle) == main_gb.handle]

        buttons: dict[str, object] = {}
        grid = None
        penerima_gb = None
        for c in main_children:
            cls = c.class_name()
            if cls == "TBitBtn":
                cap = (c.window_text() or "").replace("&", "").strip().lower()
                if cap:
                    buttons[cap] = c
            elif cls == "TDBGrid":
                grid = c
            elif cls == "TGroupBox" and "penerima" in (c.window_text() or "").lower():
                penerima_gb = c

        if "cetak" not in buttons:
            raise PrintNotReadyError("Tombol 'Cetak' tidak ditemukan pada tab Bukti Pengeluaran.")
        if grid is None:
            raise PrintNotReadyError("Tabel daftar kuitansi (TDBGrid) tidak ditemukan.")
        if penerima_gb is None:
            raise PrintNotReadyError("Kotak grup 'Penerima' tidak ditemukan.")

        penerima_edits = [
            c for c in descendants
            if _get_parent_hwnd(c.handle) == penerima_gb.handle and c.class_name() == "TDBEdit"
        ]
        penerima_edits.sort(key=lambda c: c.rectangle().top)
        if len(penerima_edits) < 4:
            raise PrintNotReadyError("Kolom grup Penerima tidak lengkap.")

        penerima_left = penerima_gb.rectangle().left
        left_edits = [
            c for c in main_children
            if c.class_name() == "TDBEdit" and c.rectangle().left < penerima_left
        ]
        left_edits.sort(key=lambda c: c.rectangle().top)
        if len(left_edits) < 3:
            raise PrintNotReadyError("Kolom kiri (No Bukti / Tgl Bukti / Nilai) tidak lengkap.")

        left_memos = [
            c for c in main_children
            if c.class_name() == "TDBMemo" and c.rectangle().left < penerima_left
        ]
        if not left_memos:
            raise PrintNotReadyError("Kolom Uraian tidak ditemukan.")

        self.controls = PrintFormControls(
            window=win,
            pid=pid,
            main_group=main_gb,
            grid=grid,
            btn_cetak=buttons["cetak"],
            btn_tambah=buttons.get("tambah"),
            ed_no_bukti=left_edits[0],
            ed_tgl_bukti=left_edits[1],
            memo_uraian=left_memos[0],
            ed_nilai=left_edits[-1],
            ed_nama=penerima_edits[0],
            ed_no_rek=penerima_edits[3],
        )
        return self.controls

    def read_current_receipt(self) -> ReceiptInfo:
        ctrl = self.controls or self.connect()
        return ReceiptInfo(
            no_bukti=(ctrl.ed_no_bukti.window_text() or "").strip(),
            tanggal=(ctrl.ed_tgl_bukti.window_text() or "").strip(),
            uraian=(ctrl.memo_uraian.window_text() or "").replace("\r\n", " ").strip(),
            nilai=(ctrl.ed_nilai.window_text() or "").strip(),
            penerima=(ctrl.ed_nama.window_text() or "").strip(),
            no_rek=(ctrl.ed_no_rek.window_text() or "").strip(),
        )

    def preflight_check(self) -> tuple[bool, str, ReceiptInfo | None]:
        try:
            ctrl = self.connect()
        except PrintNotReadyError as exc:
            return False, str(exc), None
        except Exception as exc:
            return False, f"Gagal terhubung ke Siskeudes: {exc}", None

        if self._find_window_by_class("TppPrintDialog", pid=ctrl.pid) is not None:
            return False, "Dialog Print masih terbuka. Tutup dulu dialog Print & Print Preview di Siskeudes.", None
        if self._find_window_by_class("TppPrintPreview", pid=ctrl.pid) is not None:
            return False, "Jendela Print Preview masih terbuka. Klik 'Close' pada Print Preview dulu.", None
        if self._find_confirm_dialog(ctrl.pid) is not None:
            return False, "Dialog Konfirmasi cetak masih terbuka. Klik 'No' dulu sebelum mulai.", None

        if not ctrl.window.is_enabled():
            return False, "Jendela SPP Pelaksana Kegiatan sedang tertutup pop-up lain. Tutup pop-up dulu.", None
        if not ctrl.btn_cetak.is_enabled():
            if ctrl.btn_tambah is not None and not ctrl.btn_tambah.is_enabled():
                return False, "Form Bukti Pengeluaran sedang dalam mode edit/tambah. Klik Simpan/Batal dulu.", None
            return False, "Tombol 'Cetak' sedang tidak aktif (pastikan ada kuitansi yang terpilih di tabel).", None

        info = self.read_current_receipt()
        if not info.no_bukti:
            return False, "Belum ada baris kuitansi yang terpilih (kolom No Bukti kosong).", None

        return (
            True,
            f"SIAP! Terhubung ke Bukti Pengeluaran — Baris aktif: {info.no_bukti} ({info.penerima}, Rp {info.nilai})",
            info,
        )

    def _bring_to_front(self, win) -> None:
        try:
            win.set_focus()
        except Exception:
            try:
                user32.SetForegroundWindow(win.handle)
            except Exception:
                pass
        self._sleep(0.15)

    def _click_xy(self, x: int, y: int) -> None:
        self._guard()
        mouse.move(coords=(int(x), int(y)))
        self._sleep(0.06)
        mouse.press(button="left", coords=(int(x), int(y)))
        self._sleep(0.07)
        mouse.release(button="left", coords=(int(x), int(y)))

    def _human_click_control(self, ctrl) -> tuple[int, int]:
        rect = ctrl.rectangle()
        cx = (rect.left + rect.right) // 2
        cy = (rect.top + rect.bottom) // 2
        self._click_xy(cx, cy)
        return cx, cy

    def _wait_until(self, predicate: Callable[[], bool], timeout: float, label: str) -> None:
        start = time.monotonic()
        deadline = start + timeout
        warned = False
        while time.monotonic() < deadline:
            self._guard()
            try:
                if predicate():
                    return
            except Exception:
                pass
            if not warned and (time.monotonic() - start) >= 3.5:
                warned = True
                self.log(f"   ... menunggu {label}...")
            time.sleep(0.08)
        raise TimeoutError(f"Waktu habis ({timeout:.0f} detik) menunggu: {label}")

    def _focus_grid_without_changing_row(self) -> None:
        """Focus TDBGrid cleanly so UP/DOWN arrow keys move rows without accidentally clicking a different row."""
        assert self.controls is not None
        self._bring_to_front(self.controls.window)
        try:
            self.controls.grid.set_focus()
        except Exception:
            # Fallback: click the non-data top-left corner header of TDBGrid (does not change active row)
            gr = self.controls.grid.rectangle()
            self._click_xy(gr.left + 8, gr.top + 8)
        self._sleep(0.10)

    def move_to_first_row(self, max_steps: int = 300) -> ReceiptInfo:
        """Scroll TDBGrid cleanly to Row #1 by trying Ctrl+Home and stepping UP until No Bukti stops changing."""
        self.connect()
        self._focus_grid_without_changing_row()

        keyboard.send_keys("^{HOME}", pause=0.02)
        self._sleep(0.15)
        prev = self.read_current_receipt().no_bukti
        for _ in range(max_steps):
            self._guard()
            keyboard.send_keys("^{PGUP}", pause=0.02)
            self._sleep(0.08)
            cur = self.read_current_receipt().no_bukti
            if cur == prev:
                keyboard.send_keys("{UP}", pause=0.02)
                self._sleep(0.08)
                cur2 = self.read_current_receipt().no_bukti
                if cur2 == cur:
                    break
                prev = cur2
            else:
                prev = cur

        return self.read_current_receipt()

    def move_to_next_row(self, prev_no_bukti: str) -> tuple[bool, ReceiptInfo]:
        """Move TDBGrid down 1 row. Returns (moved_to_new_row, new_receipt_info)."""
        assert self.controls is not None
        self._focus_grid_without_changing_row()

        for attempt in range(2):
            self._guard()
            keyboard.send_keys("{DOWN}", pause=0.02)
            self._sleep(0.22)
            info = self.read_current_receipt()
            if info.no_bukti and info.no_bukti != prev_no_bukti:
                return True, info
            if attempt == 0:
                # Re-focus grid once in case focus was still on Cetak button
                try:
                    self.controls.grid.set_focus()
                except Exception:
                    pass
                self._sleep(0.12)

        return False, self.read_current_receipt()

    def print_current_receipt(
        self,
        *,
        copies: int = 1,
        dry_run: bool = False,
    ) -> PrintRowResult:
        """Execute full print cycle for the currently selected Bukti Pengeluaran row."""
        ctrl = self.connect()
        info = self.read_current_receipt()
        if not info.no_bukti:
            return PrintRowResult(status="ERROR", receipt=info, catatan="No Bukti kosong.")

        self._bring_to_front(ctrl.window)

        # 1. Click '&Cetak'
        self._human_click_control(ctrl.btn_cetak)

        # 2. Wait for 'Konfirmasi' dialog -> click '&Yes'
        confirm_holder: list[object] = []

        def _confirm_ready() -> bool:
            dlg = self._find_confirm_dialog(ctrl.pid)
            if dlg is not None:
                confirm_holder.append(dlg)
                return True
            return False

        self._wait_until(_confirm_ready, timeout=self.server_timeout, label="kotak Konfirmasi cetak")
        confirm_dlg = confirm_holder[-1]
        self._sleep(0.12)

        yes_btn = None
        for ch in confirm_dlg.descendants():
            try:
                if ch.is_visible() and ch.class_name() == "Button":
                    cap = (ch.window_text() or "").replace("&", "").strip().lower()
                    if cap == "yes" or ch.control_id() == 6:
                        yes_btn = ch
                        break
            except Exception:
                continue
        if yes_btn is None:
            raise PrintNotReadyError("Tombol 'Yes' pada kotak Konfirmasi cetak tidak ditemukan.")

        self._human_click_control(yes_btn)
        self._wait_until(
            lambda: self._find_confirm_dialog(ctrl.pid) is None,
            timeout=10.0,
            label="kotak Konfirmasi menutup",
        )

        # 3. Wait for ReportBuilder 'TppPrintPreview'
        preview_holder: list[object] = []

        def _preview_ready() -> bool:
            w = self._find_window_by_class("TppPrintPreview", pid=ctrl.pid, must_be_enabled=True)
            if w is not None:
                preview_holder.append(w)
                return True
            return False

        self._wait_until(_preview_ready, timeout=self.server_timeout, label="jendela Print Preview terbuka")
        preview_win = preview_holder[-1]
        self._sleep(0.40)  # Let ReportBuilder finish painting page 1

        toolbar = None
        for ch in preview_win.descendants():
            try:
                if ch.is_visible() and ch.class_name() == "TppToolbar":
                    toolbar = ch
                    break
            except Exception:
                continue
        if toolbar is None:
            raise PrintNotReadyError("Toolbar 'TppToolbar' pada jendela Print Preview tidak ditemukan.")

        # 4. Click Printer icon on TppToolbar (measured: left + 14px, center_y)
        self._bring_to_front(preview_win)
        tb_rect = toolbar.rectangle()
        printer_x = tb_rect.left + 14
        printer_y = (tb_rect.top + tb_rect.bottom) // 2
        self._click_xy(printer_x, printer_y)

        # 5. Wait for 'TppPrintDialog' ('Print')
        print_dlg_holder: list[object] = []

        def _print_dlg_ready() -> bool:
            w = self._find_window_by_class("TppPrintDialog", pid=ctrl.pid, must_be_enabled=True)
            if w is not None:
                print_dlg_holder.append(w)
                return True
            return False

        self._wait_until(_print_dlg_ready, timeout=self.server_timeout, label="dialog Print terbuka")
        print_dlg = print_dlg_holder[-1]
        self._sleep(0.20)

        # Locate printer combo, copies edit, OK, Cancel buttons
        printer_name = ""
        copies_edit = None
        btn_ok = None
        btn_cancel = None

        combos = []
        edits = []
        for ch in print_dlg.descendants():
            try:
                if not ch.is_visible():
                    continue
                cls = ch.class_name()
                txt = (ch.window_text() or "").strip()
                if cls == "TComboBox":
                    combos.append((ch.rectangle().top, txt, ch))
                elif cls == "TEdit":
                    edits.append((ch.rectangle().left, txt, ch))
                elif cls == "TButton":
                    low = txt.replace("&", "").lower()
                    if low == "ok" or low == "print":
                        btn_ok = ch
                    elif low == "cancel":
                        btn_cancel = ch
            except Exception:
                continue

        if combos:
            combos.sort(key=lambda item: item[0])
            printer_name = combos[0][1]

        # Copies TEdit is on the right side (rel_x ~399, default text '1'), while Pages TEdit is on the left (rel_x ~81)
        if edits:
            edits.sort(key=lambda item: item[0])
            copies_edit = edits[-1][2]

        if btn_ok is None or btn_cancel is None:
            raise PrintNotReadyError("Tombol OK / Cancel pada dialog Print tidak ditemukan.")

        # Set copies if > 1 (safe in both simulation check and real print)
        if copies > 1 and copies_edit is not None and not dry_run:
            self._human_click_control(copies_edit)
            self._sleep(0.08)
            keyboard.send_keys(f"^a{{BACKSPACE}}{copies}", pause=0.02)
            self._sleep(0.12)

        # 6. Click Cancel (Simulation) OR OK (Real Print)
        if dry_run:
            self.log(f"   [SIMULASI] Dialog Print terbuka (Printer: {printer_name or 'Default'}) -> klik Cancel (hemat kertas).")
            self._human_click_control(btn_cancel)
        else:
            self.log(f"   Kirim ke printer '{printer_name or 'Default'}' ({copies} rangkap) -> klik OK...")
            self._human_click_control(btn_ok)

        # Wait until TppPrintDialog closes AND TppPrintPreview becomes enabled again (spooling finished)
        self._wait_until(
            lambda: self._find_window_by_class("TppPrintDialog", pid=ctrl.pid) is None,
            timeout=self.server_timeout,
            label="dialog Print menutup",
        )
        self._wait_until(
            lambda: self._preview_ready_or_gone(ctrl.pid),
            timeout=self.server_timeout,
            label="proses pengiriman cetak ke printer selesai",
        )
        self._sleep(0.25)

        # 7. Close 'TppPrintPreview' if still open
        preview_now = self._find_window_by_class("TppPrintPreview", pid=ctrl.pid)
        if preview_now is not None:
            tb_now = None
            for ch in preview_now.descendants():
                try:
                    if ch.is_visible() and ch.class_name() == "TppToolbar":
                        tb_now = ch
                        break
                except Exception:
                    continue

            self._bring_to_front(preview_now)
            if tb_now is not None:
                r = tb_now.rectangle()
                # Measured exact offset: Close button center is right - 22px, center_y
                self._click_xy(r.right - 22, (r.top + r.bottom) // 2)
                self._sleep(0.5)
                if self._find_window_by_class("TppPrintPreview", pid=ctrl.pid) is not None:
                    user32.PostMessageW(preview_now.handle, WM_CLOSE, 0, 0)
            else:
                user32.PostMessageW(preview_now.handle, WM_CLOSE, 0, 0)

            self._wait_until(
                lambda: self._find_window_by_class("TppPrintPreview", pid=ctrl.pid) is None,
                timeout=15.0,
                label="jendela Print Preview menutup",
            )

        # Wait until TFormMenuSPP is enabled again
        self._wait_until(
            lambda: ctrl.window.is_enabled() and ctrl.btn_cetak.is_enabled(),
            timeout=15.0,
            label="kembali ke form Bukti Pengeluaran",
        )
        self._sleep(0.20)

        if dry_run:
            return PrintRowResult(
                status="SIMULASI",
                receipt=info,
                printer_name=printer_name,
                catatan=f"Simulasi sukses (Printer terdeteksi: {printer_name or 'Default'}). Tidak mencetak kertas.",
            )

        return PrintRowResult(
            status="TERCETAK",
            receipt=info,
            printer_name=printer_name,
            catatan=f"Dikirim ke {printer_name or 'Printer Default'} ({copies}x) pada {time.strftime('%H:%M:%S')}",
        )

    def _preview_ready_or_gone(self, pid: int) -> bool:
        w = self._find_window_by_class("TppPrintPreview", pid=pid)
        if w is None:
            return True
        try:
            return bool(w.is_enabled())
        except Exception:
            return False
