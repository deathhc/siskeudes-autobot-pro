"""
Siskeudes AutoBot Pro v2.0
Aplikasi desktop portabel Windows (.exe) pendamping operator desa:
  1. Auto-Input Bukti Pengeluaran (Kwitansi) dari Excel ke Siskeudes v2.09
  2. Auto-Cetak Kuitansi Beruntun dari SPP (termasuk Daftar Nominatif / SILTAP) ke Printer

Model Distribusi:
- 100% Gratis & Lokal (tanpa aktivasi lisensi, tanpa kirim data desa ke server mana pun).
- Popup dukungan donasi seikhlasnya (QR Saweria) tampil sopan pada versi publik.
- Edisi Pribadi Pemilik (app_pro_pribadi.py) mewarisi class ini tanpa tombol/popup donasi.

Designed to sit neatly on the left side of the screen (585x690+8+62),
clear of both TFormMenuSPP (x=598+) and ReportBuilder TppToolbar (y=23..50).
"""

from __future__ import annotations

import csv
import datetime as dt
import os
import re
import sys
import threading
import time
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Callable

import customtkinter as ctk
from PIL import Image

from app_updater import (
    APP_VERSION,
    APP_VERSION_NUM,
    DEFAULT_UPDATE_URL,
    RELEASES_PAGE_URL,
    UpdateCheckResult,
    UpdateSettings,
    apply_windows_self_update,
    check_for_update,
    download_update_exe,
    load_update_settings,
    save_update_settings,
)
from excel_template import (
    InputRow,
    check_excel_writable,
    create_template,
    format_nilai_for_siskeudes_typing,
    load_input_rows,
    update_row_result,
)
from print_driver import (
    PrintBotStoppedError,
    PrintNotReadyError,
    SiskeudesPrintDriver,
)
from siskeudes_driver import (
    SPEED_PROFILES,
    BotStoppedError,
    SiskeudesDriver,
    SiskeudesNotReadyError,
    SiskeudesPopupError,
)

APP_NAME = "Siskeudes AutoBot Pro"


def get_app_dir() -> Path:
    """Persistent directory next to the .exe (or script) for user Excel files & logs."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def get_resource_path(rel: str) -> Path:
    """Bundled read-only asset directory (works in PyInstaller _MEIPASS and dev mode)."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / rel


APP_DIR = get_app_dir()
LOG_DIR = APP_DIR / "logs"
DEFAULT_TEMPLATE_PATH = APP_DIR / "Template_Bukti_Pengeluaran_Siskeudes.xlsx"


def today_print_csv() -> Path:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    return LOG_DIR / f"riwayat_cetak_{time.strftime('%Y%m%d')}.csv"


def load_printed_today(csv_path: Path) -> set[str]:
    printed: set[str] = set()
    if not csv_path.exists():
        return printed
    try:
        with csv_path.open("r", encoding="utf-8", newline="") as f:
            for row in csv.DictReader(f):
                if (row.get("status") or "").strip().upper() == "TERCETAK":
                    nb = (row.get("no_bukti") or "").strip()
                    if nb:
                        printed.add(nb)
    except Exception:
        pass
    return printed


def append_print_csv(
    csv_path: Path,
    no_bukti: str,
    penerima: str,
    nilai: str,
    uraian: str,
    status: str,
    printer: str,
    catatan: str,
) -> None:
    is_new = not csv_path.exists()
    with csv_path.open("a", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        if is_new:
            w.writerow(["waktu", "no_bukti", "penerima", "nilai", "uraian", "status", "printer", "catatan"])
        w.writerow([time.strftime("%Y-%m-%d %H:%M:%S"), no_bukti, penerima, nilai, uraian, status, printer, catatan])


class SiskeudesAutoBotProApp:
    WINDOW_TITLE_SUFFIX: str = "Gratis untuk Operator Desa"
    IS_PERSONAL_EDITION: bool = False
    PERSONAL_BADGE_TEXT: str = ""
    PERSONAL_SUBTITLE: str = "Siskeudes v2.09 | 100% Gratis & Lokal"

    def __init__(self, root: ctk.CTk, show_startup_popup: bool = True):
        self.root = root
        self.root.title(f"{APP_NAME} {APP_VERSION} — {self.WINDOW_TITLE_SUFFIX}")
        # Positioned neatly on the left, below TppToolbar (y=50) and left of TFormMenuSPP (x=598)
        self.root.geometry("585x690+8+62")
        self.root.minsize(540, 580)

        # Apply bundled window icon (re-applied at 250ms & 650ms so CustomTkinter's default icon timer cannot overwrite it)
        self._icon_path = get_resource_path("assets/app_icon.ico")
        self._apply_window_icon(self.root)

        # Load bundled brand logo & QR donation image (public edition)
        self._logo_img_sm = self._load_ctk_image("assets/app_logo.png", (34, 34))
        self._logo_img_md = self._load_ctk_image("assets/app_logo.png", (42, 42))
        self._qr_img_card = None if self.IS_PERSONAL_EDITION else self._load_ctk_image("assets/qris_payment.png", (170, 170))
        self._qr_img_large = None if self.IS_PERSONAL_EDITION else self._load_ctk_image("assets/qris_payment.png", (275, 275))

        self.theme_mode = "light"
        ctk.set_appearance_mode(self.theme_mode)
        ctk.set_default_color_theme("green")

        # Shared state
        self._show_startup_popup = show_startup_popup
        self._donation_shown_this_session = False
        self._session_completed_items = 0
        self._session_completed_kind = ""
        self.update_settings: UpdateSettings = load_update_settings()
        self.auto_check_update_var = tk.BooleanVar(value=self.update_settings.auto_check)
        self.last_update_result: UpdateCheckResult | None = None
        self._update_checking = False
        self._update_downloading = False
        self.active_worker: threading.Thread | None = None
        self.active_module: str | None = None  # "input" | "print" | None
        self.stop_event = threading.Event()
        self.pause_event = threading.Event()
        self.log_file_path: Path | None = None

        # Auto-Input state variables
        self.excel_path = tk.StringVar(value=str(DEFAULT_TEMPLATE_PATH) if DEFAULT_TEMPLATE_PATH.exists() else "")
        self.default_date = tk.StringVar(value=dt.date.today().strftime("%d/%m/%Y"))
        self.speed_var = tk.StringVar(value="Normal (Disarankan - Online)")
        self.match_mode_var = tk.StringVar(value="Persis (Aman - Disarankan)")
        self.missing_action_var = tk.StringVar(value="Batal & Lewati (Tandai di Excel)")
        self.input_dry_run = tk.BooleanVar(value=True)
        self.input_rows: list[InputRow] = []

        # Auto-Print state variables
        self.print_start_mode = tk.StringVar(value="Baris yang dipilih sekarang (Disarankan)")
        self.print_max_count = tk.StringVar(value="0")
        self.print_copies = tk.StringVar(value="1")
        self.print_delay_sec = tk.StringVar(value="3")
        self.print_pause_every = tk.StringVar(value="0")
        self.print_skip_printed = tk.BooleanVar(value=True)
        self.print_dry_run = tk.BooleanVar(value=True)

        # Configure ttk Treeview styling
        self._style_treeview()

        # Root container — launches directly into Main Workspace (no activation lock!)
        self.container = ctk.CTkFrame(self.root, fg_color=("#F1F5F9", "#0B1120"), corner_radius=0)
        self.container.pack(fill="both", expand=True)

        self.root.protocol("WM_DELETE_WINDOW", self._on_close_window)
        self._build_main_app()

    def _style_treeview(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        if self.theme_mode == "dark":
            style.configure(
                "Pro.Treeview",
                background="#1E293B",
                foreground="#F1F5F9",
                fieldbackground="#1E293B",
                rowheight=24,
                font=("Segoe UI", 9),
                borderwidth=0,
            )
            style.configure(
                "Pro.Treeview.Heading",
                background="#0F172A",
                foreground="#CBD5E1",
                font=("Segoe UI", 9, "bold"),
                relief="flat",
            )
            style.map("Pro.Treeview", background=[("selected", "#0F766E")], foreground=[("selected", "#FFFFFF")])
        else:
            style.configure(
                "Pro.Treeview",
                background="#FFFFFF",
                foreground="#0F172A",
                fieldbackground="#FFFFFF",
                rowheight=24,
                font=("Segoe UI", 9),
                borderwidth=0,
            )
            style.configure(
                "Pro.Treeview.Heading",
                background="#F8FAFC",
                foreground="#334155",
                font=("Segoe UI", 9, "bold"),
                relief="flat",
            )
            style.map("Pro.Treeview", background=[("selected", "#CCFBF1")], foreground=[("selected", "#0F766E")])

    def _apply_window_icon(self, win) -> None:
        if not self._icon_path.exists():
            return

        def _set():
            try:
                if win.winfo_exists():
                    win.iconbitmap(str(self._icon_path))
            except Exception:
                pass

        _set()
        try:
            win.after(250, _set)
            win.after(650, _set)
        except Exception:
            pass

    @staticmethod
    def _load_ctk_image(rel_path: str, size: tuple[int, int]):
        p = get_resource_path(rel_path)
        if not p.exists():
            return None
        try:
            pil_img = Image.open(p)
            return ctk.CTkImage(light_image=pil_img, dark_image=pil_img, size=size)
        except Exception:
            return None

    def _on_close_window(self) -> None:
        if self.active_worker and self.active_worker.is_alive():
            if not messagebox.askyesno(
                "Bot Masih Berjalan",
                "Bot masih aktif berjalan. Yakin ingin menghentikan dan menutup aplikasi?",
            ):
                return
            self.stop_event.set()
            self.pause_event.clear()

        if (
            not self.IS_PERSONAL_EDITION
            and not self._donation_shown_this_session
            and self._session_completed_items > 0
        ):
            self._open_donation_dialog(
                mode="exit",
                item_count=self._session_completed_items,
                item_kind=self._session_completed_kind or "data",
                on_close=self.root.destroy,
            )
            return
        self.root.destroy()

    def _open_logs_folder(self) -> None:
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        try:
            os.startfile(str(LOG_DIR))
        except Exception as exc:
            messagebox.showerror("Gagal Membuka Folder", str(exc))

    # =========================================================================
    # SAWERIA VOLUNTARY DONATION DIALOG (Public Free Edition Only)
    # =========================================================================
    def _open_donation_dialog(
        self,
        mode: str = "manual",
        item_count: int = 0,
        item_kind: str = "bukti",
        on_close: Callable[[], None] | None = None,
    ) -> None:
        if self.IS_PERSONAL_EDITION:
            if on_close is not None:
                on_close()
            return

        if mode in ("done", "exit"):
            self._donation_shown_this_session = True

        dlg = ctk.CTkToplevel(self.root)
        dlg.title(f"Dukung {APP_NAME} — Donasi Seikhlasnya")
        dlg.geometry("440x590")
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()
        self._apply_window_icon(dlg)

        closed = {"done": False}
        countdown_sec = 3 if mode in ("startup", "done", "exit") else 0
        if mode == "startup":
            base_btn_text = "Mulai Pakai Aplikasi"
        elif mode == "exit":
            base_btn_text = "Terima Kasih, Keluar"
        elif mode == "done":
            base_btn_text = "Nanti Saja / Tutup"
        else:
            base_btn_text = "Tutup"

        def _finish() -> None:
            if closed["done"]:
                return
            closed["done"] = True
            try:
                if dlg.winfo_exists():
                    dlg.destroy()
            except Exception:
                pass
            if on_close is not None:
                on_close()

        dlg.protocol("WM_DELETE_WINDOW", _finish)

        wrap = ctk.CTkFrame(dlg, fg_color=("#F8FAFC", "#0B1120"), corner_radius=0)
        wrap.pack(fill="both", expand=True)

        hdr = ctk.CTkFrame(wrap, fg_color="#0F172A", corner_radius=0, height=54)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        ctk.CTkLabel(
            hdr,
            text="Dukung Pengembangan — Donasi Seikhlasnya",
            font=ctk.CTkFont("Segoe UI", 13, "bold"),
            text_color="#FACC15",
        ).pack(side="left", padx=14)

        body = ctk.CTkFrame(wrap, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=18, pady=14)

        if mode == "done" and item_count > 0:
            banner_txt = f"Alhamdulillah! {item_count:,} {item_kind} berhasil diproses otomatis di Siskeudes.".replace(",", ".")
            banner_bg, banner_fg = ("#DCFCE7", "#14532D"), ("#166534", "#BBF7D0")
        elif mode == "exit" and item_count > 0:
            banner_txt = f"Sesi ini Anda berhasil memproses {item_count:,} {item_kind} dengan cepat & aman!".replace(",", ".")
            banner_bg, banner_fg = ("#CCFBF1", "#134E4A"), ("#0F766E", "#99F6E4")
        else:
            banner_txt = "APLIKASI INI AMAN DIBUAT OLEH OPERATOR DESA!\n(100% Gratis & Lokal Tanpa Kunci Lisensi)"
            banner_bg, banner_fg = ("#DCFCE7", "#14532D"), ("#166534", "#BBF7D0")

        banner = ctk.CTkFrame(body, fg_color=banner_bg, corner_radius=8)
        banner.pack(fill="x", pady=(0, 10))
        ctk.CTkLabel(
            banner,
            text=banner_txt,
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
            text_color=banner_fg,
            wraplength=386,
            justify="center",
        ).pack(padx=10, pady=8)

        ctk.CTkLabel(
            body,
            text=(
                "Jika aplikasi ini membantu pekerjaan Anda,\n"
                "mohon dibantu untuk pengembangan kami 🙏\n"
                "(Donasi seikhlasnya melalui QR Saweria di bawah)"
            ),
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
            text_color=("#1E293B", "#F1F5F9"),
            wraplength=396,
            justify="center",
        ).pack(pady=(0, 10))

        qr_box = ctk.CTkFrame(body, fg_color="#FFFFFF", corner_radius=12, border_width=2, border_color="#0F766E")
        qr_box.pack(pady=(0, 8))
        if self._qr_img_large is not None:
            ctk.CTkLabel(qr_box, text="", image=self._qr_img_large).pack(padx=8, pady=8)
        else:
            ctk.CTkLabel(qr_box, text="(Gambar QR Saweria tidak ditemukan)", width=260, height=260).pack(padx=12, pady=12)

        ctk.CTkLabel(
            body,
            text="Scan QR Saweria memakai QRIS / DANA / OVO / GoPay / ShopeePay / Mobile Banking\n(Nominal bebas seikhlasnya — tidak wajib)",
            font=ctk.CTkFont("Segoe UI", 9, "bold"),
            text_color=("#475569", "#94A3B8"),
            wraplength=394,
            justify="center",
        ).pack(pady=(0, 12))

        btn_close = ctk.CTkButton(
            body,
            text=f"{base_btn_text} ({countdown_sec})" if countdown_sec > 0 else base_btn_text,
            command=_finish,
            height=38,
            corner_radius=8,
            fg_color="#0F766E" if mode == "manual" else ("#CBD5E1", "#334155"),
            hover_color="#115E59" if mode == "manual" else ("#94A3B8", "#475569"),
            text_color="#FFFFFF" if mode == "manual" else ("#0F172A", "#F8FAFC"),
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
            state="disabled" if countdown_sec > 0 else "normal",
        )
        btn_close.pack(fill="x")

        if countdown_sec > 0:
            def _tick(rem: int) -> None:
                if closed["done"] or not dlg.winfo_exists():
                    return
                if rem <= 0:
                    btn_close.configure(state="normal", text=base_btn_text)
                else:
                    btn_close.configure(text=f"{base_btn_text} ({rem})")
                    dlg.after(1000, lambda: _tick(rem - 1))

            dlg.after(1000, lambda: _tick(countdown_sec - 1))

    def _clear_container(self) -> None:
        for w in self.container.winfo_children():
            w.destroy()

    # =========================================================================
    # MAIN UNIFIED WORKSPACE
    # =========================================================================
    def _build_main_app(self) -> None:
        self._clear_container()

        # Top Brand Header
        hdr = ctk.CTkFrame(self.container, fg_color="#0F172A", corner_radius=0, height=58)
        hdr.pack(side="top", fill="x")
        hdr.pack_propagate(False)

        # Pack right controls FIRST so they never get clipped on narrow widths
        right_hdr = ctk.CTkFrame(hdr, fg_color="transparent")
        right_hdr.pack(side="right", padx=10)

        self.btn_update_pill = ctk.CTkButton(
            right_hdr,
            text="⬆ Update",
            command=self._on_header_update_click,
            height=28,
            width=88,
            corner_radius=14,
            fg_color="#059669",
            hover_color="#047857",
            text_color="#ECFDF5",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
        )
        # Packed dynamically only when a newer GitHub Release is detected

        if self.IS_PERSONAL_EDITION:
            ctk.CTkLabel(
                right_hdr,
                text=self.PERSONAL_BADGE_TEXT or "PRIBADI - PEMILIK",
                font=ctk.CTkFont("Segoe UI", 10, "bold"),
                fg_color="#4F46E5",
                text_color="#EEF2FF",
                corner_radius=14,
                padx=11,
                pady=4,
            ).pack(side="left", padx=(0, 6))
        else:
            ctk.CTkLabel(
                right_hdr,
                text="100% GRATIS",
                font=ctk.CTkFont("Segoe UI", 10, "bold"),
                fg_color="#14532D",
                text_color="#BBF7D0",
                corner_radius=14,
                padx=10,
                pady=4,
            ).pack(side="left", padx=(0, 6))

            ctk.CTkButton(
                right_hdr,
                text="♥ Saweria",
                command=lambda: self._open_donation_dialog(mode="manual"),
                height=28,
                width=86,
                corner_radius=14,
                fg_color="#B45309",
                hover_color="#D97706",
                text_color="#FEF3C7",
                font=ctk.CTkFont("Segoe UI", 10, "bold"),
            ).pack(side="left", padx=(0, 6))

        self.btn_theme = ctk.CTkButton(
            right_hdr,
            text="🌙" if self.theme_mode == "light" else "☀️",
            command=self._toggle_theme,
            width=32,
            height=28,
            corner_radius=8,
            fg_color="#1E293B",
            hover_color="#334155",
            font=ctk.CTkFont("Segoe UI", 12),
        )
        self.btn_theme.pack(side="left")

        brand_wrap = ctk.CTkFrame(hdr, fg_color="transparent")
        brand_wrap.pack(side="left", padx=12, pady=6)
        if self._logo_img_sm is not None:
            ctk.CTkLabel(brand_wrap, text="", image=self._logo_img_sm).pack(side="left", padx=(0, 8))

        brand_box = ctk.CTkFrame(brand_wrap, fg_color="transparent")
        brand_box.pack(side="left")
        ctk.CTkLabel(
            brand_box,
            text=f"{APP_NAME} {APP_VERSION}",
            font=ctk.CTkFont("Segoe UI", 13, "bold"),
            text_color="#FFFFFF",
        ).pack(anchor="w")
        ctk.CTkLabel(
            brand_box,
            text=self.PERSONAL_SUBTITLE,
            font=ctk.CTkFont("Segoe UI", 10),
            text_color="#94A3B8",
        ).pack(anchor="w")

        # Top Segmented Module Switcher
        nav_wrap = ctk.CTkFrame(self.container, fg_color=("#FFFFFF", "#111827"), corner_radius=0)
        nav_wrap.pack(side="top", fill="x")

        self._guide_tab_name = "Panduan" if self.IS_PERSONAL_EDITION else "Panduan & Donasi"
        self.nav_var = tk.StringVar(value="Auto-Input Kwitansi")
        self.nav_seg = ctk.CTkSegmentedButton(
            nav_wrap,
            values=["Auto-Input Kwitansi", "Auto-Cetak Kuitansi", self._guide_tab_name],
            variable=self.nav_var,
            command=self._switch_page,
            height=34,
            corner_radius=8,
            selected_color="#0F766E",
            selected_hover_color="#115E59",
            unselected_color=("#E2E8F0", "#1E293B"),
            unselected_hover_color=("#CBD5E1", "#334155"),
            text_color=("#0F172A", "#F8FAFC"),
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
        )
        self.nav_seg.pack(fill="x", padx=12, pady=8)

        # Page Host
        self.page_host = ctk.CTkFrame(self.container, fg_color="transparent")
        self.page_host.pack(fill="both", expand=True, padx=10, pady=(6, 8))

        self.pages: dict[str, ctk.CTkFrame] = {}
        self.pages["Auto-Input Kwitansi"] = self._build_input_page(self.page_host)
        self.pages["Auto-Cetak Kuitansi"] = self._build_print_page(self.page_host)
        self.pages[self._guide_tab_name] = self._build_guide_page(self.page_host)

        self._show_page("Auto-Input Kwitansi")

        if self.excel_path.get() and Path(self.excel_path.get()).exists():
            self.reload_excel(silent=True)

        self.root.after(450, self.check_siskeudes_all)
        if not self.IS_PERSONAL_EDITION and self._show_startup_popup:
            self.root.after(650, lambda: self._open_donation_dialog(mode="startup"))
        if self._show_startup_popup and self.update_settings.auto_check:
            self.root.after(2200, lambda: self._check_update_async(silent=True))

    def _toggle_theme(self) -> None:
        self.theme_mode = "dark" if self.theme_mode == "light" else "light"
        ctk.set_appearance_mode(self.theme_mode)
        self._style_treeview()
        self.btn_theme.configure(text="🌙" if self.theme_mode == "light" else "☀️")

    def _switch_page(self, name: str) -> None:
        if self.active_worker and self.active_worker.is_alive():
            messagebox.showwarning("Bot Sedang Berjalan", "Hentikan (STOP) bot yang sedang berjalan dulu sebelum berpindah menu.")
            if self.active_module == "input":
                self.nav_var.set("Auto-Input Kwitansi")
            elif self.active_module == "print":
                self.nav_var.set("Auto-Cetak Kuitansi")
            return
        self.nav_var.set(name)
        self._show_page(name)
        if name in ("Auto-Input Kwitansi", "Auto-Cetak Kuitansi"):
            self.check_siskeudes_all()

    def _show_page(self, name: str) -> None:
        for k, frame in self.pages.items():
            if k == name:
                frame.pack(fill="both", expand=True)
            else:
                frame.pack_forget()

    # =========================================================================
    # PAGE 1: AUTO-INPUT KWITANSI
    # =========================================================================
    def _build_input_page(self, parent: ctk.CTkFrame) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color="transparent")

        # Bottom pinned controls FIRST (always visible regardless of DPI/height!)
        btm = ctk.CTkFrame(page, fg_color="transparent")
        btm.pack(side="bottom", fill="x", pady=(6, 0))

        self.in_progress = ctk.CTkProgressBar(btm, height=8, corner_radius=4, progress_color="#0F766E")
        self.in_progress.set(0)
        self.in_progress.pack(fill="x", pady=(0, 3))

        self.lbl_in_prog = ctk.CTkLabel(
            btm,
            text="Siap dijalankan • Tutup Microsoft Excel sebelum Mulai • Tekan ESC kapan saja untuk Stop.",
            font=ctk.CTkFont("Segoe UI", 10),
            text_color=("#475569", "#94A3B8"),
            anchor="w",
        )
        self.lbl_in_prog.pack(fill="x", pady=(0, 5))

        btn_bar = ctk.CTkFrame(btm, fg_color="transparent")
        btn_bar.pack(fill="x")

        self.btn_in_start = ctk.CTkButton(
            btn_bar,
            text="▶  TES 1 BARIS (SIMULASI)",
            command=self.start_input_bot,
            height=38,
            corner_radius=8,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            font=ctk.CTkFont("Segoe UI", 12, "bold"),
        )
        self.btn_in_start.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.btn_in_pause = ctk.CTkButton(
            btn_bar,
            text="⏸ Pause",
            command=self.toggle_pause,
            width=86,
            height=38,
            corner_radius=8,
            fg_color="#D97706",
            hover_color="#B45309",
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
            state="disabled",
        )
        self.btn_in_pause.pack(side="left", padx=(0, 6))

        self.btn_in_stop = ctk.CTkButton(
            btn_bar,
            text="■ Stop (ESC)",
            command=self.stop_active_bot,
            width=96,
            height=38,
            corner_radius=8,
            fg_color="#DC2626",
            hover_color="#B91C1C",
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
            state="disabled",
        )
        self.btn_in_stop.pack(side="left")

        # Card 1: Connection Status Strip
        c1 = ctk.CTkFrame(page, fg_color=("#FFFFFF", "#1E293B"), corner_radius=10, border_width=1, border_color=("#E2E8F0", "#334155"))
        c1.pack(fill="x", pady=(0, 6))
        c1_in = ctk.CTkFrame(c1, fg_color="transparent")
        c1_in.pack(fill="x", padx=10, pady=7)

        self.lbl_in_status = ctk.CTkLabel(
            c1_in,
            text="Mengecek koneksi Siskeudes...",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
            text_color=("#92400E", "#FDE68A"),
            anchor="w",
            justify="left",
            wraplength=415,
        )
        self.lbl_in_status.pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkButton(
            c1_in,
            text="Cek Siskeudes",
            command=self.check_siskeudes_all,
            width=105,
            height=28,
            corner_radius=7,
            fg_color="#0F766E",
            hover_color="#115E59",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
        ).pack(side="right")

        # Card 2: Excel Source
        c2 = ctk.CTkFrame(page, fg_color=("#FFFFFF", "#1E293B"), corner_radius=10, border_width=1, border_color=("#E2E8F0", "#334155"))
        c2.pack(fill="x", pady=(0, 6))
        c2_in = ctk.CTkFrame(c2, fg_color="transparent")
        c2_in.pack(fill="x", padx=10, pady=8)

        r_ex1 = ctk.CTkFrame(c2_in, fg_color="transparent")
        r_ex1.pack(fill="x", pady=(0, 6))
        ctk.CTkEntry(
            r_ex1,
            textvariable=self.excel_path,
            height=30,
            corner_radius=6,
            font=ctk.CTkFont("Segoe UI", 10),
        ).pack(side="left", fill="x", expand=True, padx=(0, 6))
        ctk.CTkButton(
            r_ex1, text="Pilih Excel", command=self.browse_excel, width=88, height=30, corner_radius=6,
            fg_color="#0F766E", hover_color="#115E59", font=ctk.CTkFont("Segoe UI", 10, "bold")
        ).pack(side="right")

        r_ex2 = ctk.CTkFrame(c2_in, fg_color="transparent")
        r_ex2.pack(fill="x")
        ctk.CTkButton(
            r_ex2, text="+ Template Baru", command=self.create_new_template, width=108, height=26, corner_radius=6,
            fg_color=("#334155", "#334155"), hover_color="#1E293B", font=ctk.CTkFont("Segoe UI", 10)
        ).pack(side="left", padx=(0, 5))
        ctk.CTkButton(
            r_ex2, text="Buka Excel", command=self.open_excel_file, width=78, height=26, corner_radius=6,
            fg_color=("#475569", "#475569"), hover_color="#334155", font=ctk.CTkFont("Segoe UI", 10)
        ).pack(side="left", padx=(0, 5))
        ctk.CTkButton(
            r_ex2, text="Muat Ulang", command=self.reload_excel, width=82, height=26, corner_radius=6,
            fg_color="#0284C7", hover_color="#0369A1", font=ctk.CTkFont("Segoe UI", 10, "bold")
        ).pack(side="left")

        self.lbl_excel_counts = ctk.CTkLabel(
            r_ex2,
            text="Belum ada data",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
            text_color=("#0F766E", "#5EEAD4"),
        )
        self.lbl_excel_counts.pack(side="right")

        # Card 3: Settings
        c3 = ctk.CTkFrame(page, fg_color=("#FFFFFF", "#1E293B"), corner_radius=10, border_width=1, border_color=("#E2E8F0", "#334155"))
        c3.pack(fill="x", pady=(0, 6))
        g = ctk.CTkFrame(c3, fg_color="transparent")
        g.pack(fill="x", padx=10, pady=8)
        g.columnconfigure(1, weight=1)
        g.columnconfigure(3, weight=1)

        ctk.CTkLabel(g, text="Tgl Default:", font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", padx=(0, 6), pady=3)
        ctk.CTkEntry(g, textvariable=self.default_date, width=105, height=28, corner_radius=6, font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=0, column=1, sticky="ew", padx=(0, 10), pady=3)

        ctk.CTkLabel(g, text="Jeda VPN:", font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=0, column=2, sticky="w", padx=(0, 6), pady=3)
        ctk.CTkComboBox(
            g, variable=self.speed_var, values=list(SPEED_PROFILES.keys()), state="readonly", height=28, corner_radius=6, font=ctk.CTkFont("Segoe UI", 10)
        ).grid(row=0, column=3, sticky="ew", pady=3)

        ctk.CTkLabel(g, text="Cari Nama:", font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=1, column=0, sticky="w", padx=(0, 6), pady=3)
        ctk.CTkComboBox(
            g, variable=self.match_mode_var, values=["Persis (Aman - Disarankan)", "Sebagian Kata (Fleksibel)"],
            state="readonly", height=28, corner_radius=6, font=ctk.CTkFont("Segoe UI", 10)
        ).grid(row=1, column=1, sticky="ew", padx=(0, 10), pady=3)

        ctk.CTkLabel(g, text="Tak Ketemu:", font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=1, column=2, sticky="w", padx=(0, 6), pady=3)
        ctk.CTkComboBox(
            g, variable=self.missing_action_var, values=["Batal & Lewati (Tandai di Excel)", "Berhenti (Pause di Baris Ini)"],
            state="readonly", height=28, corner_radius=6, font=ctk.CTkFont("Segoe UI", 10)
        ).grid(row=1, column=3, sticky="ew", pady=3)

        sw_row = ctk.CTkFrame(c3, fg_color=("#EFF6FF", "#172554"), corner_radius=7)
        sw_row.pack(fill="x", padx=10, pady=(0, 8))
        ctk.CTkSwitch(
            sw_row,
            text="Mode Simulasi — Tes 1 baris pertama TANPA klik Simpan",
            variable=self.input_dry_run,
            command=self._refresh_input_start_btn,
            progress_color="#2563EB",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
            text_color=("#1E40AF", "#BFDBFE"),
        ).pack(anchor="w", padx=10, pady=5)

        # Card 4: Tabbed Preview / Live Log (maximizes visible vertical space!)
        c4 = ctk.CTkFrame(page, fg_color=("#FFFFFF", "#1E293B"), corner_radius=10, border_width=1, border_color=("#E2E8F0", "#334155"))
        c4.pack(fill="both", expand=True)

        sub_top = ctk.CTkFrame(c4, fg_color="transparent")
        sub_top.pack(fill="x", padx=8, pady=(6, 4))
        self.in_sub_var = tk.StringVar(value="Preview Antrean Excel")
        ctk.CTkSegmentedButton(
            sub_top,
            values=["Preview Antrean Excel", "Log Aktivitas"],
            variable=self.in_sub_var,
            command=self._switch_input_subtab,
            height=26,
            corner_radius=6,
            selected_color="#0F766E",
            selected_hover_color="#115E59",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
        ).pack(side="left")

        self.in_sub_host = ctk.CTkFrame(c4, fg_color="transparent")
        self.in_sub_host.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        # Sub-panel A: Treeview Preview
        self.in_tree_frame = ctk.CTkFrame(self.in_sub_host, fg_color="transparent")
        cols = ("baris", "penerima", "nilai", "uraian", "status")
        self.in_tree = ttk.Treeview(self.in_tree_frame, columns=cols, show="headings", style="Pro.Treeview")
        self.in_tree.heading("baris", text="Row")
        self.in_tree.heading("penerima", text="Nama Penerima")
        self.in_tree.heading("nilai", text="Nilai")
        self.in_tree.heading("uraian", text="Uraian")
        self.in_tree.heading("status", text="Status")
        self.in_tree.column("baris", width=38, anchor="center")
        self.in_tree.column("penerima", width=130, anchor="w")
        self.in_tree.column("nilai", width=78, anchor="e")
        self.in_tree.column("uraian", width=175, anchor="w")
        self.in_tree.column("status", width=95, anchor="center")
        in_sb = ttk.Scrollbar(self.in_tree_frame, orient="vertical", command=self.in_tree.yview)
        self.in_tree.configure(yscrollcommand=in_sb.set)
        self.in_tree.pack(side="left", fill="both", expand=True)
        in_sb.pack(side="right", fill="y")

        # Sub-panel B: Dark Console Log
        self.in_log_frame = ctk.CTkFrame(self.in_sub_host, fg_color="transparent")
        self.txt_in_log = ctk.CTkTextbox(
            self.in_log_frame,
            font=ctk.CTkFont("Consolas", 10),
            fg_color="#0F172A",
            text_color="#E2E8F0",
            corner_radius=6,
            state="disabled",
            wrap="word",
        )
        self.txt_in_log.pack(fill="both", expand=True)

        self._switch_input_subtab("Preview Antrean Excel")
        self._refresh_input_start_btn()
        return page

    def _switch_input_subtab(self, name: str) -> None:
        self.in_sub_var.set(name)
        if name == "Preview Antrean Excel":
            self.in_log_frame.pack_forget()
            self.in_tree_frame.pack(fill="both", expand=True)
        else:
            self.in_tree_frame.pack_forget()
            self.in_log_frame.pack(fill="both", expand=True)

    def _refresh_input_start_btn(self) -> None:
        if self.input_dry_run.get():
            self.btn_in_start.configure(text="▶  TES 1 BARIS (SIMULASI)", fg_color="#2563EB", hover_color="#1D4ED8")
        else:
            self.btn_in_start.configure(text="▶  MULAI INPUT SUNGGUHAN", fg_color="#16A34A", hover_color="#15803D")

    # =========================================================================
    # PAGE 2: AUTO-CETAK KUITANSI
    # =========================================================================
    def _build_print_page(self, parent: ctk.CTkFrame) -> ctk.CTkFrame:
        page = ctk.CTkFrame(parent, fg_color="transparent")

        # Bottom pinned controls FIRST
        btm = ctk.CTkFrame(page, fg_color="transparent")
        btm.pack(side="bottom", fill="x", pady=(6, 0))

        self.lbl_pr_prog = ctk.CTkLabel(
            btm,
            text="Siap dijalankan • Pastikan printer menyala & kertas terisi • Tekan ESC untuk Stop.",
            font=ctk.CTkFont("Segoe UI", 10),
            text_color=("#475569", "#94A3B8"),
            anchor="w",
        )
        self.lbl_pr_prog.pack(fill="x", pady=(0, 5))

        btn_bar = ctk.CTkFrame(btm, fg_color="transparent")
        btn_bar.pack(fill="x")

        self.btn_pr_start = ctk.CTkButton(
            btn_bar,
            text="▶  TES 1 KUITANSI (SIMULASI)",
            command=self.start_print_bot,
            height=38,
            corner_radius=8,
            fg_color="#2563EB",
            hover_color="#1D4ED8",
            font=ctk.CTkFont("Segoe UI", 12, "bold"),
        )
        self.btn_pr_start.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.btn_pr_pause = ctk.CTkButton(
            btn_bar,
            text="⏸ Pause",
            command=self.toggle_pause,
            width=86,
            height=38,
            corner_radius=8,
            fg_color="#D97706",
            hover_color="#B45309",
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
            state="disabled",
        )
        self.btn_pr_pause.pack(side="left", padx=(0, 6))

        self.btn_pr_stop = ctk.CTkButton(
            btn_bar,
            text="■ Stop (ESC)",
            command=self.stop_active_bot,
            width=96,
            height=38,
            corner_radius=8,
            fg_color="#DC2626",
            hover_color="#B91C1C",
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
            state="disabled",
        )
        self.btn_pr_stop.pack(side="left")

        # Card 1: Connection Status + Active Receipt
        c1 = ctk.CTkFrame(page, fg_color=("#FFFFFF", "#1E293B"), corner_radius=10, border_width=1, border_color=("#E2E8F0", "#334155"))
        c1.pack(fill="x", pady=(0, 6))
        c1_in = ctk.CTkFrame(c1, fg_color="transparent")
        c1_in.pack(fill="x", padx=10, pady=7)

        self.lbl_pr_status = ctk.CTkLabel(
            c1_in,
            text="Mengecek baris aktif Siskeudes...",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
            text_color=("#92400E", "#FDE68A"),
            anchor="w",
            justify="left",
            wraplength=415,
        )
        self.lbl_pr_status.pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkButton(
            c1_in,
            text="Cek Siskeudes",
            command=self.check_siskeudes_all,
            width=105,
            height=28,
            corner_radius=7,
            fg_color="#0F766E",
            hover_color="#115E59",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
        ).pack(side="right")

        # Card 2: Print Settings
        c2 = ctk.CTkFrame(page, fg_color=("#FFFFFF", "#1E293B"), corner_radius=10, border_width=1, border_color=("#E2E8F0", "#334155"))
        c2.pack(fill="x", pady=(0, 6))
        g = ctk.CTkFrame(c2, fg_color="transparent")
        g.pack(fill="x", padx=10, pady=8)
        g.columnconfigure(1, weight=1)
        g.columnconfigure(3, weight=1)

        ctk.CTkLabel(g, text="Mulai Dari:", font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=0, column=0, sticky="w", padx=(0, 6), pady=3)
        ctk.CTkComboBox(
            g,
            variable=self.print_start_mode,
            values=["Baris yang dipilih sekarang (Disarankan)", "Baris paling atas (No. 1 di tabel)"],
            state="readonly",
            height=28,
            corner_radius=6,
            font=ctk.CTkFont("Segoe UI", 10),
        ).grid(row=0, column=1, columnspan=3, sticky="ew", pady=3)

        ctk.CTkLabel(g, text="Batas (0=Semua):", font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=1, column=0, sticky="w", padx=(0, 6), pady=3)
        ctk.CTkEntry(g, textvariable=self.print_max_count, width=70, height=28, corner_radius=6, font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=1, column=1, sticky="w", pady=3)

        ctk.CTkLabel(g, text="Rangkap (Copies):", font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=1, column=2, sticky="e", padx=(8, 6), pady=3)
        ctk.CTkEntry(g, textvariable=self.print_copies, width=70, height=28, corner_radius=6, font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=1, column=3, sticky="w", pady=3)

        ctk.CTkLabel(g, text="Jeda Printer (dtk):", font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=2, column=0, sticky="w", padx=(0, 6), pady=3)
        ctk.CTkEntry(g, textvariable=self.print_delay_sec, width=70, height=28, corner_radius=6, font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=2, column=1, sticky="w", pady=3)

        ctk.CTkLabel(g, text="Pause Tiap (0=off):", font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=2, column=2, sticky="e", padx=(8, 6), pady=3)
        ctk.CTkEntry(g, textvariable=self.print_pause_every, width=70, height=28, corner_radius=6, font=ctk.CTkFont("Segoe UI", 10, "bold")).grid(row=2, column=3, sticky="w", pady=3)

        sw1 = ctk.CTkFrame(c2, fg_color=("#EFF6FF", "#172554"), corner_radius=7)
        sw1.pack(fill="x", padx=10, pady=(2, 5))
        ctk.CTkSwitch(
            sw1,
            text="Mode Simulasi — Buka dialog Print lalu Cancel (TANPA buang kertas)",
            variable=self.print_dry_run,
            command=self._refresh_print_start_btn,
            progress_color="#2563EB",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
            text_color=("#1E40AF", "#BFDBFE"),
        ).pack(anchor="w", padx=10, pady=5)

        sw2 = ctk.CTkFrame(c2, fg_color="transparent")
        sw2.pack(fill="x", padx=10, pady=(0, 8))
        ctk.CTkSwitch(
            sw2,
            text="Anti Cetak Dobel (lewati No. Bukti tercetak hari ini)",
            variable=self.print_skip_printed,
            progress_color="#0F766E",
            font=ctk.CTkFont("Segoe UI", 10),
        ).pack(side="left")
        ctk.CTkButton(
            sw2,
            text="Reset Riwayat",
            command=self.reset_today_print_history,
            width=96,
            height=24,
            corner_radius=6,
            fg_color=("#E2E8F0", "#334155"),
            hover_color=("#CBD5E1", "#475569"),
            text_color=("#334155", "#E2E8F0"),
            font=ctk.CTkFont("Segoe UI", 10),
        ).pack(side="right")

        # Card 3: Tabbed Print History / Live Log
        c3 = ctk.CTkFrame(page, fg_color=("#FFFFFF", "#1E293B"), corner_radius=10, border_width=1, border_color=("#E2E8F0", "#334155"))
        c3.pack(fill="both", expand=True)

        sub_top = ctk.CTkFrame(c3, fg_color="transparent")
        sub_top.pack(fill="x", padx=8, pady=(6, 4))
        self.pr_sub_var = tk.StringVar(value="Daftar Kuitansi Diproses")
        ctk.CTkSegmentedButton(
            sub_top,
            values=["Daftar Kuitansi Diproses", "Log Cetak"],
            variable=self.pr_sub_var,
            command=self._switch_print_subtab,
            height=26,
            corner_radius=6,
            selected_color="#0F766E",
            selected_hover_color="#115E59",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
        ).pack(side="left")

        self.pr_sub_host = ctk.CTkFrame(c3, fg_color="transparent")
        self.pr_sub_host.pack(fill="both", expand=True, padx=8, pady=(0, 8))

        self.pr_tree_frame = ctk.CTkFrame(self.pr_sub_host, fg_color="transparent")
        cols = ("no", "no_bukti", "penerima", "nilai", "status")
        self.pr_tree = ttk.Treeview(self.pr_tree_frame, columns=cols, show="headings", style="Pro.Treeview")
        self.pr_tree.heading("no", text="#")
        self.pr_tree.heading("no_bukti", text="No. Bukti")
        self.pr_tree.heading("penerima", text="Penerima")
        self.pr_tree.heading("nilai", text="Nilai")
        self.pr_tree.heading("status", text="Status")
        self.pr_tree.column("no", width=34, anchor="center")
        self.pr_tree.column("no_bukti", width=165, anchor="w")
        self.pr_tree.column("penerima", width=135, anchor="w")
        self.pr_tree.column("nilai", width=85, anchor="e")
        self.pr_tree.column("status", width=95, anchor="center")
        pr_sb = ttk.Scrollbar(self.pr_tree_frame, orient="vertical", command=self.pr_tree.yview)
        self.pr_tree.configure(yscrollcommand=pr_sb.set)
        self.pr_tree.pack(side="left", fill="both", expand=True)
        pr_sb.pack(side="right", fill="y")

        self.pr_log_frame = ctk.CTkFrame(self.pr_sub_host, fg_color="transparent")
        self.txt_pr_log = ctk.CTkTextbox(
            self.pr_log_frame,
            font=ctk.CTkFont("Consolas", 10),
            fg_color="#0F172A",
            text_color="#E2E8F0",
            corner_radius=6,
            state="disabled",
            wrap="word",
        )
        self.txt_pr_log.pack(fill="both", expand=True)

        self._switch_print_subtab("Daftar Kuitansi Diproses")
        self._refresh_print_start_btn()
        return page

    def _switch_print_subtab(self, name: str) -> None:
        self.pr_sub_var.set(name)
        if name == "Daftar Kuitansi Diproses":
            self.pr_log_frame.pack_forget()
            self.pr_tree_frame.pack(fill="both", expand=True)
        else:
            self.pr_tree_frame.pack_forget()
            self.pr_log_frame.pack(fill="both", expand=True)

    def _refresh_print_start_btn(self) -> None:
        if self.print_dry_run.get():
            self.btn_pr_start.configure(text="▶  TES 1 KUITANSI (SIMULASI)", fg_color="#2563EB", hover_color="#1D4ED8")
        else:
            self.btn_pr_start.configure(text="▶  MULAI CETAK KE PRINTER", fg_color="#16A34A", hover_color="#15803D")

    # =========================================================================
    # PAGE 3: PANDUAN & DONASI (Publik) / PANDUAN PRIBADI (Pemilik)
    # =========================================================================
    def _build_guide_page(self, parent: ctk.CTkFrame) -> ctk.CTkFrame:
        page = ctk.CTkScrollableFrame(parent, fg_color="transparent")

        if self.IS_PERSONAL_EDITION:
            # Personal Edition Info Card (No donation / QR elements)
            own_card = ctk.CTkFrame(
                page,
                fg_color=("#FFFFFF", "#1E293B"),
                corner_radius=10,
                border_width=1,
                border_color=("#C7D2FE", "#4338CA"),
            )
            own_card.pack(fill="x", pady=(0, 8))
            oi = ctk.CTkFrame(own_card, fg_color="transparent")
            oi.pack(fill="x", padx=14, pady=12)

            ctk.CTkLabel(
                oi,
                text=f"Edisi Pribadi Pemilik — {APP_NAME} {APP_VERSION}",
                font=ctk.CTkFont("Segoe UI", 13, "bold"),
                text_color=("#4338CA", "#A5B4FC"),
            ).pack(anchor="w", pady=(0, 4))
            ctk.CTkLabel(
                oi,
                text=(
                    "Versi khusus pemakaian pribadi pemilik. Bebas popup donasi, langsung siap pakai "
                    "untuk Auto-Input Kwitansi dan Auto-Cetak Kuitansi (termasuk SPP Daftar Nominatif / SILTAP)."
                ),
                font=ctk.CTkFont("Segoe UI", 10),
                text_color=("#334155", "#CBD5E1"),
                justify="left",
                anchor="w",
                wraplength=505,
            ).pack(fill="x", anchor="w", pady=(0, 8))
            ctk.CTkButton(
                oi,
                text="📂 Buka Folder Logs",
                command=self._open_logs_folder,
                height=30,
                width=155,
                corner_radius=7,
                fg_color="#0F766E",
                hover_color="#115E59",
                font=ctk.CTkFont("Segoe UI", 10, "bold"),
            ).pack(anchor="w")
        else:
            # Voluntary Saweria Support Card (Public Free Edition)
            qr_card = ctk.CTkFrame(
                page,
                fg_color=("#FFFFFF", "#1E293B"),
                corner_radius=10,
                border_width=1,
                border_color=("#FDE68A", "#78350F"),
            )
            qr_card.pack(fill="x", pady=(0, 8))
            qi = ctk.CTkFrame(qr_card, fg_color="transparent")
            qi.pack(fill="x", padx=14, pady=12)

            qr_row = ctk.CTkFrame(qi, fg_color="transparent")
            qr_row.pack(fill="x")

            if self._qr_img_card is not None:
                qr_frame = ctk.CTkFrame(qr_row, fg_color="#FFFFFF", corner_radius=8, border_width=1, border_color="#CBD5E1")
                qr_frame.pack(side="left", padx=(0, 12))
                ctk.CTkLabel(qr_frame, text="", image=self._qr_img_card).pack(padx=5, pady=5)

            qr_info = ctk.CTkFrame(qr_row, fg_color="transparent")
            qr_info.pack(side="left", fill="both", expand=True)
            ctk.CTkLabel(
                qr_info,
                text="APLIKASI INI AMAN DIBUAT OLEH OPERATOR DESA!",
                font=ctk.CTkFont("Segoe UI", 10, "bold"),
                text_color=("#15803D", "#86EFAC"),
                anchor="w",
                wraplength=310,
                justify="left",
            ).pack(anchor="w")
            ctk.CTkLabel(
                qr_info,
                text=(
                    "100% Gratis & Lokal tanpa kunci lisensi.\n\n"
                    "Jika aplikasi ini membantu pekerjaan Anda, mohon dibantu untuk pengembangan kami 🙏\n"
                    "Scan QR Saweria di samping untuk donasi seikhlasnya (QRIS / DANA / GoPay / OVO / ShopeePay / M-Banking)."
                ),
                font=ctk.CTkFont("Segoe UI", 10),
                text_color=("#334155", "#CBD5E1"),
                justify="left",
                anchor="w",
                wraplength=310,
            ).pack(anchor="w", pady=(5, 8))

            btn_sup_row = ctk.CTkFrame(qr_info, fg_color="transparent")
            btn_sup_row.pack(fill="x")
            ctk.CTkButton(
                btn_sup_row,
                text="🔍 Perbesar QR Saweria",
                command=lambda: self._open_donation_dialog(mode="manual"),
                height=30,
                corner_radius=7,
                fg_color="#D97706",
                hover_color="#B45309",
                font=ctk.CTkFont("Segoe UI", 10, "bold"),
            ).pack(side="left", fill="x", expand=True, padx=(0, 6))
            ctk.CTkButton(
                btn_sup_row,
                text="📂 Logs",
                command=self._open_logs_folder,
                width=72,
                height=30,
                corner_radius=7,
                fg_color=("#E2E8F0", "#334155"),
                hover_color=("#CBD5E1", "#475569"),
                text_color=("#0F172A", "#F8FAFC"),
                font=ctk.CTkFont("Segoe UI", 10, "bold"),
            ).pack(side="right")

        # Auto-Update Card (GitHub Releases — seperti KantorKu Office)
        upd_card = ctk.CTkFrame(
            page,
            fg_color=("#FFFFFF", "#1E293B"),
            corner_radius=10,
            border_width=1,
            border_color=("#A7F3D0", "#065F46"),
        )
        upd_card.pack(fill="x", pady=(0, 8))
        ui = ctk.CTkFrame(upd_card, fg_color="transparent")
        ui.pack(fill="x", padx=14, pady=12)

        upd_top = ctk.CTkFrame(ui, fg_color="transparent")
        upd_top.pack(fill="x", pady=(0, 4))
        ctk.CTkLabel(
            upd_top,
            text=f"🔄 Pembaruan Aplikasi ({APP_VERSION})",
            font=ctk.CTkFont("Segoe UI", 13, "bold"),
            text_color=("#0F766E", "#5EEAD4"),
        ).pack(side="left")
        ctk.CTkLabel(
            upd_top,
            text="GitHub Releases",
            font=ctk.CTkFont("Segoe UI", 9, "bold"),
            fg_color=("#ECFDF5", "#064E3B"),
            text_color=("#065F46", "#A7F3D0"),
            corner_radius=10,
            padx=8,
            pady=2,
        ).pack(side="right")

        self.lbl_upd_status = ctk.CTkLabel(
            ui,
            text="Klik 'Cek Pembaruan' untuk memeriksa versi terbaru di GitHub secara otomatis.",
            font=ctk.CTkFont("Segoe UI", 10),
            text_color=("#334155", "#CBD5E1"),
            anchor="w",
            justify="left",
            wraplength=505,
        )
        self.lbl_upd_status.pack(fill="x", anchor="w", pady=(2, 6))

        ctk.CTkSwitch(
            ui,
            text="Cek pembaruan otomatis saat aplikasi dibuka",
            variable=self.auto_check_update_var,
            command=self._on_toggle_auto_check_update,
            font=ctk.CTkFont("Segoe UI", 10),
            progress_color="#0F766E",
        ).pack(anchor="w", pady=(0, 8))

        upd_btns = ctk.CTkFrame(ui, fg_color="transparent")
        upd_btns.pack(fill="x")

        self.btn_check_update = ctk.CTkButton(
            upd_btns,
            text="🔄 Cek Pembaruan",
            command=lambda: self._check_update_async(silent=False),
            height=30,
            width=145,
            corner_radius=7,
            fg_color="#0F766E",
            hover_color="#115E59",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
        )
        self.btn_check_update.pack(side="left", padx=(0, 6))

        self.btn_install_update = ctk.CTkButton(
            upd_btns,
            text="⬇ Unduh & Pasang",
            command=self._on_header_update_click,
            height=30,
            width=145,
            corner_radius=7,
            fg_color="#16A34A",
            hover_color="#15803D",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
            state="disabled",
        )
        if not self.IS_PERSONAL_EDITION:
            self.btn_install_update.pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            upd_btns,
            text="🌐 GitHub Releases",
            command=lambda: webbrowser.open(RELEASES_PAGE_URL),
            height=30,
            corner_radius=7,
            fg_color=("#E2E8F0", "#334155"),
            hover_color=("#CBD5E1", "#475569"),
            text_color=("#0F172A", "#F8FAFC"),
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
        ).pack(side="right")

        # Quick Guide Card
        g_card = ctk.CTkFrame(page, fg_color=("#FFFFFF", "#1E293B"), corner_radius=10, border_width=1, border_color=("#E2E8F0", "#334155"))
        g_card.pack(fill="x", pady=(0, 8))
        gi = ctk.CTkFrame(g_card, fg_color="transparent")
        gi.pack(fill="x", padx=14, pady=12)

        ctk.CTkLabel(gi, text="📖 Panduan Penggunaan Cepat", font=ctk.CTkFont("Segoe UI", 13, "bold"), text_color=("#0F172A", "#F8FAFC")).pack(anchor="w", pady=(0, 6))

        guide_text = (
            "A. PERSIAPAN DI SISKEUDES (v2.0.9):\n"
            "  1. Login Siskeudes seperti biasa.\n"
            "  2. Buka Data Entri -> Penatausahaan -> SPP Kegiatan -> SPP Definitif.\n"
            "  3. Pilih SPP dan Rincian SPP, lalu buka tab ':: Bukti Pengeluaran ::'.\n"
            "  4. Untuk Auto-Input pastikan tombol 'Tambah' aktif. Untuk Auto-Cetak pastikan tombol 'Cetak' aktif (mendukung SPP Biasa maupun Daftar Nominatif / SILTAP).\n\n"
            "B. CARA PAKAI AUTO-INPUT KWITANSI:\n"
            "  1. Klik '+ Template Baru' atau buka file Template_Bukti_Pengeluaran_Siskeudes.xlsx.\n"
            "  2. Isi kolom Uraian, Nama_Penerima, dan Nilai (Tanggal boleh kosong).\n"
            "  3. Simpan lalu TUTUP Microsoft Excel agar bot bisa mencatat STATUS.\n"
            "  4. Coba 1 baris dulu pakai Mode Simulasi (tidak klik Simpan).\n"
            "  5. Matikan Mode Simulasi -> klik 'MULAI INPUT SUNGGUHAN'.\n"
            "     - Jika ada penerima belum terdaftar di Siskeudes, bot menolak simpan,\n"
            "       klik Batal otomatis, menandai kuning di Excel, lalu lanjut.\n"
            "     - Jika koneksi/VPN putus, klik Mulai lagi — baris 'SUKSES' otomatis dilewati!\n\n"
            "C. CARA PAKAI AUTO-CETAK KUITANSI:\n"
            "  1. Pastikan printer menyala, kertas cukup, dan default printer sudah sesuai.\n"
            "  2. Pilih baris awal kuitansi di tabel Siskeudes (atau pilih 'Baris paling atas').\n"
            "  3. Tes dulu 1 kuitansi dengan Mode Simulasi (klik Cancel, hemat kertas).\n"
            "  4. Matikan Mode Simulasi -> klik 'MULAI CETAK KE PRINTER'.\n"
            "     - Bisa atur Pause otomatis tiap N lembar untuk isi ulang kertas.\n\n"
            "D. TOMBOL DARURAT:\n"
            "  - Tekan tombol ESC di keyboard kapan saja untuk menghentikan bot seketika!\n"
            f"  - Semua file log tersimpan di folder: {LOG_DIR}"
        )
        ctk.CTkLabel(
            gi,
            text=guide_text,
            font=ctk.CTkFont("Segoe UI", 10),
            text_color=("#334155", "#CBD5E1"),
            justify="left",
            anchor="w",
            wraplength=505,
        ).pack(fill="x", anchor="w")

        return page

    # =========================================================================
    # GITHUB AUTO-UPDATE HANDLERS & DIALOG
    # =========================================================================
    def _on_toggle_auto_check_update(self) -> None:
        self.update_settings = UpdateSettings(
            manifest_url=self.update_settings.manifest_url or DEFAULT_UPDATE_URL,
            auto_check=bool(self.auto_check_update_var.get()),
        )
        save_update_settings(self.update_settings)

    def _on_header_update_click(self) -> None:
        if self.last_update_result and self.last_update_result.ok and self.last_update_result.has_update:
            self._open_update_dialog(self.last_update_result)
        else:
            self._check_update_async(silent=False)

    def _check_update_async(self, silent: bool = False) -> None:
        if self._update_checking:
            return
        self._update_checking = True
        if not silent and hasattr(self, "btn_check_update") and self.btn_check_update.winfo_exists():
            self.btn_check_update.configure(state="disabled", text="⏳ Mengecek GitHub...")
            self.lbl_upd_status.configure(
                text="Menghubungi GitHub Releases untuk memeriksa versi terbaru...",
                text_color=("#0369A1", "#7DD3FC"),
            )

        def _worker() -> None:
            res = check_for_update(
                current_version=APP_VERSION_NUM,
                manifest_url=self.update_settings.manifest_url,
            )
            try:
                self.root.after(0, lambda r=res: self._handle_update_check_result(r, silent=silent))
            except Exception:
                pass

        threading.Thread(target=_worker, daemon=True).start()

    def _handle_update_check_result(self, res: UpdateCheckResult, silent: bool) -> None:
        self._update_checking = False
        self.last_update_result = res

        if hasattr(self, "btn_check_update") and self.btn_check_update.winfo_exists():
            self.btn_check_update.configure(state="normal", text="🔄 Cek Pembaruan")

        if not res.ok:
            if not silent:
                if hasattr(self, "lbl_upd_status") and self.lbl_upd_status.winfo_exists():
                    self.lbl_upd_status.configure(
                        text=f"Gagal memeriksa pembaruan: {res.error}",
                        text_color=("#DC2626", "#FCA5A5"),
                    )
                messagebox.showwarning("Gagal Cek Pembaruan", res.error)
            return

        if res.has_update:
            if hasattr(self, "btn_update_pill") and self.btn_update_pill.winfo_exists():
                self.btn_update_pill.configure(text=f"⬆ v{res.remote_version}")
                if not self.btn_update_pill.winfo_ismapped():
                    self.btn_update_pill.pack(side="left", padx=(0, 6))
            if hasattr(self, "lbl_upd_status") and self.lbl_upd_status.winfo_exists():
                self.lbl_upd_status.configure(
                    text=f"Tersedia pembaruan baru: v{res.remote_version} (Anda saat ini di v{res.current_version}).",
                    text_color=("#15803D", "#86EFAC"),
                )
            if not self.IS_PERSONAL_EDITION and hasattr(self, "btn_install_update") and self.btn_install_update.winfo_exists():
                self.btn_install_update.configure(state="normal", text=f"⬇ Pasang v{res.remote_version}")

            if not silent:
                self._open_update_dialog(res)
        else:
            if hasattr(self, "lbl_upd_status") and self.lbl_upd_status.winfo_exists():
                self.lbl_upd_status.configure(
                    text=f"Aplikasi sudah menggunakan versi terbaru (v{res.current_version}).",
                    text_color=("#15803D", "#86EFAC"),
                )
            if not silent:
                messagebox.showinfo(
                    "Sudah Versi Terbaru",
                    f"{APP_NAME} Anda sudah menggunakan versi terbaru (v{res.current_version}).",
                )

    def _open_update_dialog(self, res: UpdateCheckResult) -> None:
        dlg = ctk.CTkToplevel(self.root)
        dlg.title(f"Pembaruan Tersedia — {APP_NAME} v{res.remote_version}")
        dlg.geometry("460x430")
        dlg.resizable(False, False)
        dlg.transient(self.root)
        dlg.grab_set()
        self._apply_window_icon(dlg)

        cancel_dl = threading.Event()

        def _close_dlg() -> None:
            if self._update_downloading:
                cancel_dl.set()
            try:
                if dlg.winfo_exists():
                    dlg.destroy()
            except Exception:
                pass

        dlg.protocol("WM_DELETE_WINDOW", _close_dlg)

        wrap = ctk.CTkFrame(dlg, fg_color=("#F8FAFC", "#0B1120"), corner_radius=0)
        wrap.pack(fill="both", expand=True)

        hdr = ctk.CTkFrame(wrap, fg_color="#0F172A", corner_radius=0, height=54)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        ctk.CTkLabel(
            hdr,
            text=f"🔄 Pembaruan Tersedia: v{res.remote_version}",
            font=ctk.CTkFont("Segoe UI", 14, "bold"),
            text_color="#34D399",
        ).pack(side="left", padx=14)

        body = ctk.CTkFrame(wrap, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=16, pady=12)

        size_mb = f" ({res.asset_size / (1024 * 1024):.1f} MB)" if res.asset_size > 0 else ""
        ctk.CTkLabel(
            body,
            text=f"Versi terpasang: v{res.current_version}   ->   Versi terbaru: v{res.remote_version}{size_mb}",
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
            text_color=("#0F172A", "#F8FAFC"),
            anchor="w",
        ).pack(fill="x", pady=(0, 8))

        ctk.CTkLabel(
            body,
            text="Catatan Perubahan (Changelog):",
            font=ctk.CTkFont("Segoe UI", 10, "bold"),
            text_color=("#475569", "#94A3B8"),
            anchor="w",
        ).pack(fill="x", pady=(0, 4))

        log_box = ctk.CTkTextbox(
            body,
            height=165,
            font=ctk.CTkFont("Segoe UI", 10),
            fg_color=("#FFFFFF", "#1E293B"),
            border_width=1,
            border_color=("#CBD5E1", "#334155"),
            corner_radius=8,
            wrap="word",
        )
        log_box.pack(fill="x", pady=(0, 10))
        log_box.insert("1.0", res.changelog or "Peningkatan stabilitas dan perbaikan fitur terbaru.")
        log_box.configure(state="disabled")

        prog_bar = ctk.CTkProgressBar(body, height=10, corner_radius=5, progress_color="#0F766E")
        prog_bar.set(0)
        prog_bar.pack(fill="x", pady=(0, 4))

        lbl_dl = ctk.CTkLabel(
            body,
            text=(
                "Edisi Pribadi: perbarui lewat rebuild lokal (build_exe.py) agar edisi pribadi tetap terjaga."
                if self.IS_PERSONAL_EDITION
                else "Klik 'Unduh & Pasang Otomatis' — aplikasi akan memperbarui diri dan restart otomatis."
            ),
            font=ctk.CTkFont("Segoe UI", 10),
            text_color=("#475569", "#94A3B8"),
            anchor="w",
            wraplength=420,
            justify="left",
        )
        lbl_dl.pack(fill="x", pady=(0, 10))

        btn_row = ctk.CTkFrame(body, fg_color="transparent")
        btn_row.pack(fill="x")

        def _start_download() -> None:
            if self._update_downloading:
                return
            if self.active_worker and self.active_worker.is_alive():
                messagebox.showwarning("Bot Sedang Berjalan", "Hentikan (STOP) bot dulu sebelum memasang pembaruan.", parent=dlg)
                return
            if not res.download_url:
                webbrowser.open(res.release_url or RELEASES_PAGE_URL)
                return

            self._update_downloading = True
            cancel_dl.clear()
            btn_dl.configure(state="disabled", text="⏳ Mengunduh...")
            lbl_dl.configure(text="Memulai unduhan dari GitHub Releases...", text_color=("#0369A1", "#7DD3FC"))

            def _on_prog(pct: int, done_b: int, total_b: int) -> None:
                def _ui() -> None:
                    if not dlg.winfo_exists():
                        return
                    prog_bar.set(pct / 100.0)
                    done_mb = done_b / (1024 * 1024)
                    if total_b > 0:
                        tot_mb = total_b / (1024 * 1024)
                        lbl_dl.configure(text=f"Mengunduh pembaruan... {pct}% ({done_mb:.1f} / {tot_mb:.1f} MB)")
                    else:
                        lbl_dl.configure(text=f"Mengunduh pembaruan... {done_mb:.1f} MB")
                self.root.after(0, _ui)

            def _dl_worker() -> None:
                ok_dl, exe_file, msg_dl = download_update_exe(
                    download_url=res.download_url,
                    dest_dir=APP_DIR if getattr(sys, "frozen", False) else (APP_DIR / "updates"),
                    filename=f"Siskeudes_AutoBot_Pro_v{res.remote_version}.exe.new",
                    on_progress=_on_prog,
                    cancel_event=cancel_dl,
                )

                def _finish_dl() -> None:
                    self._update_downloading = False
                    if not dlg.winfo_exists():
                        return
                    if not ok_dl or exe_file is None:
                        btn_dl.configure(state="normal", text="⬇ Unduh & Pasang Otomatis")
                        lbl_dl.configure(text=msg_dl, text_color=("#DC2626", "#FCA5A5"))
                        messagebox.showerror("Unduhan Gagal", msg_dl, parent=dlg)
                        return

                    ok_apply, should_exit, msg_apply = apply_windows_self_update(exe_file)
                    if not ok_apply:
                        btn_dl.configure(state="normal", text="⬇ Unduh & Pasang Otomatis")
                        lbl_dl.configure(text=msg_apply, text_color=("#DC2626", "#FCA5A5"))
                        messagebox.showerror("Gagal Memasang", msg_apply, parent=dlg)
                        return

                    messagebox.showinfo("Pembaruan Siap!", msg_apply, parent=dlg)
                    dlg.destroy()
                    if should_exit:
                        self.root.destroy()
                        os._exit(0)
                    else:
                        try:
                            os.startfile(str(exe_file.parent))
                        except Exception:
                            pass

                self.root.after(0, _finish_dl)

            threading.Thread(target=_dl_worker, daemon=True).start()

        btn_dl = ctk.CTkButton(
            btn_row,
            text="🌐 Buka Halaman Rilis" if self.IS_PERSONAL_EDITION else "⬇ Unduh & Pasang Otomatis",
            command=(lambda: webbrowser.open(res.release_url or RELEASES_PAGE_URL)) if self.IS_PERSONAL_EDITION else _start_download,
            height=36,
            corner_radius=8,
            fg_color="#16A34A",
            hover_color="#15803D",
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
        )
        btn_dl.pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkButton(
            btn_row,
            text="Nanti Saja",
            command=_close_dlg,
            width=105,
            height=36,
            corner_radius=8,
            fg_color=("#CBD5E1", "#334155"),
            hover_color=("#94A3B8", "#475569"),
            text_color=("#0F172A", "#F8FAFC"),
            font=ctk.CTkFont("Segoe UI", 11, "bold"),
        ).pack(side="right")

    # =========================================================================
    # SHARED HELPERS & LOGGING
    # =========================================================================
    def _append_log(self, target: str, msg: str) -> None:
        ts = time.strftime("%H:%M:%S")
        line = f"[{ts}] {msg}"
        if self.log_file_path:
            try:
                with self.log_file_path.open("a", encoding="utf-8") as f:
                    f.write(line + "\n")
            except Exception:
                pass

        box = self.txt_in_log if target == "input" else self.txt_pr_log

        def _ui():
            try:
                box.configure(state="normal")
                box.insert("end", line + "\n")
                box.see("end")
                box.configure(state="disabled")
            except Exception:
                pass

        self.root.after(0, _ui)

    def check_siskeudes_all(self) -> None:
        # Check Auto-Input status
        d_in = SiskeudesDriver()
        ok_in, msg_in = d_in.preflight_check()
        self.lbl_in_status.configure(
            text=f"● {msg_in}",
            text_color=("#166534", "#86EFAC") if ok_in else ("#991B1B", "#FCA5A5"),
        )

        # Check Auto-Print status
        d_pr = SiskeudesPrintDriver()
        ok_pr, msg_pr, _ = d_pr.preflight_check()
        self.lbl_pr_status.configure(
            text=f"● {msg_pr}",
            text_color=("#166534", "#86EFAC") if ok_pr else ("#991B1B", "#FCA5A5"),
        )

    def toggle_pause(self) -> None:
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.btn_in_pause.configure(text="⏸ Pause")
            self.btn_pr_pause.configure(text="⏸ Pause")
            if self.active_module:
                self._append_log(self.active_module, "Bot DILANJUTKAN oleh pengguna.")
        else:
            self.pause_event.set()
            self.btn_in_pause.configure(text="▶ Lanjut")
            self.btn_pr_pause.configure(text="▶ Lanjut")
            if self.active_module:
                self._append_log(self.active_module, "Bot di-PAUSE. Klik 'Lanjut' untuk meneruskan atau 'Stop' untuk berhenti.")

    def stop_active_bot(self) -> None:
        self.stop_event.set()
        self.pause_event.clear()
        if self.active_module:
            self._append_log(self.active_module, "Permintaan STOP DARURAT dikirim...")

    # =========================================================================
    # AUTO-INPUT ACTIONS & WORKER
    # =========================================================================
    def browse_excel(self) -> None:
        p = filedialog.askopenfilename(
            title="Pilih File Excel Data Bukti Pengeluaran",
            initialdir=str(APP_DIR),
            filetypes=[("Excel Workbook", "*.xlsx"), ("All Files", "*.*")],
        )
        if p:
            self.excel_path.set(p)
            self.reload_excel()

    def create_new_template(self) -> None:
        p = filedialog.asksaveasfilename(
            title="Simpan Template Excel Baru",
            initialdir=str(APP_DIR),
            initialfile="Template_Bukti_Pengeluaran_Siskeudes.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not p:
            return
        try:
            created = create_template(p, default_date=self.default_date.get().strip() or None)
            self.excel_path.set(str(created))
            self.reload_excel(silent=True)
            self._append_log("input", f"Template Excel dibuat: {created.name}")
            if messagebox.askyesno("Template Dibuat", f"Template berhasil dibuat:\n{created}\n\nBuka di Excel sekarang?"):
                os.startfile(str(created))
        except Exception as exc:
            messagebox.showerror("Gagal Membuat Template", str(exc))

    def open_excel_file(self) -> None:
        p = Path(self.excel_path.get().strip())
        if not p.exists():
            messagebox.showwarning("File Tidak Ada", "Pilih file Excel atau klik '+ Template Baru' dulu.")
            return
        try:
            os.startfile(str(p))
        except Exception as exc:
            messagebox.showerror("Gagal Membuka Excel", str(exc))

    def reload_excel(self, silent: bool = False) -> None:
        p = Path(self.excel_path.get().strip())
        if not p.exists():
            if not silent:
                messagebox.showwarning("File Tidak Ditemukan", f"File tidak ada:\n{p}")
            return
        try:
            rows, warnings = load_input_rows(p)
        except Exception as exc:
            if not silent:
                messagebox.showerror("Gagal Membaca Excel", str(exc))
            self._append_log("input", f"Gagal membaca Excel: {exc}")
            return

        self.input_rows = rows
        for item in self.in_tree.get_children():
            self.in_tree.delete(item)
        for r in rows:
            self.in_tree.insert(
                "",
                "end",
                iid=str(r.excel_row),
                values=(r.excel_row, r.nama_penerima, f"{r.nilai:,.0f}".replace(",", "."), r.uraian[:55], r.status or "BELUM"),
            )

        done_cnt = sum(1 for r in rows if r.is_done)
        pending_cnt = len(rows) - done_cnt
        self.lbl_excel_counts.configure(text=f"Total: {len(rows)}  •  Belum: {pending_cnt}  •  Sukses: {done_cnt}")
        self._append_log("input", f"Excel dimuat: {p.name} ({len(rows)} valid, {pending_cnt} belum, {done_cnt} SUKSES).")
        for w in warnings[:8]:
            self._append_log("input", f"Peringatan Excel: {w}")

    def start_input_bot(self) -> None:
        if self.active_worker and self.active_worker.is_alive():
            return

        excel_file = Path(self.excel_path.get().strip())
        if not excel_file.exists():
            messagebox.showwarning("Excel Belum Dipilih", "Pilih file Excel terlebih dahulu.")
            return

        tgl = self.default_date.get().strip()
        if not re.match(r"^\d{2}/\d{2}/\d{4}$", tgl):
            messagebox.showerror("Format Tanggal Salah", "Tanggal Default harus berformat DD/MM/YYYY (contoh: 03/12/2026).")
            return
        try:
            dt.datetime.strptime(tgl, "%d/%m/%Y")
        except ValueError:
            messagebox.showerror("Tanggal Tidak Valid", f"Tanggal '{tgl}' tidak valid.")
            return

        self.reload_excel(silent=True)
        pending = [r for r in self.input_rows if not r.is_done]
        if not pending:
            messagebox.showinfo("Selesai", "Semua baris pada file Excel ini sudah berstatus SUKSES!")
            return

        dry_run = self.input_dry_run.get()
        if not dry_run:
            ok_w, msg_w = check_excel_writable(excel_file)
            if not ok_w:
                messagebox.showwarning("File Excel Sedang Terbuka", msg_w)
                return

        ok_s, msg_s = SiskeudesDriver().preflight_check()
        if not ok_s:
            self.check_siskeudes_all()
            messagebox.showwarning("Siskeudes Belum Siap", msg_s)
            return

        if dry_run:
            r0 = pending[0]
            prompt = (
                "MODE SIMULASI (AMAN — TANPA KLIK SIMPAN)\n\n"
                f"Menguji 1 baris pertama (Baris Excel {r0.excel_row}):\n"
                f"• Tanggal  : {r0.tanggal or tgl}\n"
                f"• Uraian   : {r0.uraian}\n"
                f"• Penerima : {r0.nama_penerima}\n"
                f"• Nilai    : Rp {r0.nilai:,.0f}\n\n"
                "Lepaskan mouse & keyboard. Tekan ESC kapan saja untuk stop.\nLanjutkan?"
            )
        else:
            prompt = (
                f"MODE INPUT SUNGGUHAN — {len(pending)} BARIS AKAN DISIMPAN\n\n"
                f"• File Excel      : {excel_file.name}\n"
                f"• Tanggal Default : {tgl}\n"
                f"• Kecepatan       : {self.speed_var.get()}\n"
                f"• Jika tak ketemu : {self.missing_action_var.get()}\n\n"
                "JANGAN gerakkan mouse/keyboard saat bot berjalan.\n"
                "Tekan ESC kapan saja untuk STOP DARURAT.\n\nMulai sekarang?"
            )
        if not messagebox.askyesno("Konfirmasi Auto-Input", prompt):
            return

        LOG_DIR.mkdir(parents=True, exist_ok=True)
        self.log_file_path = LOG_DIR / f"input_{time.strftime('%Y%m%d_%H%M%S')}.log"
        self.stop_event.clear()
        self.pause_event.clear()
        self.active_module = "input"

        self.btn_in_start.configure(state="disabled")
        self.btn_in_pause.configure(state="normal", text="⏸ Pause")
        self.btn_in_stop.configure(state="normal")
        self.in_progress.set(0)
        self._switch_input_subtab("Log Aktivitas")

        targets = [pending[0]] if dry_run else pending
        self.active_worker = threading.Thread(
            target=self._run_input_worker,
            args=(excel_file, targets, tgl, dry_run),
            daemon=True,
        )
        self.active_worker.start()

    def _run_input_worker(self, excel_file: Path, targets: list[InputRow], tgl_default: str, dry_run: bool) -> None:
        speed = SPEED_PROFILES.get(self.speed_var.get(), SPEED_PROFILES["Normal (Disarankan - Online)"])
        strict_name = self.match_mode_var.get().startswith("Persis")
        missing_mode = "pause" if "Berhenti" in self.missing_action_var.get() else "skip"
        driver = SiskeudesDriver(
            stop_event=self.stop_event,
            pause_event=self.pause_event,
            log_cb=lambda m: self._append_log("input", m),
            speed=speed,
        )

        sukses = missing = errors = 0
        total = len(targets)
        self._append_log("input", "=" * 52)
        self._append_log("input", f"MULAI ({'SIMULASI 1 BARIS' if dry_run else f'{total} BARIS'}) — Jeda: {speed.name}")
        self._append_log("input", "Mulai dalam 2 detik... lepaskan mouse & keyboard.")

        try:
            driver._sleep(2.0)
            for idx, row in enumerate(targets, start=1):
                driver._guard()
                tgl_use = row.tanggal or tgl_default
                nilai_str = format_nilai_for_siskeudes_typing(row.nilai)
                self._append_log("input", f"[{idx}/{total}] Row {row.excel_row}: {row.nama_penerima} | Rp {row.nilai:,.0f} | {tgl_use}")
                self._update_in_tree(row.excel_row, "PROSES...")

                res = driver.input_single_row(
                    tanggal=tgl_use,
                    uraian=row.uraian,
                    nilai_str=nilai_str,
                    nilai_float=row.nilai,
                    nama_penerima=row.nama_penerima,
                    no_rekening_opsional=row.no_rekening_opsional,
                    strict_name=strict_name,
                    on_missing_penerima=missing_mode,
                    dry_run=dry_run,
                )
                self._update_in_tree(row.excel_row, res.status)

                if res.status == "SUKSES":
                    sukses += 1
                    self._append_log("input", f"   -> SUKSES! {res.no_bukti} | {res.nama_terpilih} ({res.rek_terpilih})")
                elif res.status == "SIMULASI":
                    self._append_log("input", f"   -> SIMULASI SELESAI! {res.no_bukti} | {res.nama_terpilih} ({res.rek_terpilih})")
                elif "BELUM TERDAFTAR" in res.status:
                    missing += 1
                    self._append_log("input", f"   -> {res.status}: {res.catatan}")
                else:
                    errors += 1
                    self._append_log("input", f"   -> ERROR: {res.catatan}")

                if not dry_run:
                    try:
                        update_row_result(
                            excel_file,
                            row.excel_row,
                            status=res.status,
                            no_bukti=res.no_bukti,
                            nama_terpilih=res.nama_terpilih,
                            rek_terpilih=res.rek_terpilih,
                            catatan=res.catatan,
                        )
                    except Exception as exc:
                        self._append_log("input", f"   [PERINGATAN] Gagal simpan status ke Excel: {exc}")

                frac = idx / max(1, total)
                summary = f"Progres: {idx}/{total} • Sukses: {sukses} • Belum Terdaftar: {missing} • Error: {errors}"
                self.root.after(0, lambda f=frac, s=summary: (self.in_progress.set(f), self.lbl_in_prog.configure(text=s)))

                if res.status == "PENERIMA BELUM TERDAFTAR (PAUSED)":
                    break
        except BotStoppedError as exc:
            self._append_log("input", str(exc))
        except SiskeudesPopupError as exc:
            self._append_log("input", f"STOP OTOMATIS — {exc}")
            self.root.after(0, lambda m=str(exc): messagebox.showwarning("Pesan dari Siskeudes", m))
        except (SiskeudesNotReadyError, TimeoutError) as exc:
            self._append_log("input", f"STOP — {exc}")
            self.root.after(0, lambda m=str(exc): messagebox.showerror("Bot Berhenti", m))
        except Exception as exc:
            self._append_log("input", f"ERROR TAK TERDUGA: {exc}")
            self.root.after(0, lambda m=str(exc): messagebox.showerror("Error", m))
        finally:
            final_msg = (
                "SIMULASI SELESAI — cek layar Siskeudes (belum diklik Simpan)."
                if dry_run
                else f"SELESAI! Sukses: {sukses} • Belum Terdaftar: {missing} • Error: {errors}"
            )
            self._append_log("input", final_msg)
            self.root.after(0, self._finish_input_ui, final_msg, 0 if dry_run else sukses)

    def _update_in_tree(self, excel_row: int, status: str) -> None:
        def _upd():
            iid = str(excel_row)
            if self.in_tree.exists(iid):
                vals = list(self.in_tree.item(iid, "values"))
                vals[4] = status
                self.in_tree.item(iid, values=vals)
                self.in_tree.see(iid)
        self.root.after(0, _upd)

    def _finish_input_ui(self, msg: str, sukses_count: int = 0) -> None:
        self.active_module = None
        self.btn_in_start.configure(state="normal")
        self.btn_in_pause.configure(state="disabled", text="⏸ Pause")
        self.btn_in_stop.configure(state="disabled")
        self.lbl_in_prog.configure(text=msg)
        self._refresh_input_start_btn()
        if self.excel_path.get() and Path(self.excel_path.get()).exists():
            self.reload_excel(silent=True)
        self.check_siskeudes_all()
        if sukses_count > 0:
            self._session_completed_items += sukses_count
            self._session_completed_kind = "bukti pengeluaran"
            if not self.IS_PERSONAL_EDITION and not self._donation_shown_this_session:
                self.root.after(
                    450,
                    lambda c=sukses_count: self._open_donation_dialog(mode="done", item_count=c, item_kind="bukti pengeluaran"),
                )

    # =========================================================================
    # AUTO-PRINT ACTIONS & WORKER
    # =========================================================================
    def reset_today_print_history(self) -> None:
        csv_p = today_print_csv()
        if not csv_p.exists():
            messagebox.showinfo("Info", "Belum ada riwayat cetak hari ini.")
            return
        if messagebox.askyesno("Reset Riwayat Cetak", "Hapus riwayat 'sudah tercetak hari ini' agar semua kuitansi bisa dicetak ulang?"):
            try:
                csv_p.unlink()
                self._append_log("print", "Riwayat cetak hari ini telah di-reset.")
            except Exception as exc:
                messagebox.showerror("Gagal Reset", str(exc))

    def start_print_bot(self) -> None:
        if self.active_worker and self.active_worker.is_alive():
            return

        try:
            max_count = int(self.print_max_count.get().strip())
            copies = int(self.print_copies.get().strip())
            delay_sec = float(self.print_delay_sec.get().strip().replace(",", "."))
            pause_every = int(self.print_pause_every.get().strip())
            if max_count < 0 or copies < 1 or copies > 20 or delay_sec < 0.5 or pause_every < 0:
                raise ValueError()
        except ValueError:
            messagebox.showerror("Pengaturan Tidak Valid", "Pastikan Batas, Rangkap (1-20), Jeda (>=0.5), dan Pause berupa angka valid.")
            return

        ok, msg, info = SiskeudesPrintDriver().preflight_check()
        if not ok:
            self.check_siskeudes_all()
            messagebox.showwarning("Siskeudes Belum Siap", msg)
            return

        dry_run = self.print_dry_run.get()
        start_top = "paling atas" in self.print_start_mode.get().lower()
        aktif_no = info.no_bukti if info else "-"
        aktif_nama = info.penerima if info else "-"

        if dry_run:
            prompt = (
                "MODE SIMULASI CETAK (AMAN — TANPA BUANG KERTAS)\n\n"
                f"Baris aktif: {aktif_no} ({aktif_nama})\n\n"
                "Bot akan menguji alur penuh: Cetak -> Yes -> Preview -> Printer -> Cancel -> Close.\n"
                "Lepaskan mouse & keyboard. Tekan ESC kapan saja untuk stop.\nLanjutkan?"
            )
        else:
            batas_txt = "SEMUA sampai baris terakhir" if max_count == 0 else f"Maksimal {max_count} kuitansi"
            mulai_txt = "Baris paling atas (No. 1)" if start_top else f"Baris aktif ({aktif_no})"
            prompt = (
                "MODE CETAK SUNGGUHAN KE PRINTER!\n\n"
                f"• Mulai dari   : {mulai_txt}\n"
                f"• Jumlah cetak : {batas_txt}\n"
                f"• Rangkap      : {copies} lembar\n"
                f"• Jeda printer : {delay_sec:g} detik\n"
                f"• Pause tiap   : {'Tidak pause' if pause_every == 0 else f'{pause_every} lembar'}\n\n"
                "Pastikan printer menyala & kertas cukup. Tekan ESC kapan saja untuk STOP DARURAT.\nMulai cetak?"
            )
        if not messagebox.askyesno("Konfirmasi Auto-Cetak", prompt):
            return

        LOG_DIR.mkdir(parents=True, exist_ok=True)
        self.log_file_path = LOG_DIR / f"cetak_{time.strftime('%Y%m%d_%H%M%S')}.log"
        self.stop_event.clear()
        self.pause_event.clear()
        self.active_module = "print"

        for item in self.pr_tree.get_children():
            self.pr_tree.delete(item)

        self.btn_pr_start.configure(state="disabled")
        self.btn_pr_pause.configure(state="normal", text="⏸ Pause")
        self.btn_pr_stop.configure(state="normal")
        self._switch_print_subtab("Log Cetak")

        self.active_worker = threading.Thread(
            target=self._run_print_worker,
            args=(start_top, max_count, copies, delay_sec, pause_every, self.print_skip_printed.get(), dry_run),
            daemon=True,
        )
        self.active_worker.start()

    def _add_pr_tree(self, seq: int, nb: str, nama: str, nilai: str, status: str) -> None:
        def _ins():
            iid = f"p_{seq}"
            if self.pr_tree.exists(iid):
                self.pr_tree.item(iid, values=(seq, nb, nama, nilai, status))
            else:
                self.pr_tree.insert("", "end", iid=iid, values=(seq, nb, nama, nilai, status))
            self.pr_tree.see(iid)
        self.root.after(0, _ins)

    def _run_print_worker(
        self,
        start_top: bool,
        max_count: int,
        copies: int,
        delay_sec: float,
        pause_every: int,
        skip_printed: bool,
        dry_run: bool,
    ) -> None:
        driver = SiskeudesPrintDriver(
            stop_event=self.stop_event,
            pause_event=self.pause_event,
            log_cb=lambda m: self._append_log("print", m),
        )
        csv_p = today_print_csv()
        printed_set = load_printed_today(csv_p) if (skip_printed and not dry_run) else set()
        session_seen: set[str] = set()
        printed_cnt = skipped_cnt = seq = 0

        self._append_log("print", "=" * 52)
        self._append_log("print", f"MULAI CETAK ({'SIMULASI 1 KUITANSI' if dry_run else 'CETAK SUNGGUHAN'})")
        self._append_log("print", "Mulai dalam 2 detik... lepaskan mouse & keyboard.")

        try:
            driver._sleep(2.0)
            if start_top and not dry_run:
                self._append_log("print", "Menggeser tabel ke baris paling atas (No. 1)...")
                first = driver.move_to_first_row()
                self._append_log("print", f"Posisi awal: {first.no_bukti} ({first.penerima})")

            while True:
                driver._guard()
                info = driver.read_current_receipt()
                if not info.no_bukti or info.no_bukti in session_seen:
                    break
                session_seen.add(info.no_bukti)
                seq += 1

                if not dry_run and skip_printed and info.no_bukti in printed_set:
                    skipped_cnt += 1
                    self._add_pr_tree(seq, info.no_bukti, info.penerima, info.nilai, "DILEWATI")
                    self._append_log("print", f"[{seq}] {info.no_bukti} ({info.penerima}) — DILEWATI (sudah tercetak hari ini).")
                else:
                    self._add_pr_tree(seq, info.no_bukti, info.penerima, info.nilai, "MENCETAK...")
                    self._append_log("print", f"[{seq}] {info.no_bukti} | {info.penerima} | Rp {info.nilai}")
                    res = driver.print_current_receipt(copies=copies, dry_run=dry_run)
                    self._add_pr_tree(seq, info.no_bukti, info.penerima, info.nilai, res.status)

                    if res.status == "TERCETAK":
                        printed_cnt += 1
                        printed_set.add(info.no_bukti)
                        append_print_csv(csv_p, info.no_bukti, info.penerima, info.nilai, info.uraian, "TERCETAK", res.printer_name, res.catatan)
                        self._append_log("print", f"   -> TERCETAK! {res.catatan}")
                    elif res.status == "SIMULASI":
                        self._append_log("print", f"   -> {res.catatan}")
                        break
                    else:
                        self._append_log("print", f"   -> {res.status}: {res.catatan}")
                        break

                prog_txt = f"Tercetak sesi ini: {printed_cnt} • Dilewati: {skipped_cnt} • Terakhir: {info.no_bukti}"
                self.root.after(0, lambda t=prog_txt: self.lbl_pr_prog.configure(text=t))

                if not dry_run and max_count > 0 and printed_cnt >= max_count:
                    self._append_log("print", f"Target batas cetak ({max_count} kuitansi) tercapai!")
                    break

                moved, nxt = driver.move_to_next_row(info.no_bukti)
                if not moved:
                    self._append_log("print", "Sudah sampai baris TERAKHIR di SPP ini — selesai!")
                    break

                if not dry_run and pause_every > 0 and printed_cnt > 0 and (printed_cnt % pause_every == 0):
                    self.pause_event.set()
                    self.root.after(0, lambda: self.btn_pr_pause.configure(text="▶ Lanjut"))
                    self._append_log("print", f"AUTO-PAUSE setelah {printed_cnt} kuitansi — cek kertas lalu klik Lanjut.")
                    self.root.after(
                        0,
                        lambda pc=printed_cnt: messagebox.showinfo(
                            "Auto-Pause Cek Kertas",
                            f"Sudah mencetak {pc} kuitansi.\n\nCek/tambah kertas printer lalu klik '▶ Lanjut' di aplikasi.",
                        ),
                    )
                    driver._guard()

                if not dry_run:
                    self._append_log("print", f"   Jeda printer {delay_sec:g} detik sebelum {nxt.no_bukti}...")
                    driver._sleep(delay_sec)

        except PrintBotStoppedError as exc:
            self._append_log("print", str(exc))
        except (PrintNotReadyError, TimeoutError) as exc:
            self._append_log("print", f"STOP — {exc}")
            self.root.after(0, lambda m=str(exc): messagebox.showerror("Bot Cetak Berhenti", m))
        except Exception as exc:
            self._append_log("print", f"ERROR TAK TERDUGA: {exc}")
            self.root.after(0, lambda m=str(exc): messagebox.showerror("Error", m))
        finally:
            final_txt = (
                "SIMULASI CETAK SELESAI (tidak ada kertas dicetak)."
                if dry_run
                else f"SELESAI! Tercetak: {printed_cnt} kuitansi • Dilewati: {skipped_cnt}"
            )
            self._append_log("print", final_txt)
            self.root.after(0, self._finish_print_ui, final_txt, 0 if dry_run else printed_cnt)

    def _finish_print_ui(self, msg: str, printed_count: int = 0) -> None:
        self.active_module = None
        self.btn_pr_start.configure(state="normal")
        self.btn_pr_pause.configure(state="disabled", text="⏸ Pause")
        self.btn_pr_stop.configure(state="disabled")
        self.lbl_pr_prog.configure(text=msg)
        self._refresh_print_start_btn()
        self.check_siskeudes_all()
        if printed_count > 0:
            self._session_completed_items += printed_count
            self._session_completed_kind = "kuitansi"
            if not self.IS_PERSONAL_EDITION and not self._donation_shown_this_session:
                self.root.after(
                    450,
                    lambda c=printed_count: self._open_donation_dialog(mode="done", item_count=c, item_kind="kuitansi"),
                )


def main() -> None:
    try:
        root = ctk.CTk()
        SiskeudesAutoBotProApp(root)
        root.mainloop()
    except Exception as exc:
        import traceback
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        err_file = LOG_DIR / "pro_startup_error.log"
        err_file.write_text(traceback.format_exc(), encoding="utf-8")
        try:
            r = tk.Tk()
            r.withdraw()
            messagebox.showerror(f"Gagal Menjalankan {APP_NAME}", f"Terjadi error:\n{exc}\n\nDetail: {err_file}")
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
