"""
Desktop GUI for Bot Auto-Input Bukti Pengeluaran Siskeudes 2026 (v2.09).
Positioned cleanly on the left side of the screen so it sits beside Siskeudes without overlapping.
"""

from __future__ import annotations

import datetime as dt
import os
import re
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

from excel_template import (
    InputRow,
    check_excel_writable,
    create_template,
    format_nilai_for_siskeudes_typing,
    load_input_rows,
    update_row_result,
)
from siskeudes_driver import (
    SPEED_PROFILES,
    BotStoppedError,
    SiskeudesDriver,
    SiskeudesNotReadyError,
    SiskeudesPopupError,
)

BASE_DIR = Path(__file__).parent
DEFAULT_TEMPLATE_PATH = BASE_DIR / "Template_Bukti_Pengeluaran_Siskeudes.xlsx"
LOG_DIR = BASE_DIR / "logs"


class SiskeudesBotApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Bot Auto-Input Siskeudes 2026 — Bukti Pengeluaran")
        # Place neatly on the left side (TFormMenuSPP opens around x=598..1321)
        self.root.geometry("560x670+12+16")
        self.root.minsize(520, 560)
        self.root.configure(bg="#F8FAFC")

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background="#F8FAFC")
        style.configure("Card.TLabelframe", background="#FFFFFF", borderwidth=1, relief="solid")
        style.configure("Card.TLabelframe.Label", background="#FFFFFF", foreground="#1E3A8A", font=("Segoe UI", 9, "bold"))
        style.configure("TLabel", background="#FFFFFF", foreground="#0F172A", font=("Segoe UI", 9))
        style.configure("Muted.TLabel", background="#FFFFFF", foreground="#475569", font=("Segoe UI", 8))
        style.configure("TCheckbutton", background="#FFFFFF", font=("Segoe UI", 9, "bold"))

        # State
        self.excel_path = tk.StringVar(value=str(DEFAULT_TEMPLATE_PATH) if DEFAULT_TEMPLATE_PATH.exists() else "")
        self.default_date = tk.StringVar(value=dt.date.today().strftime("%d/%m/%Y"))
        self.speed_var = tk.StringVar(value="Normal (Disarankan - Online)")
        self.match_mode_var = tk.StringVar(value="Persis (Aman - Disarankan)")
        self.missing_action_var = tk.StringVar(value="Batal & Lewati (Tandai di Excel)")
        self.dry_run_var = tk.BooleanVar(value=True)
        self.topmost_var = tk.BooleanVar(value=False)

        self.rows: list[InputRow] = []
        self.worker_thread: threading.Thread | None = None
        self.stop_event = threading.Event()
        self.pause_event = threading.Event()
        self.log_file_path: Path | None = None

        self._build_ui()
        self.dry_run_var.trace_add("write", lambda *_: self._refresh_start_button_label())
        self._refresh_start_button_label()

        if self.excel_path.get() and Path(self.excel_path.get()).exists():
            self.reload_excel(silent=True)

        self.root.after(400, self.check_siskeudes)

    def _build_ui(self) -> None:
        outer = tk.Frame(self.root, bg="#F8FAFC", padx=10, pady=8)
        outer.pack(fill="both", expand=True)

        # Header banner
        banner = tk.Frame(outer, bg="#1E3A8A", padx=10, pady=6)
        banner.pack(side="top", fill="x", pady=(0, 5))
        tk.Label(
            banner,
            text="BOT AUTO-INPUT BUKTI PENGELUARAN SISKEUDES 2026",
            bg="#1E3A8A",
            fg="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w")
        tk.Label(
            banner,
            text="Form: SPP Definitif -> Bukti Pengeluaran  |  Stop Darurat: tekan tombol ESC kapan saja",
            bg="#1E3A8A",
            fg="#BFDBFE",
            font=("Segoe UI", 8),
        ).pack(anchor="w")

        # Pack bottom action buttons & progress bar FIRST so they are ALWAYS visible regardless of screen height/DPI!
        btn_bar = tk.Frame(outer, bg="#F8FAFC")
        btn_bar.pack(side="bottom", fill="x", pady=(4, 0))

        self.btn_start = tk.Button(
            btn_bar,
            text="▶ TES 1 BARIS (SIMULASI)",
            command=self.start_bot,
            bg="#16A34A",
            fg="#FFFFFF",
            activebackground="#15803D",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 10, "bold"),
            pady=8,
            cursor="hand2",
        )
        self.btn_start.pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.btn_pause = tk.Button(
            btn_bar,
            text="⏸ PAUSE",
            command=self.toggle_pause,
            bg="#D97706",
            fg="#FFFFFF",
            activebackground="#B45309",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8,
            state="disabled",
            cursor="hand2",
        )
        self.btn_pause.pack(side="left", padx=(0, 6))

        self.btn_stop = tk.Button(
            btn_bar,
            text="■ STOP (ESC)",
            command=self.stop_bot,
            bg="#DC2626",
            fg="#FFFFFF",
            activebackground="#B91C1C",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=8,
            state="disabled",
            cursor="hand2",
        )
        self.btn_stop.pack(side="left")

        prog_frame = tk.Frame(outer, bg="#F8FAFC")
        prog_frame.pack(side="bottom", fill="x", pady=(4, 2))
        self.progress = ttk.Progressbar(prog_frame, mode="determinate")
        self.progress.pack(fill="x")
        self.lbl_prog = tk.Label(
            prog_frame,
            text="Siap dijalankan. (Tip: Tutup Microsoft Excel sebelum klik Mulai.)",
            bg="#F8FAFC",
            fg="#334155",
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.lbl_prog.pack(fill="x", pady=(2, 0))

        # Card 1: Siskeudes Connection Status
        c1 = ttk.LabelFrame(outer, text=" 1. Status Koneksi Siskeudes ", style="Card.TLabelframe", padding=6)
        c1.pack(fill="x", pady=(0, 4))

        row1 = tk.Frame(c1, bg="#FFFFFF")
        row1.pack(fill="x")
        self.lbl_status = tk.Label(
            row1,
            text="Belum dicek...",
            bg="#FEF3C7",
            fg="#92400E",
            font=("Segoe UI", 9, "bold"),
            padx=8,
            pady=4,
            anchor="w",
            justify="left",
            wraplength=410,
        )
        self.lbl_status.pack(side="left", fill="x", expand=True, padx=(0, 8))

        btn_check = tk.Button(
            row1,
            text="Cek Siskeudes",
            command=self.check_siskeudes,
            bg="#2563EB",
            fg="#FFFFFF",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=5,
            cursor="hand2",
        )
        btn_check.pack(side="right")

        # Card 2: Excel Data Source
        c2 = ttk.LabelFrame(outer, text=" 2. File Excel Data Input ", style="Card.TLabelframe", padding=8)
        c2.pack(fill="x", pady=(0, 6))

        r_path = tk.Frame(c2, bg="#FFFFFF")
        r_path.pack(fill="x", pady=(0, 6))
        ttk.Entry(r_path, textvariable=self.excel_path, font=("Segoe UI", 9)).pack(side="left", fill="x", expand=True, padx=(0, 6))
        tk.Button(
            r_path, text="Pilih Excel", command=self.browse_excel, bg="#0F766E", fg="#FFFFFF",
            relief="flat", font=("Segoe UI", 8, "bold"), padx=8, pady=4, cursor="hand2"
        ).pack(side="right")

        r_excel_btns = tk.Frame(c2, bg="#FFFFFF")
        r_excel_btns.pack(fill="x")
        tk.Button(
            r_excel_btns, text="Buat Template Baru", command=self.create_new_template, bg="#334155", fg="#FFFFFF",
            relief="flat", font=("Segoe UI", 8), padx=8, pady=3, cursor="hand2"
        ).pack(side="left", padx=(0, 6))
        tk.Button(
            r_excel_btns, text="Buka di Excel", command=self.open_excel_file, bg="#475569", fg="#FFFFFF",
            relief="flat", font=("Segoe UI", 8), padx=8, pady=3, cursor="hand2"
        ).pack(side="left", padx=(0, 6))
        tk.Button(
            r_excel_btns, text="Muat Ulang Data", command=self.reload_excel, bg="#0284C7", fg="#FFFFFF",
            relief="flat", font=("Segoe UI", 8, "bold"), padx=8, pady=3, cursor="hand2"
        ).pack(side="left")

        self.lbl_excel_summary = tk.Label(
            r_excel_btns,
            text="Belum ada data",
            bg="#FFFFFF",
            fg="#334155",
            font=("Segoe UI", 8, "bold"),
        )
        self.lbl_excel_summary.pack(side="right")

        # Card 3: Settings
        c3 = ttk.LabelFrame(outer, text=" 3. Pengaturan Input ", style="Card.TLabelframe", padding=8)
        c3.pack(fill="x", pady=(0, 6))

        grid = tk.Frame(c3, bg="#FFFFFF")
        grid.pack(fill="x")
        grid.columnconfigure(1, weight=1)

        ttk.Label(grid, text="Tanggal Default (DD/MM/YYYY):").grid(row=0, column=0, sticky="w", pady=2, padx=(0, 8))
        tgl_row = tk.Frame(grid, bg="#FFFFFF")
        tgl_row.grid(row=0, column=1, sticky="ew", pady=2)
        ttk.Entry(tgl_row, textvariable=self.default_date, width=14, font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Label(tgl_row, text="  (dipakai jika kolom Tanggal di Excel kosong)", style="Muted.TLabel").pack(side="left")

        ttk.Label(grid, text="Kecepatan / Jeda VPN:").grid(row=1, column=0, sticky="w", pady=2, padx=(0, 8))
        ttk.Combobox(
            grid,
            textvariable=self.speed_var,
            values=list(SPEED_PROFILES.keys()),
            state="readonly",
            font=("Segoe UI", 9),
        ).grid(row=1, column=1, sticky="ew", pady=2)

        ttk.Label(grid, text="Cocokkan Nama Penerima:").grid(row=2, column=0, sticky="w", pady=2, padx=(0, 8))
        ttk.Combobox(
            grid,
            textvariable=self.match_mode_var,
            values=["Persis (Aman - Disarankan)", "Sebagian Kata (Fleksibel)"],
            state="readonly",
            font=("Segoe UI", 9),
        ).grid(row=2, column=1, sticky="ew", pady=2)

        ttk.Label(grid, text="Jika Penerima Belum Terdaftar:").grid(row=3, column=0, sticky="w", pady=2, padx=(0, 8))
        ttk.Combobox(
            grid,
            textvariable=self.missing_action_var,
            values=["Batal & Lewati (Tandai di Excel)", "Berhenti (Pause di Baris Ini)"],
            state="readonly",
            font=("Segoe UI", 9),
        ).grid(row=3, column=1, sticky="ew", pady=2)

        chk_row = tk.Frame(c3, bg="#FFFFFF")
        chk_row.pack(fill="x", pady=(6, 0))
        tk.Checkbutton(
            chk_row,
            text="Mode Simulasi (Tes 1 baris pertama TANPA klik Simpan)",
            variable=self.dry_run_var,
            bg="#EFF6FF",
            fg="#1E40AF",
            activebackground="#EFF6FF",
            font=("Segoe UI", 9, "bold"),
            padx=6,
            pady=3,
        ).pack(side="left", fill="x", expand=True, anchor="w")

        tk.Checkbutton(
            chk_row,
            text="Always on Top",
            variable=self.topmost_var,
            command=lambda: self.root.attributes("-topmost", self.topmost_var.get()),
            bg="#FFFFFF",
            fg="#475569",
            font=("Segoe UI", 8),
        ).pack(side="right")

        # Card 4: Data Preview Table
        c4 = ttk.LabelFrame(outer, text=" 4. Preview Antrean Excel ", style="Card.TLabelframe", padding=4)
        c4.pack(fill="both", expand=True, pady=(0, 4))

        cols = ("baris", "penerima", "nilai", "uraian", "status")
        self.tree = ttk.Treeview(c4, columns=cols, show="headings", height=4)
        self.tree.heading("baris", text="Row")
        self.tree.heading("penerima", text="Nama Penerima")
        self.tree.heading("nilai", text="Nilai")
        self.tree.heading("uraian", text="Uraian")
        self.tree.heading("status", text="Status")

        self.tree.column("baris", width=40, anchor="center")
        self.tree.column("penerima", width=130, anchor="w")
        self.tree.column("nilai", width=80, anchor="e")
        self.tree.column("uraian", width=170, anchor="w")
        self.tree.column("status", width=95, anchor="center")

        sb = ttk.Scrollbar(c4, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        # Card 5: Live Log
        c5 = ttk.LabelFrame(outer, text=" 5. Log Aktivitas Real-Time ", style="Card.TLabelframe", padding=4)
        c5.pack(fill="both", expand=True, pady=(0, 2))

        self.txt_log = scrolledtext.ScrolledText(
            c5, height=5, font=("Consolas", 9), bg="#0F172A", fg="#E2E8F0", state="disabled", wrap="word"
        )
        self.txt_log.tag_config("ok", foreground="#4ADE80")
        self.txt_log.tag_config("warn", foreground="#FBBF24")
        self.txt_log.tag_config("err", foreground="#F87171")
        self.txt_log.tag_config("info", foreground="#93C5FD")
        self.txt_log.pack(fill="both", expand=True)

    def _refresh_start_button_label(self) -> None:
        if self.dry_run_var.get():
            self.btn_start.configure(text="▶ TES 1 BARIS (SIMULASI)", bg="#2563EB", activebackground="#1D4ED8")
        else:
            self.btn_start.configure(text="▶ MULAI INPUT SUNGGUHAN", bg="#16A34A", activebackground="#15803D")

    def log(self, msg: str, tag: str = "") -> None:
        ts = time.strftime("%H:%M:%S")
        line = f"[{ts}] {msg}"

        if self.log_file_path:
            try:
                with self.log_file_path.open("a", encoding="utf-8") as f:
                    f.write(line + "\n")
            except Exception:
                pass

        def _append():
            self.txt_log.configure(state="normal")
            if not tag:
                lower = msg.lower()
                if "sukses" in lower or "siap!" in lower:
                    use_tag = "ok"
                elif "belum terdaftar" in lower or "peringatan" in lower or "pause" in lower or "cek ulang" in lower:
                    use_tag = "warn"
                elif "error" in lower or "gagal" in lower or "stop" in lower or "dihentikan" in lower:
                    use_tag = "err"
                elif "simulasi" in lower:
                    use_tag = "info"
                else:
                    use_tag = ""
            else:
                use_tag = tag
            self.txt_log.insert("end", line + "\n", use_tag)
            self.txt_log.see("end")
            self.txt_log.configure(state="disabled")

        self.root.after(0, _append)

    def check_siskeudes(self) -> None:
        driver = SiskeudesDriver()
        ok, msg = driver.preflight_check()
        if ok:
            self.lbl_status.configure(text=msg, bg="#DCFCE7", fg="#166534")
            self.log(msg, "ok")
        else:
            self.lbl_status.configure(text=msg, bg="#FEE2E2", fg="#991B1B")
            self.log(f"Cek Siskeudes: {msg}", "warn")

    def browse_excel(self) -> None:
        path = filedialog.askopenfilename(
            title="Pilih File Excel Data Bukti Pengeluaran",
            initialdir=str(BASE_DIR),
            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")],
        )
        if path:
            self.excel_path.set(path)
            self.reload_excel()

    def create_new_template(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Simpan Template Excel Baru",
            initialdir=str(BASE_DIR),
            initialfile="Template_Bukti_Pengeluaran_Siskeudes.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            created = create_template(path, default_date=self.default_date.get().strip() or None)
            self.excel_path.set(str(created))
            self.reload_excel(silent=True)
            self.log(f"Template Excel baru berhasil dibuat: {created.name}", "ok")
            if messagebox.askyesno("Template Dibuat", f"Template berhasil dibuat:\n{created}\n\nBuka file Excel sekarang?"):
                os.startfile(str(created))
        except Exception as exc:
            messagebox.showerror("Gagal Membuat Template", str(exc))

    def open_excel_file(self) -> None:
        p = Path(self.excel_path.get().strip())
        if not p.exists():
            messagebox.showwarning("File Tidak Ada", "Pilih file Excel dulu atau klik 'Buat Template Baru'.")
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
            self.log(f"Gagal membaca Excel: {exc}", "err")
            return

        self.rows = rows
        for item in self.tree.get_children():
            self.tree.delete(item)
        for row in rows:
            self.tree.insert(
                "",
                "end",
                iid=str(row.excel_row),
                values=(
                    row.excel_row,
                    row.nama_penerima,
                    f"{row.nilai:,.0f}".replace(",", "."),
                    row.uraian[:55],
                    row.status or "BELUM",
                ),
            )

        done_cnt = sum(1 for r in rows if r.is_done)
        pending_cnt = len(rows) - done_cnt
        self.lbl_excel_summary.configure(text=f"Total: {len(rows)} | Belum: {pending_cnt} | Sukses: {done_cnt}")
        self.log(f"Excel dimuat: {p.name} ({len(rows)} baris valid, {pending_cnt} belum diinput, {done_cnt} sudah SUKSES).")
        for w in warnings[:10]:
            self.log(f"Peringatan Excel: {w}", "warn")

    def _validate_default_date(self) -> str | None:
        tgl = self.default_date.get().strip()
        if not re.match(r"^\d{2}/\d{2}/\d{4}$", tgl):
            messagebox.showerror("Format Tanggal Salah", "Tanggal Default harus berformat DD/MM/YYYY (contoh: 03/12/2026).")
            return None
        try:
            dt.datetime.strptime(tgl, "%d/%m/%Y")
        except ValueError:
            messagebox.showerror("Tanggal Tidak Valid", f"Tanggal '{tgl}' tidak valid di kalender.")
            return None
        return tgl

    def start_bot(self) -> None:
        if self.worker_thread and self.worker_thread.is_alive():
            return

        excel_file = Path(self.excel_path.get().strip())
        if not excel_file.exists():
            messagebox.showwarning("Excel Belum Dipilih", "Pilih file Excel terlebih dahulu.")
            return

        tgl_default = self._validate_default_date()
        if not tgl_default:
            return

        # Reload latest Excel contents before starting
        self.reload_excel(silent=True)
        pending_rows = [r for r in self.rows if not r.is_done]
        if not pending_rows:
            messagebox.showinfo("Selesai", "Semua baris di file Excel ini sudah berstatus SUKSES!")
            return

        dry_run = self.dry_run_var.get()

        # Check Excel is not locked by Microsoft Excel (required for saving statuses in real mode)
        if not dry_run:
            writable, wmsg = check_excel_writable(excel_file)
            if not writable:
                messagebox.showwarning("File Excel Sedang Terbuka", wmsg)
                return

        # Pre-flight check Siskeudes
        driver_check = SiskeudesDriver()
        ok, status_msg = driver_check.preflight_check()
        if not ok:
            self.lbl_status.configure(text=status_msg, bg="#FEE2E2", fg="#991B1B")
            messagebox.showwarning("Siskeudes Belum Siap", status_msg)
            return
        self.lbl_status.configure(text=status_msg, bg="#DCFCE7", fg="#166534")

        # Confirmation dialog
        if dry_run:
            first = pending_rows[0]
            confirm_msg = (
                "MODE SIMULASI (AMAN — TANPA KLIK SIMPAN)\n\n"
                f"Bot akan mengisi 1 baris pertama (Baris Excel {first.excel_row}):\n"
                f"• Tanggal  : {first.tanggal or tgl_default}\n"
                f"• Uraian   : {first.uraian}\n"
                f"• Penerima : {first.nama_penerima}\n"
                f"• Nilai    : Rp {first.nilai:,.0f}\n\n"
                "Bot akan BERHENTI sebelum klik Simpan supaya Anda bisa cek hasilnya.\n"
                "JANGAN gerakkan mouse/keyboard saat bot berjalan. Tekan ESC untuk stop darurat.\n\nLanjutkan?"
            )
        else:
            confirm_msg = (
                f"MODE INPUT SUNGGUHAN — {len(pending_rows)} BARIS AKAN DISIMPAN KE SISKEUDES\n\n"
                f"• File Excel      : {excel_file.name}\n"
                f"• Tanggal Default : {tgl_default}\n"
                f"• Kecepatan       : {self.speed_var.get()}\n"
                f"• Jika tak ketemu : {self.missing_action_var.get()}\n\n"
                "JANGAN sentuh mouse/keyboard selama bot berjalan.\n"
                "Tekan tombol ESC di keyboard kapan saja untuk STOP DARURAT.\n\nMulai sekarang?"
            )

        if not messagebox.askyesno("Konfirmasi Jalankan Bot", confirm_msg):
            return

        # Prepare log file & thread controls
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        self.log_file_path = LOG_DIR / f"bot_{time.strftime('%Y%m%d_%H%M%S')}.log"
        self.stop_event.clear()
        self.pause_event.clear()

        self.btn_start.configure(state="disabled")
        self.btn_pause.configure(state="normal", text="⏸ PAUSE")
        self.btn_stop.configure(state="normal")

        target_rows = [pending_rows[0]] if dry_run else pending_rows
        self.progress.configure(maximum=len(target_rows), value=0)

        self.worker_thread = threading.Thread(
            target=self._run_worker,
            args=(excel_file, target_rows, tgl_default, dry_run),
            daemon=True,
        )
        self.worker_thread.start()

    def toggle_pause(self) -> None:
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.btn_pause.configure(text="⏸ PAUSE")
            self.log("Bot DILANJUTKAN oleh pengguna.", "info")
        else:
            self.pause_event.set()
            self.btn_pause.configure(text="▶ LANJUT")
            self.log("Bot di-PAUSE. Klik 'LANJUT' untuk meneruskan atau 'STOP' untuk berhenti.", "warn")

    def stop_bot(self) -> None:
        self.stop_event.set()
        self.pause_event.clear()
        self.log("Permintaan STOP DARURAT dikirim...", "err")

    def _update_tree_status(self, excel_row: int, status: str) -> None:
        def _upd():
            iid = str(excel_row)
            if self.tree.exists(iid):
                vals = list(self.tree.item(iid, "values"))
                vals[4] = status
                self.tree.item(iid, values=vals)
                self.tree.see(iid)
        self.root.after(0, _upd)

    def _run_worker(self, excel_file: Path, target_rows: list[InputRow], tgl_default: str, dry_run: bool) -> None:
        speed = SPEED_PROFILES.get(self.speed_var.get(), SPEED_PROFILES["Normal (Disarankan - Online)"])
        strict_name = self.match_mode_var.get().startswith("Persis")
        missing_mode = "pause" if "Berhenti" in self.missing_action_var.get() else "skip"

        driver = SiskeudesDriver(
            stop_event=self.stop_event,
            pause_event=self.pause_event,
            log_cb=self.log,
            speed=speed,
        )

        sukses = 0
        belum_terdaftar = 0
        errors = 0

        self.log("=" * 56)
        self.log(f"MULAI ({'SIMULASI 1 BARIS' if dry_run else f'{len(target_rows)} BARIS'}) — Jeda: {speed.name}")
        self.log("Menghitung mundur 2 detik... lepaskan mouse & keyboard.")
        try:
            for sec in (2, 1):
                driver._sleep(1.0)
                self.log(f"  Mulai dalam {sec - 1}..." if sec == 1 else "  Siap...")
        except BotStoppedError as exc:
            self.log(str(exc), "err")
            self.root.after(0, self._finish_ui, "Dihentikan sebelum mulai.")
            return

        try:
            for idx, row in enumerate(target_rows, start=1):
                driver._guard()
                tgl_use = row.tanggal or tgl_default
                nilai_str = format_nilai_for_siskeudes_typing(row.nilai)

                self.log(
                    f"[{idx}/{len(target_rows)}] Baris {row.excel_row}: {row.nama_penerima} | "
                    f"Rp {row.nilai:,.0f} | Tgl {tgl_use}"
                )
                self._update_tree_status(row.excel_row, "PROSES...")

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

                self._update_tree_status(row.excel_row, res.status)

                if res.status == "SUKSES":
                    sukses += 1
                    self.log(
                        f"   -> SUKSES! No Bukti: {res.no_bukti} | Terpilih: {res.nama_terpilih} ({res.rek_terpilih})",
                        "ok",
                    )
                elif res.status == "SIMULASI":
                    self.log(f"   -> SIMULASI SELESAI! {res.catatan}", "info")
                    self.log(
                        f"      No Bukti: {res.no_bukti} | Penerima: {res.nama_terpilih} | Rek: {res.rek_terpilih}",
                        "info",
                    )
                elif "BELUM TERDAFTAR" in res.status:
                    belum_terdaftar += 1
                    self.log(f"   -> {res.status}: {res.catatan}", "warn")
                else:
                    errors += 1
                    self.log(f"   -> ERROR: {res.catatan}", "err")

                # Persist result immediately to Excel (skip write on dry_run to keep Excel untouched)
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
                    except Exception as save_exc:
                        self.log(f"   [PERINGATAN] Gagal menyimpan status ke Excel: {save_exc}", "err")

                summary_line = (
                    f"Progres: {idx}/{len(target_rows)} | Sukses: {sukses} | "
                    f"Belum Terdaftar: {belum_terdaftar} | Error: {errors}"
                )
                self.root.after(0, self._update_progress, idx, summary_line)

                # If user chose "Berhenti (Pause di Baris Ini)" when recipient missing -> stop batch cleanly here
                if res.status == "PENERIMA BELUM TERDAFTAR (PAUSED)":
                    self.log("Bot berhenti sesuai pengaturan karena penerima belum terdaftar di Siskeudes.", "warn")
                    break

        except BotStoppedError as exc:
            self.log(str(exc), "err")
        except SiskeudesPopupError as exc:
            self.log(f"STOP OTOMATIS — {exc}", "err")
            self.root.after(0, lambda m=str(exc): messagebox.showwarning("Pesan dari Siskeudes", m))
        except (SiskeudesNotReadyError, TimeoutError) as exc:
            self.log(f"STOP — {exc}", "err")
            self.root.after(0, lambda m=str(exc): messagebox.showerror("Bot Berhenti", m))
        except Exception as exc:
            self.log(f"ERROR TAK TERDUGA: {exc}", "err")
            self.root.after(0, lambda m=str(exc): messagebox.showerror("Error", m))
        finally:
            final_msg = (
                "SIMULASI SELESAI — cek layar Siskeudes (belum diklik Simpan)."
                if dry_run
                else f"SELESAI! Sukses: {sukses} | Belum Terdaftar: {belum_terdaftar} | Error: {errors}"
            )
            self.log(final_msg, "ok" if errors == 0 else "warn")
            self.root.after(0, self._finish_ui, final_msg)

    def _update_progress(self, value: int, text: str) -> None:
        self.progress.configure(value=value)
        self.lbl_prog.configure(text=text)

    def _finish_ui(self, final_msg: str) -> None:
        self.btn_start.configure(state="normal")
        self.btn_pause.configure(state="disabled", text="⏸ PAUSE")
        self.btn_stop.configure(state="disabled")
        self.lbl_prog.configure(text=final_msg)
        self._refresh_start_button_label()
        if self.excel_path.get() and Path(self.excel_path.get()).exists():
            self.reload_excel(silent=True)


def main() -> None:
    try:
        root = tk.Tk()
        SiskeudesBotApp(root)
        root.mainloop()
    except Exception as exc:
        import traceback
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        err_file = LOG_DIR / "startup_error.log"
        err_file.write_text(traceback.format_exc(), encoding="utf-8")
        try:
            r = tk.Tk()
            r.withdraw()
            messagebox.showerror("Gagal Menjalankan Bot", f"Terjadi error:\n{exc}\n\nDetail: {err_file}")
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
