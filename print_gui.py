"""
Desktop GUI for Bot #2: Auto-Cetak Kuitansi (Bukti Pengeluaran) dari SPP Siskeudes 2026.
Features:
- Bottom-pinned action buttons (always visible on any DPI/resolution).
- Placed at y=70 on the left so it never covers TppToolbar (y=23..50) or TFormMenuSPP (x=598..1321).
- Simulation mode (checks entire Cetak -> Yes -> Preview -> Print Dialog -> Cancel -> Close flow without wasting paper!).
- Anti double-print log (logs every printed No Bukti to CSV and optionally skips already-printed receipts).
- Configurable printer cooldown delay, copies per receipt, max count limit, and auto-pause every N sheets for paper refill!
"""

from __future__ import annotations

import csv
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import messagebox, scrolledtext, ttk

from print_driver import (
    PrintBotStoppedError,
    PrintNotReadyError,
    SiskeudesPrintDriver,
)

BASE_DIR = Path(__file__).parent
LOG_DIR = BASE_DIR / "logs"


def today_print_csv() -> Path:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    return LOG_DIR / f"riwayat_cetak_{time.strftime('%Y%m%d')}.csv"


def load_printed_today(csv_path: Path) -> set[str]:
    printed: set[str] = set()
    if not csv_path.exists():
        return printed
    try:
        with csv_path.open("r", encoding="utf-8", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
                if (row.get("status") or "").strip().upper() == "TERCETAK":
                    nb = (row.get("no_bukti") or "").strip()
                    if nb:
                        printed.add(nb)
    except Exception:
        pass
    return printed


def append_print_csv(csv_path: Path, no_bukti: str, penerima: str, nilai: str, uraian: str, status: str, printer: str, catatan: str) -> None:
    is_new = not csv_path.exists()
    with csv_path.open("a", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        if is_new:
            writer.writerow(["waktu", "no_bukti", "penerima", "nilai", "uraian", "status", "printer", "catatan"])
        writer.writerow([time.strftime("%Y-%m-%d %H:%M:%S"), no_bukti, penerima, nilai, uraian, status, printer, catatan])


class SiskeudesPrintBotApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Bot Auto-Cetak Kuitansi Siskeudes 2026")
        # Placed on the left below TppToolbar (y=70) so it never overlaps toolbar or TFormMenuSPP
        self.root.geometry("555x660+12+70")
        self.root.minsize(510, 560)
        self.root.configure(bg="#F8FAFC")

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TFrame", background="#F8FAFC")
        style.configure("Card.TLabelframe", background="#FFFFFF", borderwidth=1, relief="solid")
        style.configure("Card.TLabelframe.Label", background="#FFFFFF", foreground="#0F766E", font=("Segoe UI", 9, "bold"))
        style.configure("TLabel", background="#FFFFFF", foreground="#0F172A", font=("Segoe UI", 9))
        style.configure("Muted.TLabel", background="#FFFFFF", foreground="#475569", font=("Segoe UI", 8))

        # Settings variables
        self.start_mode_var = tk.StringVar(value="Baris yang sedang dipilih sekarang (Disarankan)")
        self.max_count_var = tk.StringVar(value="0")
        self.copies_var = tk.StringVar(value="1")
        self.delay_sec_var = tk.StringVar(value="3")
        self.pause_every_var = tk.StringVar(value="0")
        self.skip_printed_var = tk.BooleanVar(value=True)
        self.dry_run_var = tk.BooleanVar(value=True)

        self.worker_thread: threading.Thread | None = None
        self.stop_event = threading.Event()
        self.pause_event = threading.Event()
        self.log_file_path: Path | None = None

        self._build_ui()
        self.dry_run_var.trace_add("write", lambda *_: self._refresh_start_button())
        self._refresh_start_button()

        self.root.after(400, self.check_siskeudes)

    def _build_ui(self) -> None:
        outer = tk.Frame(self.root, bg="#F8FAFC", padx=10, pady=8)
        outer.pack(fill="both", expand=True)

        # Header banner
        banner = tk.Frame(outer, bg="#0F766E", padx=10, pady=6)
        banner.pack(side="top", fill="x", pady=(0, 5))
        tk.Label(
            banner,
            text="BOT AUTO-CETAK KUITANSI DARI SPP — SISKEUDES 2026",
            bg="#0F766E",
            fg="#FFFFFF",
            font=("Segoe UI", 10, "bold"),
        ).pack(anchor="w")
        tk.Label(
            banner,
            text="Cetak beruntun dari tab Bukti Pengeluaran ke Printer  |  Stop Darurat: tekan ESC kapan saja",
            bg="#0F766E",
            fg="#CCFBF1",
            font=("Segoe UI", 8),
        ).pack(anchor="w")

        # Bottom action buttons packed FIRST so ALWAYS visible
        btn_bar = tk.Frame(outer, bg="#F8FAFC")
        btn_bar.pack(side="bottom", fill="x", pady=(4, 0))

        self.btn_start = tk.Button(
            btn_bar,
            text="▶ TES 1 KUITANSI (SIMULASI)",
            command=self.start_printing,
            bg="#2563EB",
            fg="#FFFFFF",
            activebackground="#1D4ED8",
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
            command=self.stop_printing,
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
        self.lbl_prog = tk.Label(
            prog_frame,
            text="Siap dijalankan. Pastikan printer menyala & kertas terisi.",
            bg="#F8FAFC",
            fg="#334155",
            font=("Segoe UI", 8, "bold"),
            anchor="w",
        )
        self.lbl_prog.pack(fill="x")

        # Card 1: Connection Status
        c1 = ttk.LabelFrame(outer, text=" 1. Status Siskeudes & Baris Kuitansi Aktif ", style="Card.TLabelframe", padding=6)
        c1.pack(fill="x", pady=(0, 5))

        row1 = tk.Frame(c1, bg="#FFFFFF")
        row1.pack(fill="x")
        self.lbl_status = tk.Label(
            row1,
            text="Belum dicek...",
            bg="#FEF3C7",
            fg="#92400E",
            font=("Segoe UI", 8, "bold"),
            padx=8,
            pady=5,
            anchor="w",
            justify="left",
            wraplength=395,
        )
        self.lbl_status.pack(side="left", fill="x", expand=True, padx=(0, 8))

        tk.Button(
            row1,
            text="Cek Siskeudes",
            command=self.check_siskeudes,
            bg="#0F766E",
            fg="#FFFFFF",
            activebackground="#115E59",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=10,
            pady=5,
            cursor="hand2",
        ).pack(side="right")

        # Card 2: Print Settings
        c2 = ttk.LabelFrame(outer, text=" 2. Pengaturan Cetak Kuitansi ", style="Card.TLabelframe", padding=7)
        c2.pack(fill="x", pady=(0, 5))

        g = tk.Frame(c2, bg="#FFFFFF")
        g.pack(fill="x")
        g.columnconfigure(1, weight=1)

        ttk.Label(g, text="Mulai Cetak Dari:").grid(row=0, column=0, sticky="w", pady=2, padx=(0, 8))
        ttk.Combobox(
            g,
            textvariable=self.start_mode_var,
            values=[
                "Baris yang sedang dipilih sekarang (Disarankan)",
                "Baris paling atas (No. 1 di tabel)",
            ],
            state="readonly",
            font=("Segoe UI", 9),
        ).grid(row=0, column=1, columnspan=3, sticky="ew", pady=2)

        ttk.Label(g, text="Batas Cetak (0 = Semua):").grid(row=1, column=0, sticky="w", pady=2, padx=(0, 8))
        ttk.Entry(g, textvariable=self.max_count_var, width=8, font=("Segoe UI", 9, "bold")).grid(row=1, column=1, sticky="w", pady=2)

        ttk.Label(g, text="Rangkap (Copies):").grid(row=1, column=2, sticky="e", pady=2, padx=(10, 6))
        ttk.Entry(g, textvariable=self.copies_var, width=6, font=("Segoe UI", 9, "bold")).grid(row=1, column=3, sticky="w", pady=2)

        ttk.Label(g, text="Jeda Antar Cetak (detik):").grid(row=2, column=0, sticky="w", pady=2, padx=(0, 8))
        ttk.Entry(g, textvariable=self.delay_sec_var, width=8, font=("Segoe UI", 9, "bold")).grid(row=2, column=1, sticky="w", pady=2)

        ttk.Label(g, text="Pause Tiap (0=off):").grid(row=2, column=2, sticky="e", pady=2, padx=(10, 6))
        ttk.Entry(g, textvariable=self.pause_every_var, width=6, font=("Segoe UI", 9, "bold")).grid(row=2, column=3, sticky="w", pady=2)

        chk_frame = tk.Frame(c2, bg="#FFFFFF")
        chk_frame.pack(fill="x", pady=(5, 0))

        tk.Checkbutton(
            chk_frame,
            text="Mode Simulasi (Tes 1 kuitansi — klik Cancel di dialog Print, TANPA buang kertas)",
            variable=self.dry_run_var,
            bg="#EFF6FF",
            fg="#1E40AF",
            activebackground="#EFF6FF",
            font=("Segoe UI", 8, "bold"),
            padx=6,
            pady=3,
        ).pack(fill="x", anchor="w", pady=(0, 3))

        skip_row = tk.Frame(chk_frame, bg="#FFFFFF")
        skip_row.pack(fill="x")
        tk.Checkbutton(
            skip_row,
            text="Anti Cetak Dobel (lewati No. Bukti yang sudah tercetak hari ini)",
            variable=self.skip_printed_var,
            bg="#FFFFFF",
            fg="#0F172A",
            font=("Segoe UI", 8),
        ).pack(side="left")

        tk.Button(
            skip_row,
            text="Reset Riwayat Hari Ini",
            command=self.reset_today_history,
            bg="#E2E8F0",
            fg="#334155",
            relief="flat",
            font=("Segoe UI", 8),
            padx=6,
            pady=2,
            cursor="hand2",
        ).pack(side="right")

        # Card 3: Printed History Table
        c3 = ttk.LabelFrame(outer, text=" 3. Daftar Kuitansi Diproses ", style="Card.TLabelframe", padding=4)
        c3.pack(fill="both", expand=True, pady=(0, 5))

        cols = ("no", "no_bukti", "penerima", "nilai", "status")
        self.tree = ttk.Treeview(c3, columns=cols, show="headings", height=5)
        self.tree.heading("no", text="#")
        self.tree.heading("no_bukti", text="No. Bukti")
        self.tree.heading("penerima", text="Penerima")
        self.tree.heading("nilai", text="Nilai")
        self.tree.heading("status", text="Status")

        self.tree.column("no", width=32, anchor="center")
        self.tree.column("no_bukti", width=155, anchor="w")
        self.tree.column("penerima", width=130, anchor="w")
        self.tree.column("nilai", width=85, anchor="e")
        self.tree.column("status", width=90, anchor="center")

        sb = ttk.Scrollbar(c3, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        # Card 4: Live Log
        c4 = ttk.LabelFrame(outer, text=" 4. Log Aktivitas Real-Time ", style="Card.TLabelframe", padding=4)
        c4.pack(fill="both", expand=True, pady=(0, 2))

        self.txt_log = scrolledtext.ScrolledText(
            c4, height=5, font=("Consolas", 9), bg="#0F172A", fg="#E2E8F0", state="disabled", wrap="word"
        )
        self.txt_log.tag_config("ok", foreground="#4ADE80")
        self.txt_log.tag_config("warn", foreground="#FBBF24")
        self.txt_log.tag_config("err", foreground="#F87171")
        self.txt_log.tag_config("info", foreground="#93C5FD")
        self.txt_log.pack(fill="both", expand=True)

    def _refresh_start_button(self) -> None:
        if self.dry_run_var.get():
            self.btn_start.configure(text="▶ TES 1 KUITANSI (SIMULASI)", bg="#2563EB", activebackground="#1D4ED8")
        else:
            self.btn_start.configure(text="▶ MULAI CETAK KE PRINTER", bg="#16A34A", activebackground="#15803D")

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
            use_tag = tag
            if not use_tag:
                low = msg.lower()
                if "tercetak" in low or "siap!" in low or "selesai" in low:
                    use_tag = "ok"
                elif "pause" in low or "dilewati" in low or "menunggu" in low:
                    use_tag = "warn"
                elif "error" in low or "stop" in low or "dihentikan" in low or "gagal" in low:
                    use_tag = "err"
                elif "simulasi" in low:
                    use_tag = "info"
            self.txt_log.insert("end", line + "\n", use_tag)
            self.txt_log.see("end")
            self.txt_log.configure(state="disabled")

        self.root.after(0, _append)

    def check_siskeudes(self) -> None:
        driver = SiskeudesPrintDriver()
        ok, msg, _ = driver.preflight_check()
        if ok:
            self.lbl_status.configure(text=msg, bg="#DCFCE7", fg="#166534")
            self.log(msg, "ok")
        else:
            self.lbl_status.configure(text=msg, bg="#FEE2E2", fg="#991B1B")
            self.log(f"Cek Siskeudes: {msg}", "warn")

    def reset_today_history(self) -> None:
        csv_path = today_print_csv()
        if not csv_path.exists():
            messagebox.showinfo("Info", "Belum ada riwayat cetak hari ini.")
            return
        if messagebox.askyesno(
            "Reset Riwayat Cetak Hari Ini",
            "Hapus daftar 'sudah tercetak hari ini' supaya semua kuitansi bisa dicetak ulang dari awal?",
        ):
            try:
                csv_path.unlink()
                self.log("Riwayat cetak hari ini sudah di-reset.", "warn")
            except Exception as exc:
                messagebox.showerror("Gagal Reset", str(exc))

    def _parse_int_field(self, var: tk.StringVar, name: str, min_val: int, max_val: int) -> int | None:
        try:
            v = int(var.get().strip())
            if v < min_val or v > max_val:
                raise ValueError()
            return v
        except ValueError:
            messagebox.showerror("Input Tidak Valid", f"'{name}' harus berupa angka bulat antara {min_val} sampai {max_val}.")
            return None

    def _parse_float_field(self, var: tk.StringVar, name: str, min_val: float, max_val: float) -> float | None:
        try:
            v = float(var.get().strip().replace(",", "."))
            if v < min_val or v > max_val:
                raise ValueError()
            return v
        except ValueError:
            messagebox.showerror("Input Tidak Valid", f"'{name}' harus angka antara {min_val} sampai {max_val}.")
            return None

    def start_printing(self) -> None:
        if self.worker_thread and self.worker_thread.is_alive():
            return

        max_count = self._parse_int_field(self.max_count_var, "Batas Cetak", 0, 1000)
        copies = self._parse_int_field(self.copies_var, "Rangkap (Copies)", 1, 20)
        delay_sec = self._parse_float_field(self.delay_sec_var, "Jeda Antar Cetak", 0.5, 60.0)
        pause_every = self._parse_int_field(self.pause_every_var, "Pause Tiap", 0, 500)
        if None in (max_count, copies, delay_sec, pause_every):
            return

        driver_check = SiskeudesPrintDriver()
        ok, msg, info = driver_check.preflight_check()
        if not ok:
            self.lbl_status.configure(text=msg, bg="#FEE2E2", fg="#991B1B")
            messagebox.showwarning("Siskeudes Belum Siap", msg)
            return
        self.lbl_status.configure(text=msg, bg="#DCFCE7", fg="#166534")

        dry_run = self.dry_run_var.get()
        start_from_top = "paling atas" in self.start_mode_var.get().lower()

        if dry_run:
            confirm_text = (
                "MODE SIMULASI CETAK (AMAN — TIDAK MENCETAK KERTAS)\n\n"
                f"Baris aktif saat ini: {info.no_bukti if info else '-'} ({info.penerima if info else '-'})\n\n"
                "Bot akan menguji alur penuh:\n"
                "Cetak -> Yes -> Print Preview -> Ikon Printer -> Dialog Print -> Cancel -> Close.\n\n"
                "Lepaskan mouse & keyboard saat bot berjalan. Tekan ESC kapan saja untuk stop.\nLanjutkan?"
            )
        else:
            batas_txt = "SEMUA sampai baris terakhir" if max_count == 0 else f"Maksimal {max_count} kuitansi"
            aktif_no = info.no_bukti if info else "-"
            mulai_txt = "Baris paling atas (No. 1)" if start_from_top else f"Baris aktif ({aktif_no})"
            confirm_text = (
                "MODE CETAK SUNGGUHAN KE PRINTER!\n\n"
                f"• Mulai dari   : {mulai_txt}\n"
                f"• Jumlah cetak : {batas_txt}\n"
                f"• Rangkap      : {copies} lembar per kuitansi\n"
                f"• Jeda printer : {delay_sec:g} detik antar kuitansi\n"
                f"• Pause tiap   : {'Tidak pause' if pause_every == 0 else f'Setiap {pause_every} lembar'}\n\n"
                "Pastikan printer menyala, kertas cukup, dan printer default sudah benar (EPSON L3250 Series).\n"
                "JANGAN sentuh mouse/keyboard saat bot berjalan. Tekan ESC kapan saja untuk STOP DARURAT!\n\nMulai cetak?"
            )

        if not messagebox.askyesno("Konfirmasi Cetak Kuitansi", confirm_text):
            return

        LOG_DIR.mkdir(parents=True, exist_ok=True)
        self.log_file_path = LOG_DIR / f"cetak_{time.strftime('%Y%m%d_%H%M%S')}.log"
        self.stop_event.clear()
        self.pause_event.clear()

        for item in self.tree.get_children():
            self.tree.delete(item)

        self.btn_start.configure(state="disabled")
        self.btn_pause.configure(state="normal", text="⏸ PAUSE")
        self.btn_stop.configure(state="normal")

        self.worker_thread = threading.Thread(
            target=self._run_worker,
            args=(start_from_top, max_count, copies, delay_sec, pause_every, self.skip_printed_var.get(), dry_run),
            daemon=True,
        )
        self.worker_thread.start()

    def toggle_pause(self) -> None:
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.btn_pause.configure(text="⏸ PAUSE")
            self.log("Cetak DILANJUTKAN oleh pengguna.", "info")
        else:
            self.pause_event.set()
            self.btn_pause.configure(text="▶ LANJUT")
            self.log("Cetak di-PAUSE. Isi kertas bila perlu, lalu klik 'LANJUT' atau 'STOP'.", "warn")

    def stop_printing(self) -> None:
        self.stop_event.set()
        self.pause_event.clear()
        self.log("Permintaan STOP DARURAT dikirim...", "err")

    def _add_tree_row(self, seq: int, no_bukti: str, penerima: str, nilai: str, status: str) -> None:
        def _ins():
            iid = f"row_{seq}"
            if self.tree.exists(iid):
                self.tree.item(iid, values=(seq, no_bukti, penerima, nilai, status))
            else:
                self.tree.insert("", "end", iid=iid, values=(seq, no_bukti, penerima, nilai, status))
            self.tree.see(iid)
        self.root.after(0, _ins)

    def _set_progress_text(self, text: str) -> None:
        self.root.after(0, lambda: self.lbl_prog.configure(text=text))

    def _run_worker(
        self,
        start_from_top: bool,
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
            log_cb=self.log,
        )
        csv_path = today_print_csv()
        printed_set = load_printed_today(csv_path) if (skip_printed and not dry_run) else set()
        session_seen: set[str] = set()

        printed_count = 0
        skipped_count = 0
        seq = 0

        self.log("=" * 56)
        self.log(f"MULAI CETAK ({'SIMULASI 1 KUITANSI' if dry_run else 'CETAK SUNGGUHAN'})")
        self.log("Menghitung mundur 2 detik... lepaskan mouse & keyboard.")
        try:
            driver._sleep(2.0)

            if start_from_top and not dry_run:
                self.log("Menggeser tabel ke baris paling atas (No. 1)...")
                first_info = driver.move_to_first_row()
                self.log(f"Posisi awal di baris #1: {first_info.no_bukti} ({first_info.penerima})")

            while True:
                driver._guard()
                info = driver.read_current_receipt()
                if not info.no_bukti:
                    self.log("Tidak ada No. Bukti yang terbaca — berhenti.", "warn")
                    break

                if info.no_bukti in session_seen:
                    self.log(f"No. Bukti {info.no_bukti} sudah diproses di sesi ini — mencapai akhir daftar.", "ok")
                    break
                session_seen.add(info.no_bukti)
                seq += 1

                if not dry_run and skip_printed and info.no_bukti in printed_set:
                    skipped_count += 1
                    self._add_tree_row(seq, info.no_bukti, info.penerima, info.nilai, "DILEWATI")
                    self.log(f"[{seq}] {info.no_bukti} ({info.penerima}) — DILEWATI (sudah tercatat tercetak hari ini).", "warn")
                else:
                    self._add_tree_row(seq, info.no_bukti, info.penerima, info.nilai, "MENCETAK...")
                    self.log(f"[{seq}] Memproses {info.no_bukti} | {info.penerima} | Rp {info.nilai}")
                    res = driver.print_current_receipt(copies=copies, dry_run=dry_run)
                    self._add_tree_row(seq, info.no_bukti, info.penerima, info.nilai, res.status)

                    if res.status == "TERCETAK":
                        printed_count += 1
                        printed_set.add(info.no_bukti)
                        append_print_csv(
                            csv_path,
                            info.no_bukti,
                            info.penerima,
                            info.nilai,
                            info.uraian,
                            "TERCETAK",
                            res.printer_name,
                            res.catatan,
                        )
                        self.log(f"   -> TERCETAK! {res.catatan}", "ok")
                    elif res.status == "SIMULASI":
                        self.log(f"   -> {res.catatan}", "info")
                        break
                    else:
                        self.log(f"   -> {res.status}: {res.catatan}", "err")
                        break

                self._set_progress_text(
                    f"Tercetak sesi ini: {printed_count} | Dilewati: {skipped_count} | Terakhir: {info.no_bukti}"
                )

                # Stop if reached user-requested max_count
                if not dry_run and max_count > 0 and printed_count >= max_count:
                    self.log(f"Target batas cetak ({max_count} kuitansi) sudah tercapai!", "ok")
                    break

                # Move to next receipt row
                moved, next_info = driver.move_to_next_row(info.no_bukti)
                if not moved:
                    self.log("Sudah sampai baris TERAKHIR di SPP ini — semua kuitansi selesai!", "ok")
                    break

                # Auto-pause every N sheets if configured (e.g., to refill paper tray)
                if not dry_run and pause_every > 0 and printed_count > 0 and (printed_count % pause_every == 0):
                    self.pause_event.set()
                    self.root.after(0, lambda: self.btn_pause.configure(text="▶ LANJUT"))
                    self.log(
                        f"AUTO-PAUSE setelah {printed_count} kuitansi! Cek/tambah kertas printer lalu klik '▶ LANJUT'.",
                        "warn",
                    )
                    self.root.after(
                        0,
                        lambda pc=printed_count: messagebox.showinfo(
                            "Auto-Pause Cek Kertas",
                            f"Sudah mencetak {pc} kuitansi.\n\nCek/tambah kertas printer bila perlu, lalu klik tombol '▶ LANJUT' di jendela Bot.",
                        ),
                    )
                    driver._guard()

                # Printer cooldown delay before next receipt
                if not dry_run:
                    self.log(f"   Jeda printer {delay_sec:g} detik sebelum lanjut ke {next_info.no_bukti}...")
                    driver._sleep(delay_sec)

        except PrintBotStoppedError as exc:
            self.log(str(exc), "err")
        except (PrintNotReadyError, TimeoutError) as exc:
            self.log(f"STOP — {exc}", "err")
            self.root.after(0, lambda m=str(exc): messagebox.showerror("Bot Cetak Berhenti", m))
        except Exception as exc:
            self.log(f"ERROR TAK TERDUGA: {exc}", "err")
            self.root.after(0, lambda m=str(exc): messagebox.showerror("Error", m))
        finally:
            final_txt = (
                "SIMULASI CETAK SELESAI (tidak ada kertas dicetak)."
                if dry_run
                else f"SELESAI! Tercetak: {printed_count} kuitansi | Dilewati: {skipped_count}"
            )
            self.log(final_txt, "ok")
            self.root.after(0, self._finish_ui, final_txt)

    def _finish_ui(self, final_txt: str) -> None:
        self.btn_start.configure(state="normal")
        self.btn_pause.configure(state="disabled", text="⏸ PAUSE")
        self.btn_stop.configure(state="disabled")
        self.lbl_prog.configure(text=final_txt)
        self._refresh_start_button()
        self.check_siskeudes()


def main() -> None:
    try:
        root = tk.Tk()
        SiskeudesPrintBotApp(root)
        root.mainloop()
    except Exception as exc:
        import traceback
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        err_file = LOG_DIR / "print_startup_error.log"
        err_file.write_text(traceback.format_exc(), encoding="utf-8")
        try:
            r = tk.Tk()
            r.withdraw()
            messagebox.showerror("Gagal Menjalankan Bot Cetak", f"Terjadi error:\n{exc}\n\nDetail: {err_file}")
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
