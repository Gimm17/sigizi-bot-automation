"""
Bot SiGizi GUI - CustomTkinter Interface
Wrapper GUI untuk bot_sigizi_v7.py
"""
import asyncio
import customtkinter as ctk
import openpyxl
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog

# ── Import bot engine ──
BOT_DIR = Path(__file__).parent
sys.path.insert(0, str(BOT_DIR))

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# Colors
C_BG = "#1a1a2e"
C_CARD = "#16213e"
C_ACCENT = "#0f3460"
C_GREEN = "#00b894"
C_RED = "#e17055"
C_YELLOW = "#fdcb6e"
C_BLUE = "#0984e3"
C_TEXT = "#dfe6e9"
C_MUTED = "#636e72"


class BotSigiziGUI(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Bot SiGizi - Input Data KIA")
        self.geometry("960x720")
        self.minsize(800, 600)
        self.configure(fg_color=C_BG)

        self.excel_path = ctk.StringVar(value="data_balita_v2.xlsx")
        self.data_list = []
        self.bot_thread = None
        self.bot_running = False
        self.log_queue = queue.Queue()
        self.stats = {"sukses": 0, "gagal": 0, "skip": 0, "total": 0}

        self._build_ui()
        self._load_excel_data()
        self._poll_log()

    def _build_ui(self):
        # ── HEADER ──
        header = ctk.CTkFrame(self, fg_color=C_ACCENT, corner_radius=0, height=60)
        header.pack(fill="x")
        header.pack_propagate(False)
        ctk.CTkLabel(header, text="🏥  Bot SiGizi - Input Data KIA",
                     font=ctk.CTkFont(size=20, weight="bold"),
                     text_color="white").pack(side="left", padx=20)
        ctk.CTkLabel(header, text="v7.0 GUI",
                     font=ctk.CTkFont(size=12), text_color=C_MUTED).pack(side="right", padx=20)

        # ── MAIN CONTENT ──
        main = ctk.CTkFrame(self, fg_color="transparent")
        main.pack(fill="both", expand=True, padx=10, pady=10)

        # LEFT: Controls
        left = ctk.CTkFrame(main, fg_color=C_CARD, corner_radius=12, width=320)
        left.pack(side="left", fill="y", padx=(0, 5))
        left.pack_propagate(False)

        # RIGHT: Log + Progress
        right = ctk.CTkFrame(main, fg_color=C_CARD, corner_radius=12)
        right.pack(side="right", fill="both", expand=True, padx=(5, 0))

        self._build_controls(left)
        self._build_log_area(right)

    def _build_controls(self, parent):
        # ── FILE EXCEL ──
        sec = ctk.CTkFrame(parent, fg_color="transparent")
        sec.pack(fill="x", padx=15, pady=(15, 5))
        ctk.CTkLabel(sec, text="📂 File Excel", font=ctk.CTkFont(size=13, weight="bold"),
                     text_color=C_TEXT).pack(anchor="w")

        file_row = ctk.CTkFrame(sec, fg_color="transparent")
        file_row.pack(fill="x", pady=5)
        self.file_entry = ctk.CTkEntry(file_row, textvariable=self.excel_path,
                                        font=ctk.CTkFont(size=11), height=32)
        self.file_entry.pack(side="left", fill="x", expand=True, padx=(0, 5))
        ctk.CTkButton(file_row, text="📁", width=40, height=32,
                      command=self._browse_file).pack(side="right")

        # ── FILTER ──
        self._add_separator(parent, "🎯 Filter Data")

        filter_frame = ctk.CTkFrame(parent, fg_color="transparent")
        filter_frame.pack(fill="x", padx=15)

        # Desa
        ctk.CTkLabel(filter_frame, text="Desa:", font=ctk.CTkFont(size=11),
                     text_color=C_MUTED).pack(anchor="w")
        self.desa_var = ctk.StringVar(value="Semua")
        self.desa_combo = ctk.CTkComboBox(filter_frame, variable=self.desa_var,
                                           values=["Semua"], height=30,
                                           font=ctk.CTkFont(size=11),
                                           command=self._on_desa_change)
        self.desa_combo.pack(fill="x", pady=(0, 5))

        # Posyandu
        ctk.CTkLabel(filter_frame, text="Posyandu:", font=ctk.CTkFont(size=11),
                     text_color=C_MUTED).pack(anchor="w")
        self.posyandu_var = ctk.StringVar(value="Semua")
        self.posyandu_combo = ctk.CTkComboBox(filter_frame, variable=self.posyandu_var,
                                               values=["Semua"], height=30,
                                               font=ctk.CTkFont(size=11))
        self.posyandu_combo.pack(fill="x", pady=(0, 5))

        # Bulan
        ctk.CTkLabel(filter_frame, text="Bulan:", font=ctk.CTkFont(size=11),
                     text_color=C_MUTED).pack(anchor="w")
        self.bulan_var = ctk.StringVar(value="Semua")
        self.bulan_combo = ctk.CTkComboBox(filter_frame, variable=self.bulan_var,
                                            values=["Semua"], height=30,
                                            font=ctk.CTkFont(size=11))
        self.bulan_combo.pack(fill="x", pady=(0, 5))

        # Usia
        ctk.CTkLabel(filter_frame, text="Usia (bulan):", font=ctk.CTkFont(size=11),
                     text_color=C_MUTED).pack(anchor="w")
        self.usia_var = ctk.StringVar(value="Semua")
        self.usia_combo = ctk.CTkComboBox(filter_frame, variable=self.usia_var,
                                           values=["Semua", "0-12", "12-24", "24-36", "36-48", "48-59", "60+"],
                                           height=30, font=ctk.CTkFont(size=11))
        self.usia_combo.pack(fill="x", pady=(0, 5))

        # Nama
        ctk.CTkLabel(filter_frame, text="Nama anak:", font=ctk.CTkFont(size=11),
                     text_color=C_MUTED).pack(anchor="w")
        self.nama_var = ctk.StringVar(value="")
        ctk.CTkEntry(filter_frame, textvariable=self.nama_var, height=30,
                     placeholder_text="Kosongkan = semua",
                     font=ctk.CTkFont(size=11)).pack(fill="x", pady=(0, 5))

        # ── OPSI ──
        self._add_separator(parent, "⚙️ Opsi")
        opts = ctk.CTkFrame(parent, fg_color="transparent")
        opts.pack(fill="x", padx=15)

        self.auto_var = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(opts, text="Mode Auto (tanpa konfirmasi)",
                        variable=self.auto_var, font=ctk.CTkFont(size=11),
                        checkbox_height=20, checkbox_width=20).pack(anchor="w", pady=2)

        self.retry_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(opts, text="Retry (skip yang sudah berhasil)",
                        variable=self.retry_var, font=ctk.CTkFont(size=11),
                        checkbox_height=20, checkbox_width=20).pack(anchor="w", pady=2)

        self.include_code_var = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(opts, text="Proses anak dengan Code",
                        variable=self.include_code_var, font=ctk.CTkFont(size=11),
                        checkbox_height=20, checkbox_width=20).pack(anchor="w", pady=2)

        # Limit
        lim_row = ctk.CTkFrame(opts, fg_color="transparent")
        lim_row.pack(fill="x", pady=5)
        ctk.CTkLabel(lim_row, text="Limit:", font=ctk.CTkFont(size=11),
                     text_color=C_MUTED).pack(side="left")
        self.limit_var = ctk.StringVar(value="0")
        ctk.CTkEntry(lim_row, textvariable=self.limit_var, width=60, height=28,
                     font=ctk.CTkFont(size=11)).pack(side="left", padx=5)
        ctk.CTkLabel(lim_row, text="(0 = semua)", font=ctk.CTkFont(size=10),
                     text_color=C_MUTED).pack(side="left")

        # ── BUTTONS ──
        btn_frame = ctk.CTkFrame(parent, fg_color="transparent")
        btn_frame.pack(fill="x", padx=15, pady=10, side="bottom")

        self.start_btn = ctk.CTkButton(btn_frame, text="▶  MULAI PROSES", height=40,
                                        font=ctk.CTkFont(size=14, weight="bold"),
                                        fg_color=C_GREEN, hover_color="#00a381",
                                        text_color="white", command=self._start_bot)
        self.start_btn.pack(fill="x", pady=(0, 5))

        btn_row = ctk.CTkFrame(btn_frame, fg_color="transparent")
        btn_row.pack(fill="x")

        self.preview_btn = ctk.CTkButton(btn_row, text="👁 Preview", height=32,
                                          font=ctk.CTkFont(size=11),
                                          fg_color=C_BLUE, hover_color="#0770c2",
                                          command=self._preview)
        self.preview_btn.pack(side="left", fill="x", expand=True, padx=(0, 3))

        self.stop_btn = ctk.CTkButton(btn_row, text="⏹ Stop", height=32,
                                       font=ctk.CTkFont(size=11),
                                       fg_color=C_RED, hover_color="#d05040",
                                       state="disabled", command=self._stop_bot)
        self.stop_btn.pack(side="right", fill="x", expand=True, padx=(3, 0))

    def _build_log_area(self, parent):
        # ── STATS BAR ──
        stats_frame = ctk.CTkFrame(parent, fg_color=C_ACCENT, corner_radius=8, height=50)
        stats_frame.pack(fill="x", padx=10, pady=(10, 5))
        stats_frame.pack_propagate(False)

        self.stat_labels = {}
        for txt, color, key in [("Data: 0", C_TEXT, "total"), ("✅ 0", C_GREEN, "sukses"),
                                 ("❌ 0", C_RED, "gagal"), ("⏭️ 0", C_YELLOW, "skip")]:
            lbl = ctk.CTkLabel(stats_frame, text=txt, font=ctk.CTkFont(size=13, weight="bold"),
                               text_color=color)
            lbl.pack(side="left", padx=15)
            self.stat_labels[key] = lbl

        # ── PROGRESS ──
        self.progress = ctk.CTkProgressBar(parent, height=6, corner_radius=3,
                                            fg_color="#2d3436", progress_color=C_GREEN)
        self.progress.pack(fill="x", padx=10, pady=5)
        self.progress.set(0)

        self.progress_label = ctk.CTkLabel(parent, text="Menunggu...",
                                            font=ctk.CTkFont(size=11), text_color=C_MUTED)
        self.progress_label.pack(padx=10, anchor="w")

        # ── LOG TEXT ──
        self.log_text = ctk.CTkTextbox(parent, font=ctk.CTkFont(family="Consolas", size=11),
                                        fg_color="#0d1117", text_color="#c9d1d9",
                                        corner_radius=8, wrap="word")
        self.log_text.pack(fill="both", expand=True, padx=10, pady=(5, 5))

        # ── BOTTOM BUTTONS ──
        bottom = ctk.CTkFrame(parent, fg_color="transparent")
        bottom.pack(fill="x", padx=10, pady=(0, 10))

        ctk.CTkButton(bottom, text="📊 Buka Report", height=30,
                      font=ctk.CTkFont(size=11), fg_color=C_ACCENT,
                      command=self._open_report).pack(side="left", padx=(0, 5))
        ctk.CTkButton(bottom, text="📁 Buka Folder", height=30,
                      font=ctk.CTkFont(size=11), fg_color=C_ACCENT,
                      command=self._open_folder).pack(side="left", padx=(0, 5))
        ctk.CTkButton(bottom, text="🗑 Clear Log", height=30,
                      font=ctk.CTkFont(size=11), fg_color=C_ACCENT,
                      command=lambda: self.log_text.delete("1.0", "end")).pack(side="right")

    def _add_separator(self, parent, text):
        sep = ctk.CTkFrame(parent, fg_color="transparent")
        sep.pack(fill="x", padx=15, pady=(10, 5))
        ctk.CTkLabel(sep, text=text, font=ctk.CTkFont(size=13, weight="bold"),
                     text_color=C_TEXT).pack(anchor="w")

    # ── DATA LOADING ──
    def _browse_file(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel", "*.xlsx"), ("All", "*.*")],
            initialdir=str(BOT_DIR))
        if path:
            self.excel_path.set(path)
            self._load_excel_data()

    def _load_excel_data(self):
        path = self.excel_path.get()
        if not Path(path).exists():
            self._log_msg(f"File tidak ditemukan: {path}")
            return
        try:
            wb = openpyxl.load_workbook(path)
            ws = wb.active
            self.data_list = []
            desa_set, posy_set, bulan_set = set(), set(), set()
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not any(row):
                    continue
                desa = str(row[0]).strip() if row[0] else ""
                posyandu = str(row[1]).strip() if row[1] else ""
                usia = str(row[2]).strip() if row[2] else ""
                nama = str(row[3]).strip() if row[3] else ""
                bulan = str(row[4]).strip() if row[4] else ""
                code = str(row[5]).strip() if len(row) > 5 and row[5] else ""
                if nama and bulan:
                    self.data_list.append({"desa": desa, "posyandu": posyandu,
                                           "usia": usia, "nama": nama,
                                           "bulan": bulan, "code": code})
                    if desa: desa_set.add(desa)
                    if posyandu: posy_set.add(posyandu)
                    if bulan: bulan_set.add(bulan)

            # Populate dropdowns
            self.desa_combo.configure(values=["Semua"] + sorted(desa_set))
            self.posyandu_combo.configure(values=["Semua"] + sorted(posy_set))
            self.bulan_combo.configure(values=["Semua"] + sorted(bulan_set))

            self._log_msg(f"Loaded {len(self.data_list)} data dari {Path(path).name}")
            self._update_stats(total=len(self.data_list))
        except Exception as e:
            self._log_msg(f"Error baca Excel: {e}")

    def _on_desa_change(self, val):
        if val == "Semua":
            posy = set(d["posyandu"] for d in self.data_list if d["posyandu"])
        else:
            posy = set(d["posyandu"] for d in self.data_list
                       if d["posyandu"] and val.lower() in d["desa"].lower())
        self.posyandu_combo.configure(values=["Semua"] + sorted(posy))
        self.posyandu_var.set("Semua")

    # ── FILTERING ──
    def _get_filtered_data(self):
        data = list(self.data_list)
        if self.desa_var.get() != "Semua":
            t = self.desa_var.get().lower()
            data = [d for d in data if t in d["desa"].lower()]
        if self.posyandu_var.get() != "Semua":
            t = self.posyandu_var.get().lower()
            data = [d for d in data if t in d["posyandu"].lower()]
        if self.bulan_var.get() != "Semua":
            t = self.bulan_var.get().lower()
            data = [d for d in data if t in d["bulan"].lower()]
        if self.usia_var.get() != "Semua":
            usia_str = self.usia_var.get()
            if "+" in usia_str:
                lo, hi = int(usia_str.replace("+", "")), 999
            elif "-" in usia_str:
                parts = usia_str.split("-")
                lo, hi = int(parts[0]), int(parts[1])
            else:
                lo = hi = int(usia_str)
            data = [d for d in data if d["usia"].isdigit() and lo <= int(d["usia"]) <= hi]
        if self.nama_var.get().strip():
            t = self.nama_var.get().strip().lower()
            data = [d for d in data if t in d["nama"].lower()]

        lim = int(self.limit_var.get() or 0)
        if lim > 0:
            data = data[:lim]
        return data

    # ── PREVIEW ──
    def _preview(self):
        data = self._get_filtered_data()
        self.log_text.delete("1.0", "end")
        self._log_msg(f"{'='*50}")
        self._log_msg(f"  PREVIEW: {len(data)} anak")
        self._log_msg(f"{'='*50}")
        for i, d in enumerate(data, 1):
            code_tag = f" [{d['code']}]" if d['code'] else ""
            self._log_msg(f"  {i:3}. {d['nama']:<22} | {d['bulan']:<9} | {d['desa']} / {d['posyandu']}{code_tag}")
        self._log_msg(f"{'='*50}")
        self._update_stats(total=len(data))

    # ── BOT EXECUTION ──
    def _build_cmd(self):
        """Build CLI command for bot_sigizi_v7.py."""
        cmd = [sys.executable, str(BOT_DIR / "bot_sigizi_v7.py")]
        if self.auto_var.get():
            cmd.append("--auto")
        if self.retry_var.get():
            cmd.append("--retry")
        if self.include_code_var.get():
            cmd.append("--include-code")
        if self.desa_var.get() != "Semua":
            cmd += ["--desa", self.desa_var.get()]
        if self.posyandu_var.get() != "Semua":
            cmd += ["--posyandu", self.posyandu_var.get()]
        if self.bulan_var.get() != "Semua":
            cmd += ["--bulan", self.bulan_var.get()]
        if self.usia_var.get() != "Semua":
            cmd += ["--usia", self.usia_var.get()]
        if self.nama_var.get().strip():
            cmd += ["--nama", self.nama_var.get().strip()]
        lim = int(self.limit_var.get() or 0)
        if lim > 0:
            cmd += ["--limit", str(lim)]
        ep = self.excel_path.get()
        if ep != "data_balita_v2.xlsx":
            cmd += ["--excel", ep]
        return cmd

    def _start_bot(self):
        if self.bot_running:
            return
        data = self._get_filtered_data()
        if not data:
            self._log_msg("Tidak ada data yang cocok dengan filter!")
            return

        self.bot_running = True
        self.stats = {"sukses": 0, "gagal": 0, "skip": 0, "total": len(data)}
        self._update_stats(**self.stats)
        self.progress.set(0)
        self.start_btn.configure(state="disabled", text="⏳ Sedang berjalan...")
        self.stop_btn.configure(state="normal")
        self.preview_btn.configure(state="disabled")
        self.log_text.delete("1.0", "end")
        self._log_msg("Memulai bot...\n")

        cmd = self._build_cmd()
        self._log_msg(f"CMD: {' '.join(cmd)}\n")

        self.bot_thread = threading.Thread(target=self._run_bot_thread, args=(cmd,), daemon=True)
        self.bot_thread.start()

    def _run_bot_thread(self, cmd):
        try:
            self.bot_process = subprocess.Popen(
                cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                stdin=subprocess.PIPE, text=True, encoding="utf-8",
                errors="replace", cwd=str(BOT_DIR),
                creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
            )
            # Auto-answer session question
            for line in self.bot_process.stdout:
                line = line.rstrip("\n")
                self.log_queue.put(line)
                # Parse stats from output
                if "SUKSES:" in line or "BERHASIL" in line.upper():
                    self.stats["sukses"] += 1
                elif "TIDAK DITEMUKAN" in line.upper() or "FAIL" in line:
                    self.stats["gagal"] += 1
                elif "SKIP (Code terisi)" in line:
                    self.stats["skip"] += 1
                # Auto-answer session prompt
                if "Pakai sesi lama?" in line or "sesi lama" in line.lower():
                    try:
                        self.bot_process.stdin.write("y\n")
                        self.bot_process.stdin.flush()
                    except Exception:
                        pass
                if "Tekan ENTER" in line:
                    try:
                        self.bot_process.stdin.write("\n")
                        self.bot_process.stdin.flush()
                    except Exception:
                        pass

            self.bot_process.wait()
        except Exception as e:
            self.log_queue.put(f"ERROR: {e}")
        finally:
            self.log_queue.put("__BOT_DONE__")

    def _stop_bot(self):
        if hasattr(self, "bot_process") and self.bot_process:
            try:
                self.bot_process.terminate()
                self._log_msg("\n⏹ Bot dihentikan oleh user")
            except Exception:
                pass
        self._bot_finished()

    def _bot_finished(self):
        self.bot_running = False
        self.start_btn.configure(state="normal", text="▶  MULAI PROSES")
        self.stop_btn.configure(state="disabled")
        self.preview_btn.configure(state="normal")
        self.progress.set(1.0)
        self.progress_label.configure(text="Selesai!")

    # ── LOG POLLING ──
    def _poll_log(self):
        while not self.log_queue.empty():
            msg = self.log_queue.get_nowait()
            if msg == "__BOT_DONE__":
                self._bot_finished()
                self._log_msg("\n✅ Bot selesai!")
            else:
                self._log_msg(msg)
                # Update progress
                processed = self.stats["sukses"] + self.stats["gagal"] + self.stats["skip"]
                total = self.stats["total"]
                if total > 0:
                    self.progress.set(min(processed / total, 1.0))
                    self.progress_label.configure(
                        text=f"{processed}/{total} ({processed*100//total}%)")
                self._update_stats(**self.stats)
        self.after(100, self._poll_log)

    def _log_msg(self, msg):
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")

    def _update_stats(self, total=0, sukses=0, gagal=0, skip=0):
        self.stat_labels["total"].configure(text=f"Data: {total}")
        self.stat_labels["sukses"].configure(text=f"✅ {sukses}")
        self.stat_labels["gagal"].configure(text=f"❌ {gagal}")
        self.stat_labels["skip"].configure(text=f"⏭️ {skip}")

    # ── UTILS ──
    def _open_report(self):
        reports = sorted(BOT_DIR.glob("report_*.xlsx"), reverse=True)
        if reports:
            os.startfile(str(reports[0]))
        else:
            self._log_msg("Tidak ada file report!")

    def _open_folder(self):
        os.startfile(str(BOT_DIR))


if __name__ == "__main__":
    app = BotSigiziGUI()
    app.mainloop()
