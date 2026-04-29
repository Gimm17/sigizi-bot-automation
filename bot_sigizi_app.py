"""
Bot SiGizi App - Fully Portable GUI (All-in-One)
Embeds bot engine directly - no subprocess needed.
"""
import asyncio
import customtkinter as ctk
import openpyxl
import os
import queue
import sys
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog

# Resolve base dir (works both normal and PyInstaller)
if getattr(sys, 'frozen', False):
    BASE_DIR = Path(sys.executable).parent
else:
    BASE_DIR = Path(__file__).parent

# Import bot engine as module
sys.path.insert(0, str(BASE_DIR))
import bot_sigizi_v7 as bot

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

C_BG = "#1a1a2e"
C_CARD = "#16213e"
C_ACCENT = "#0f3460"
C_GREEN = "#00b894"
C_RED = "#e17055"
C_YELLOW = "#fdcb6e"
C_BLUE = "#0984e3"
C_TEXT = "#dfe6e9"
C_MUTED = "#636e72"


class BotSigiziApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Bot SiGizi - Input Data KIA  v7.0")
        self.geometry("980x740")
        self.minsize(820, 620)
        self.configure(fg_color=C_BG)

        self.excel_path = ctk.StringVar(value="data_balita_v2.xlsx")
        self.data_list = []
        self.bot_running = False
        self.stop_event = threading.Event()
        self.log_queue = queue.Queue()
        self.login_event = threading.Event()
        self.stats = {"sukses": 0, "gagal": 0, "skip": 0, "total": 0}

        self._build_ui()
        self._load_excel_data()
        self._poll_log()

    # ══════════════════════════════════════════════════════════════
    # UI BUILDING
    # ══════════════════════════════════════════════════════════════
    def _build_ui(self):
        hdr = ctk.CTkFrame(self, fg_color=C_ACCENT, corner_radius=0, height=56)
        hdr.pack(fill="x"); hdr.pack_propagate(False)
        ctk.CTkLabel(hdr, text="\U0001f3e5  Bot SiGizi - Input Data KIA",
                     font=ctk.CTkFont(size=20, weight="bold"), text_color="white").pack(side="left", padx=20)
        ctk.CTkLabel(hdr, text="v7.0 Portable", font=ctk.CTkFont(size=11),
                     text_color=C_MUTED).pack(side="right", padx=20)

        main = ctk.CTkFrame(self, fg_color="transparent")
        main.pack(fill="both", expand=True, padx=10, pady=10)
        left = ctk.CTkFrame(main, fg_color=C_CARD, corner_radius=12, width=310)
        left.pack(side="left", fill="y", padx=(0, 5)); left.pack_propagate(False)
        right = ctk.CTkFrame(main, fg_color=C_CARD, corner_radius=12)
        right.pack(side="right", fill="both", expand=True, padx=(5, 0))
        self._build_controls(left)
        self._build_log_area(right)

    def _build_controls(self, p):
        # File
        s = ctk.CTkFrame(p, fg_color="transparent"); s.pack(fill="x", padx=12, pady=(12, 4))
        ctk.CTkLabel(s, text="\U0001f4c2 File Excel", font=ctk.CTkFont(size=12, weight="bold"),
                     text_color=C_TEXT).pack(anchor="w")
        fr = ctk.CTkFrame(s, fg_color="transparent"); fr.pack(fill="x", pady=4)
        ctk.CTkEntry(fr, textvariable=self.excel_path, font=ctk.CTkFont(size=10), height=30
                     ).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ctk.CTkButton(fr, text="\U0001f4c1", width=36, height=30, command=self._browse).pack(side="right")

        # Filters
        self._sep(p, "\U0001f3af Filter")
        ff = ctk.CTkFrame(p, fg_color="transparent"); ff.pack(fill="x", padx=12)
        self.desa_var = ctk.StringVar(value="Semua")
        self.posy_var = ctk.StringVar(value="Semua")
        self.bulan_var = ctk.StringVar(value="Semua")
        self.usia_var = ctk.StringVar(value="Semua")
        self.nama_var = ctk.StringVar(value="")
        for lbl, var, vals, cmd in [
            ("Desa:", self.desa_var, ["Semua"], self._on_desa),
            ("Posyandu:", self.posy_var, ["Semua"], None),
            ("Bulan:", self.bulan_var, ["Semua"], None),
            ("Usia:", self.usia_var, ["Semua","0-12","12-24","24-36","36-48","48-59","60+"], None),
        ]:
            ctk.CTkLabel(ff, text=lbl, font=ctk.CTkFont(size=10), text_color=C_MUTED).pack(anchor="w")
            cb = ctk.CTkComboBox(ff, variable=var, values=vals, height=28,
                                 font=ctk.CTkFont(size=10), command=cmd)
            cb.pack(fill="x", pady=(0, 3))
            setattr(self, f"cb_{lbl[:4].lower()}", cb)
        ctk.CTkLabel(ff, text="Nama:", font=ctk.CTkFont(size=10), text_color=C_MUTED).pack(anchor="w")
        ctk.CTkEntry(ff, textvariable=self.nama_var, height=28, placeholder_text="Kosongkan = semua",
                     font=ctk.CTkFont(size=10)).pack(fill="x", pady=(0, 3))

        # Options
        self._sep(p, "\u2699\ufe0f Opsi")
        of = ctk.CTkFrame(p, fg_color="transparent"); of.pack(fill="x", padx=12)
        self.auto_var = ctk.BooleanVar(value=True)
        self.retry_var = ctk.BooleanVar(value=False)
        self.inccode_var = ctk.BooleanVar(value=False)
        for txt, var in [("Mode Auto", self.auto_var), ("Retry (skip berhasil)", self.retry_var),
                         ("Proses anak ber-Code", self.inccode_var)]:
            ctk.CTkCheckBox(of, text=txt, variable=var, font=ctk.CTkFont(size=10),
                            checkbox_height=18, checkbox_width=18).pack(anchor="w", pady=1)
        lr = ctk.CTkFrame(of, fg_color="transparent"); lr.pack(fill="x", pady=4)
        ctk.CTkLabel(lr, text="Limit:", font=ctk.CTkFont(size=10), text_color=C_MUTED).pack(side="left")
        self.limit_var = ctk.StringVar(value="0")
        ctk.CTkEntry(lr, textvariable=self.limit_var, width=55, height=26,
                     font=ctk.CTkFont(size=10)).pack(side="left", padx=4)
        ctk.CTkLabel(lr, text="(0=semua)", font=ctk.CTkFont(size=9), text_color=C_MUTED).pack(side="left")

        # Buttons
        bf = ctk.CTkFrame(p, fg_color="transparent"); bf.pack(fill="x", padx=12, pady=8, side="bottom")
        self.start_btn = ctk.CTkButton(bf, text="\u25b6  MULAI PROSES", height=38,
                                        font=ctk.CTkFont(size=13, weight="bold"),
                                        fg_color=C_GREEN, hover_color="#00a381", command=self._start)
        self.start_btn.pack(fill="x", pady=(0, 4))
        br = ctk.CTkFrame(bf, fg_color="transparent"); br.pack(fill="x")
        self.prev_btn = ctk.CTkButton(br, text="\U0001f441 Preview", height=30, font=ctk.CTkFont(size=10),
                                       fg_color=C_BLUE, command=self._preview)
        self.prev_btn.pack(side="left", fill="x", expand=True, padx=(0, 3))
        self.stop_btn = ctk.CTkButton(br, text="\u23f9 Stop", height=30, font=ctk.CTkFont(size=10),
                                       fg_color=C_RED, state="disabled", command=self._stop)
        self.stop_btn.pack(side="right", fill="x", expand=True, padx=(3, 0))
        # Login button (hidden, shown when needed)
        self.login_btn = ctk.CTkButton(bf, text="\U0001f513 Sudah Login - Lanjutkan", height=34,
                                        font=ctk.CTkFont(size=12, weight="bold"),
                                        fg_color="#e67e22", hover_color="#d35400",
                                        command=self._confirm_login)
        # Not packed yet - shown dynamically

    def _build_log_area(self, p):
        sf = ctk.CTkFrame(p, fg_color=C_ACCENT, corner_radius=8, height=46)
        sf.pack(fill="x", padx=8, pady=(8, 4)); sf.pack_propagate(False)
        self.slbl = {}
        for t, c, k in [("Data: 0", C_TEXT, "total"), ("\u2705 0", C_GREEN, "sukses"),
                         ("\u274c 0", C_RED, "gagal"), ("\u23ed\ufe0f 0", C_YELLOW, "skip")]:
            l = ctk.CTkLabel(sf, text=t, font=ctk.CTkFont(size=12, weight="bold"), text_color=c)
            l.pack(side="left", padx=12); self.slbl[k] = l

        self.prog = ctk.CTkProgressBar(p, height=5, fg_color="#2d3436", progress_color=C_GREEN)
        self.prog.pack(fill="x", padx=8, pady=4); self.prog.set(0)
        self.prog_lbl = ctk.CTkLabel(p, text="Menunggu...", font=ctk.CTkFont(size=10), text_color=C_MUTED)
        self.prog_lbl.pack(padx=8, anchor="w")

        self.log_text = ctk.CTkTextbox(p, font=ctk.CTkFont(family="Consolas", size=10),
                                        fg_color="#0d1117", text_color="#c9d1d9", corner_radius=8)
        self.log_text.pack(fill="both", expand=True, padx=8, pady=(4, 4))

        bb = ctk.CTkFrame(p, fg_color="transparent"); bb.pack(fill="x", padx=8, pady=(0, 8))
        ctk.CTkButton(bb, text="\U0001f4ca Buka Report", height=28, font=ctk.CTkFont(size=10),
                      fg_color=C_ACCENT, command=self._open_report).pack(side="left", padx=(0, 4))
        ctk.CTkButton(bb, text="\U0001f4c1 Folder", height=28, font=ctk.CTkFont(size=10),
                      fg_color=C_ACCENT, command=lambda: os.startfile(str(BASE_DIR))).pack(side="left")
        ctk.CTkButton(bb, text="\U0001f5d1 Clear", height=28, font=ctk.CTkFont(size=10),
                      fg_color=C_ACCENT, command=lambda: self.log_text.delete("1.0", "end")).pack(side="right")

    def _sep(self, p, t):
        f = ctk.CTkFrame(p, fg_color="transparent"); f.pack(fill="x", padx=12, pady=(8, 3))
        ctk.CTkLabel(f, text=t, font=ctk.CTkFont(size=12, weight="bold"), text_color=C_TEXT).pack(anchor="w")

    # ══════════════════════════════════════════════════════════════
    # DATA
    # ══════════════════════════════════════════════════════════════
    def _browse(self):
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")], initialdir=str(BASE_DIR))
        if p:
            self.excel_path.set(p)
            self._load_excel_data()

    def _load_excel_data(self):
        path = self.excel_path.get()
        if not Path(path).is_absolute():
            path = str(BASE_DIR / path)
        if not Path(path).exists():
            self._qlog(f"File tidak ditemukan: {path}"); return
        try:
            wb = openpyxl.load_workbook(path); ws = wb.active
            self.data_list = []
            ds, ps, bs = set(), set(), set()
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not any(row): continue
                d = str(row[0]).strip() if row[0] else ""
                po = str(row[1]).strip() if row[1] else ""
                u = str(row[2]).strip() if row[2] else ""
                n = str(row[3]).strip() if row[3] else ""
                b = str(row[4]).strip() if row[4] else ""
                c = str(row[5]).strip() if len(row) > 5 and row[5] else ""
                if n and b:
                    self.data_list.append({"desa": d, "posyandu": po, "usia": u, "nama": n, "bulan": b, "code": c})
                    if d: ds.add(d)
                    if po: ps.add(po)
                    if b: bs.add(b)
            self.cb_desa.configure(values=["Semua"] + sorted(ds))
            self.cb_posy.configure(values=["Semua"] + sorted(ps))
            self.cb_bula.configure(values=["Semua"] + sorted(bs))
            self._qlog(f"Loaded {len(self.data_list)} data dari {Path(path).name}")
            self._update_stats(total=len(self.data_list))
        except Exception as e:
            self._qlog(f"Error: {e}")

    def _on_desa(self, v):
        if v == "Semua":
            ps = set(d["posyandu"] for d in self.data_list if d["posyandu"])
        else:
            ps = set(d["posyandu"] for d in self.data_list if v.lower() in d["desa"].lower())
        self.cb_posy.configure(values=["Semua"] + sorted(ps))
        self.posy_var.set("Semua")

    def _get_filtered(self):
        data = list(self.data_list)
        if self.desa_var.get() != "Semua":
            t = self.desa_var.get().lower(); data = [d for d in data if t in d["desa"].lower()]
        if self.posy_var.get() != "Semua":
            t = self.posy_var.get().lower(); data = [d for d in data if t in d["posyandu"].lower()]
        if self.bulan_var.get() != "Semua":
            t = self.bulan_var.get().lower(); data = [d for d in data if t in d["bulan"].lower()]
        if self.usia_var.get() != "Semua":
            us = self.usia_var.get()
            if "+" in us: lo, hi = int(us.replace("+","")), 999
            elif "-" in us: p = us.split("-"); lo, hi = int(p[0]), int(p[1])
            else: lo = hi = int(us)
            data = [d for d in data if d["usia"].isdigit() and lo <= int(d["usia"]) <= hi]
        if self.nama_var.get().strip():
            t = self.nama_var.get().strip().lower(); data = [d for d in data if t in d["nama"].lower()]
        lim = int(self.limit_var.get() or 0)
        if lim > 0: data = data[:lim]
        return data

    def _preview(self):
        data = self._get_filtered()
        self.log_text.delete("1.0", "end")
        self._qlog(f"{'='*50}\n  PREVIEW: {len(data)} anak\n{'='*50}")
        for i, d in enumerate(data, 1):
            ct = f" [{d['code']}]" if d['code'] else ""
            self._qlog(f"  {i:3}. {d['nama']:<22} | {d['bulan']:<9} | {d['desa']}/{d['posyandu']}{ct}")
        self._update_stats(total=len(data))

    # ══════════════════════════════════════════════════════════════
    # BOT ENGINE (runs directly, no subprocess)
    # ══════════════════════════════════════════════════════════════
    def _start(self):
        if self.bot_running: return
        data = self._get_filtered()
        if not data: self._qlog("Tidak ada data!"); return

        self.bot_running = True
        self.stop_event.clear()
        self.stats = {"sukses": 0, "gagal": 0, "skip": 0, "total": len(data)}
        self._update_stats(**self.stats)
        self.prog.set(0)
        self.start_btn.configure(state="disabled", text="\u23f3 Berjalan...")
        self.stop_btn.configure(state="normal")
        self.prev_btn.configure(state="disabled")
        self.log_text.delete("1.0", "end")

        # Override bot globals
        bot.AUTO_APPROVE = True  # GUI always auto
        bot.INCLUDE_CODE = self.inccode_var.get()
        bot.REPORT_ROWS.clear()
        bot.CODE_SKIP_LIST.clear()
        bot.RUN_TIMESTAMP = datetime.now().strftime("%Y%m%d_%H%M%S")
        bot.REPORT_TXT = f"report_{bot.RUN_TIMESTAMP}.txt"
        bot.REPORT_MD = f"report_{bot.RUN_TIMESTAMP}.md"

        # Override bot.log to send to GUI
        original_log = bot.log
        def gui_log(msg):
            self.log_queue.put(msg)
            try:
                with open(bot.LOG_FILE, "a", encoding="utf-8") as f:
                    f.write(msg + "\n")
            except Exception:
                pass
        bot.log = gui_log

        # Override tanya to always approve
        bot.tanya = lambda q: "y"

        # Handle retry filter
        if self.retry_var.get():
            report_files = sorted(Path(".").glob("report_*.md"), reverse=True)
            sukses_keys = set()
            if report_files:
                gui_log(f"  [RETRY] Baca: {report_files[0]}")
                with open(report_files[0], "r", encoding="utf-8") as rf:
                    for line in rf:
                        if "BERHASIL DISIMPAN" in line and line.strip().startswith("|"):
                            cols = [c.strip() for c in line.split("|")]
                            if len(cols) >= 8:
                                sukses_keys.add(f"{cols[3]}|{cols[4]}|{cols[5]}|{cols[7]}".upper())
                before = len(data)
                data = [d for d in data if f"{d['nama']}|{d['desa']}|{d['posyandu']}|{d['bulan']}".upper() not in sukses_keys]
                gui_log(f"  [RETRY] {before - len(data)} skip, {len(data)} tersisa")
                self.stats["total"] = len(data)

        if not data:
            gui_log("Semua sudah berhasil!")
            self._bot_done(); return

        self.bot_thread = threading.Thread(target=self._run_engine, args=(data, gui_log), daemon=True)
        self.bot_thread.start()

    def _run_engine(self, data_list, gui_log):
        """Run the bot engine in a separate thread with its own asyncio loop."""
        loop = asyncio.new_event_loop()
        asyncio.set_event_loop(loop)
        try:
            loop.run_until_complete(self._engine_async(data_list, gui_log))
        except Exception as e:
            gui_log(f"ERROR: {e}")
        finally:
            loop.close()
            self.log_queue.put("__DONE__")

    async def _engine_async(self, data_list, gui_log):
        from playwright.async_api import async_playwright

        gui_log(f"\n{'='*50}")
        gui_log(f"  Memulai proses {len(data_list)} anak...")
        gui_log(f"{'='*50}")

        async with async_playwright() as pw:
            browser = await pw.chromium.launch(headless=False, args=["--start-maximized"])

            # Session handling
            has_session = Path(bot.SESSION_FILE).exists()
            if has_session:
                try:
                    context = await browser.new_context(storage_state=bot.SESSION_FILE, no_viewport=True)
                    page = await context.new_page()
                    await page.goto(bot.DAFTAR_URL, wait_until="domcontentloaded", timeout=20000)
                    await page.wait_for_timeout(2000)
                    if "login" in page.url.lower():
                        gui_log("  Sesi expired. Login ulang...")
                        await self._gui_login(page, gui_log)
                    else:
                        gui_log("  OK Sesi valid")
                except Exception:
                    context = await browser.new_context(no_viewport=True)
                    page = await context.new_page()
                    await self._gui_login(page, gui_log)
            else:
                context = await browser.new_context(no_viewport=True)
                page = await context.new_page()
                await self._gui_login(page, gui_log)

            await page.context.storage_state(path=bot.SESSION_FILE)

            # Process loop
            total = len(data_list)
            for i, data in enumerate(data_list, 1):
                if self.stop_event.is_set():
                    gui_log(f"\n  STOP oleh user pada data ke-{i}")
                    break
                hasil = await bot.proses_satu_balita(page, data, i, total)
                if hasil == "sukses":
                    self.stats["sukses"] += 1
                elif hasil == "code_skip":
                    self.stats["skip"] += 1
                elif hasil == "skip":
                    self.stats["gagal"] += 1
                self.log_queue.put("__UPDATE_STATS__")
                await page.wait_for_timeout(500 if hasil == "code_skip" else 1000)

            # Write reports
            bot.write_reports()
            gui_log(f"\n{'='*50}")
            gui_log(f"  SELESAI! Sukses={self.stats['sukses']} Gagal={self.stats['gagal']} Skip={self.stats['skip']}")
            gui_log(f"  Report: {bot.REPORT_TXT}")
            gui_log(f"{'='*50}")

            await browser.close()

    async def _gui_login(self, page, gui_log):
        """Handle login via GUI button instead of terminal input()."""
        gui_log("\n  LOGIN DIPERLUKAN!")
        gui_log("  Silakan login di browser yang terbuka,")
        gui_log("  lalu klik tombol 'Sudah Login' di bawah.\n")
        await page.goto(f"{bot.BASE_URL}/login_sisfo/index.php/login2.html")

        # Show login button in GUI
        self.login_event.clear()
        self.log_queue.put("__SHOW_LOGIN__")

        # Wait for user to click the login button
        while not self.login_event.is_set():
            await asyncio.sleep(0.5)
            if self.stop_event.is_set():
                return

        self.log_queue.put("__HIDE_LOGIN__")
        gui_log("  OK Login selesai!")

    def _confirm_login(self):
        self.login_event.set()

    def _stop(self):
        self.stop_event.set()
        self._qlog("\n  Menghentikan bot...")

    def _bot_done(self):
        self.bot_running = False
        self.start_btn.configure(state="normal", text="\u25b6  MULAI PROSES")
        self.stop_btn.configure(state="disabled")
        self.prev_btn.configure(state="normal")
        self.prog.set(1.0)
        self.prog_lbl.configure(text="Selesai!")

    # ══════════════════════════════════════════════════════════════
    # LOG POLLING
    # ══════════════════════════════════════════════════════════════
    def _poll_log(self):
        while not self.log_queue.empty():
            msg = self.log_queue.get_nowait()
            if msg == "__DONE__":
                self._bot_done()
                self._qlog("\n[OK] Bot selesai!")
            elif msg == "__UPDATE_STATS__":
                self._update_stats(**self.stats)
                p = self.stats["sukses"] + self.stats["gagal"] + self.stats["skip"]
                t = self.stats["total"]
                if t > 0:
                    self.prog.set(min(p / t, 1.0))
                    self.prog_lbl.configure(text=f"{p}/{t} ({p*100//t}%)")
            elif msg == "__SHOW_LOGIN__":
                self.login_btn.pack(fill="x", pady=(6, 0))
            elif msg == "__HIDE_LOGIN__":
                self.login_btn.pack_forget()
            else:
                self._qlog(msg)
        self.after(80, self._poll_log)

    def _qlog(self, msg):
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")

    def _update_stats(self, total=0, sukses=0, gagal=0, skip=0):
        self.slbl["total"].configure(text=f"Data: {total}")
        self.slbl["sukses"].configure(text=f"\u2705 {sukses}")
        self.slbl["gagal"].configure(text=f"\u274c {gagal}")
        self.slbl["skip"].configure(text=f"\u23ed\ufe0f {skip}")

    def _open_report(self):
        r = sorted(BASE_DIR.glob("report_*.xlsx"), reverse=True)
        if r: os.startfile(str(r[0]))
        else: self._qlog("Tidak ada report!")


if __name__ == "__main__":
    app = BotSigiziApp()
    app.mainloop()
