"""
=============================================================
  Bot Otomatisasi Input Data KIA - SiGizi Kesga Kemkes
  VERSION 7.0 - Multi-Mode CLI
=============================================================
  v7 FEATURES:
  - [CLI] argparse: --desa, --posyandu, --bulan, --usia,
         --nama, --retry, --auto, --limit, --dry-run,
         --include-code, --excel
  - [FIX] Usia dinamis: 0-59 / >59 Bulan
  - [FIX] Select2 exact-match dropdown
  - [FIX] Progressive name search
  - [NEW] Auto-skip anak dengan Code terisi
  - [NEW] Detailed report: TXT + MD + XLSX
  - [NEW] Retry mode dari report sebelumnya
  - Mode konfirmasi: y/n/a/q
=============================================================
"""

import argparse
import asyncio
import random
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
from playwright.async_api import async_playwright


def parse_args():
    p = argparse.ArgumentParser(
        prog="bot_sigizi_v7",
        description="Bot Otomatisasi Input Data KIA - SiGizi Kesga v7",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
CONTOH PENGGUNAAN:
  py bot_sigizi_v7.py                          # Proses semua data
  py bot_sigizi_v7.py --auto                   # Auto tanpa konfirmasi
  py bot_sigizi_v7.py --desa Kasiguncu         # Hanya desa Kasiguncu
  py bot_sigizi_v7.py --posyandu "Melati 1"    # Hanya posyandu Melati 1
  py bot_sigizi_v7.py --bulan Maret            # Hanya bulan Maret
  py bot_sigizi_v7.py --usia 0-24              # Hanya usia 0-24 bulan
  py bot_sigizi_v7.py --nama Wahyu             # Hanya anak bernama Wahyu
  py bot_sigizi_v7.py --retry                  # Retry yang gagal saja
  py bot_sigizi_v7.py --retry --auto           # Retry + auto mode
  py bot_sigizi_v7.py --dry-run                # Preview saja
  py bot_sigizi_v7.py --limit 10               # Proses 10 anak pertama
  py bot_sigizi_v7.py --include-code           # Proses anak yang ada Code
  py bot_sigizi_v7.py --desa Mapane --bulan Januari --auto
  py bot_sigizi_v7.py --excel data_lain.xlsx   # Pakai file Excel lain
""")

    # Filter modes
    p.add_argument("--desa", type=str, default=None,
                   help="Filter: hanya desa tertentu (partial match)")
    p.add_argument("--posyandu", type=str, default=None,
                   help="Filter: hanya posyandu tertentu (partial match)")
    p.add_argument("--bulan", type=str, default=None,
                   help="Filter: hanya bulan tertentu (misal: Januari)")
    p.add_argument("--usia", type=str, default=None,
                   help="Filter: rentang usia (misal: 0-24, 60+)")
    p.add_argument("--nama", type=str, default=None,
                   help="Filter: nama anak tertentu (partial match)")

    # Behavior modes
    p.add_argument("--retry", action="store_true",
                   help="Skip anak yang sudah BERHASIL di report sebelumnya")
    p.add_argument("--auto", action="store_true",
                   help="Mode auto: skip semua konfirmasi")
    p.add_argument("--limit", type=int, default=None,
                   help="Batasi jumlah anak yang diproses")
    p.add_argument("--dry-run", action="store_true",
                   help="Preview data saja tanpa browser")
    p.add_argument("--include-code", action="store_true",
                   help="Proses anak yang kolom Code-nya terisi")
    p.add_argument("--excel", type=str, default=None,
                   help="Path file Excel custom")

    return p.parse_args()


# ─── KONFIGURASI ────────────────────────────────────────────────────────────────
BASE_URL     = "https://sigizikesga.kemkes.go.id"
DAFTAR_URL   = f"{BASE_URL}/ppgbm/index.php/Balita/daftar.html"
EXCEL_FILE   = "data_balita_v5.xlsx"
SESSION_FILE = "session.json"
LOG_FILE     = "log_hasil.txt"

# Report files (detailed log)
RUN_TIMESTAMP = datetime.now().strftime("%Y%m%d_%H%M%S")
REPORT_TXT    = f"report_{RUN_TIMESTAMP}.txt"
REPORT_MD     = f"report_{RUN_TIMESTAMP}.md"

# Auto-detect tahun sekarang
TARGET_YEAR  = str(datetime.now().year)

BULAN_ANGKA = {
    "januari": 1,  "februari": 2,  "maret": 3,    "april": 4,
    "mei": 5,      "juni": 6,      "juli": 7,      "agustus": 8,
    "september": 9,"oktober": 10,  "november": 11, "desember": 12
}

# Usia values berdasarkan umur anak
# value="059" → 0 - 59 Bulan | value="590" → > 59 Bulan
# ────────────────────────────────────────────────────────────────────────────────

AUTO_APPROVE = False
INCLUDE_CODE = False
MAX_RETRY = 2

# Collectors for detailed report
REPORT_ROWS = []       # list of dict per processed child
CODE_SKIP_LIST = []    # list of dict for children skipped due to Code


def log(msg: str):
    print(msg)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(msg + "\n")


def add_report(nama, desa, posyandu, usia, bulan, code, nik, bulan_dipilih, status):
    """Tambah satu baris ke report collector."""
    REPORT_ROWS.append({
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "nama": nama, "desa": desa, "posyandu": posyandu,
        "usia": usia, "bulan": bulan, "code": code,
        "nik": nik, "bulan_dipilih": bulan_dipilih, "status": status
    })


def write_reports():
    """Tulis report ke TXT dan MD."""
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    # ── TXT ──
    with open(REPORT_TXT, "w", encoding="utf-8") as f:
        f.write(f"{'='*90}\n")
        f.write(f"  LAPORAN DETAIL BOT SIGIZI - {now}\n")
        f.write(f"{'='*90}\n\n")
        # Code-skipped
        if CODE_SKIP_LIST:
            f.write(f"--- ANAK DI-SKIP (KOLOM CODE TERISI) : {len(CODE_SKIP_LIST)} anak ---\n")
            for idx, d in enumerate(CODE_SKIP_LIST, 1):
                f.write(f"  {idx}. {d['nama']:<25} | Code: {d['code']:<6} | {d['desa']} / {d['posyandu']}\n")
            f.write("\n")
        # Processed
        f.write(f"--- HASIL PROSES : {len(REPORT_ROWS)} anak ---\n")
        f.write(f"{'No':<4} {'Timestamp':<20} {'Nama':<25} {'Desa':<15} {'Posyandu':<30} {'Usia':<6} {'Bulan':<10} {'Code':<6} {'NIK':<20} {'Bulan Dipilih':<20} {'Status'}\n")
        f.write(f"{'-'*170}\n")
        for idx, r in enumerate(REPORT_ROWS, 1):
            f.write(f"{idx:<4} {r['timestamp']:<20} {r['nama']:<25} {r['desa']:<15} {r['posyandu']:<30} {r['usia']:<6} {r['bulan']:<10} {r['code']:<6} {r['nik']:<20} {r['bulan_dipilih']:<20} {r['status']}\n")
        # Summary
        sukses_count = sum(1 for r in REPORT_ROWS if 'BERHASIL' in r['status'].upper())
        gagal_count = len(REPORT_ROWS) - sukses_count
        f.write(f"\n{'='*90}\n")
        f.write(f"  RINGKASAN: Berhasil={sukses_count} | Gagal/Skip={gagal_count} | Code-skip={len(CODE_SKIP_LIST)}\n")
        f.write(f"{'='*90}\n")

    # ── MD ──
    with open(REPORT_MD, "w", encoding="utf-8") as f:
        f.write(f"# 📋 Laporan Bot SiGizi\n\n")
        f.write(f"**Tanggal:** {now}\n\n")
        # Code-skipped
        if CODE_SKIP_LIST:
            f.write(f"## ⏭️ Anak Di-skip (Kolom Code Terisi) — {len(CODE_SKIP_LIST)} anak\n\n")
            f.write(f"| No | Nama | Code | Desa | Posyandu |\n")
            f.write(f"|----|------|------|------|----------|\n")
            for idx, d in enumerate(CODE_SKIP_LIST, 1):
                f.write(f"| {idx} | {d['nama']} | {d['code']} | {d['desa']} | {d['posyandu']} |\n")
            f.write("\n")
        # Processed
        f.write(f"## 📊 Hasil Proses — {len(REPORT_ROWS)} anak\n\n")
        f.write(f"| No | Timestamp | Nama | Desa | Posyandu | Usia | Bulan | Code | NIK | Bulan Dipilih | Status |\n")
        f.write(f"|----|-----------|------|------|----------|------|-------|------|-----|---------------|--------|\n")
        for idx, r in enumerate(REPORT_ROWS, 1):
            status_icon = "✅" if "BERHASIL" in r['status'].upper() else "❌"
            f.write(f"| {idx} | {r['timestamp']} | {r['nama']} | {r['desa']} | {r['posyandu']} | {r['usia']} | {r['bulan']} | {r['code']} | {r['nik']} | {r['bulan_dipilih']} | {status_icon} {r['status']} |\n")
        # Summary
        sukses_count = sum(1 for r in REPORT_ROWS if 'BERHASIL' in r['status'].upper())
        gagal_count = len(REPORT_ROWS) - sukses_count
        f.write(f"\n## 📈 Ringkasan\n\n")
        f.write(f"- ✅ **Berhasil:** {sukses_count}\n")
        f.write(f"- ❌ **Gagal/Skip:** {gagal_count}\n")
        f.write(f"- ⏭️ **Code-skip:** {len(CODE_SKIP_LIST)}\n")

    log(f"\n  📄 Report TXT: {REPORT_TXT}")
    log(f"  📄 Report MD : {REPORT_MD}")

    # ── EXCEL ──
    try:
        from openpyxl.styles import Font as XFont, PatternFill as XFill, Alignment as XAlign, Border as XBorder, Side as XSide
        from openpyxl.utils import get_column_letter

        REPORT_XLSX = f"report_{RUN_TIMESTAMP}.xlsx"
        xwb = openpyxl.Workbook()

        # Style definitions
        hdr_fill = XFill("solid", fgColor="4472C4")
        hdr_font = XFont(name="Segoe UI", bold=True, color="FFFFFF", size=11)
        grn_fill = XFill("solid", fgColor="C6EFCE")
        red_fill = XFill("solid", fgColor="FFC7CE")
        ylw_fill = XFill("solid", fgColor="FFEB9C")
        title_font = XFont(name="Segoe UI", bold=True, size=14, color="1F4E79")
        nrm_font = XFont(name="Segoe UI", size=10)
        bld_font = XFont(name="Segoe UI", bold=True, size=10)
        thin_bdr = XBorder(
            left=XSide(style="thin", color="D9D9D9"), right=XSide(style="thin", color="D9D9D9"),
            top=XSide(style="thin", color="D9D9D9"), bottom=XSide(style="thin", color="D9D9D9"))
        ctr = XAlign(horizontal="center", vertical="center")
        lft = XAlign(horizontal="left", vertical="center")

        # ── Sheet 1: Hasil Proses ──
        ws1 = xwb.active
        ws1.title = "Hasil Proses"
        ws1.merge_cells("A1:K1")
        ws1["A1"] = "LAPORAN HASIL INPUT DATA KIA - SiGizi Kesga"
        ws1["A1"].font = title_font
        ws1["A1"].alignment = XAlign(horizontal="center")
        ws1.merge_cells("A2:K2")
        ws1["A2"] = f"Tanggal: {now}"
        ws1["A2"].font = XFont(name="Segoe UI", size=10, italic=True, color="666666")
        ws1["A2"].alignment = XAlign(horizontal="center")

        headers = ["No", "Timestamp", "Nama Anak", "Desa", "Posyandu", "Usia (Bln)", "Bulan", "Code", "NIK", "Bulan Dipilih", "Status"]
        widths = [5, 20, 22, 16, 28, 10, 12, 8, 20, 18, 22]
        for ci, h in enumerate(headers, 1):
            c = ws1.cell(row=4, column=ci, value=h)
            c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, ctr, thin_bdr
            ws1.column_dimensions[get_column_letter(ci)].width = widths[ci-1]

        for ri, r in enumerate(REPORT_ROWS, 1):
            vals = [ri, r["timestamp"], r["nama"], r["desa"], r["posyandu"],
                    r["usia"], r["bulan"], r["code"], r["nik"], r["bulan_dipilih"], r["status"]]
            for ci, v in enumerate(vals, 1):
                c = ws1.cell(row=4+ri, column=ci, value=v)
                c.font, c.border = nrm_font, thin_bdr
                c.alignment = ctr if ci in (1, 6) else lft
                if ci == 11:
                    c.alignment = ctr
                    if "BERHASIL" in str(v).upper():
                        c.fill = grn_fill
                        c.font = XFont(name="Segoe UI", size=10, color="006100")
                    else:
                        c.fill = red_fill
                        c.font = XFont(name="Segoe UI", size=10, color="9C0006")
                elif ci == 9 and v and v != "-":
                    c.font = XFont(name="Consolas", size=10)
        ws1.freeze_panes = "A5"
        ws1.auto_filter.ref = f"A4:K{4+len(REPORT_ROWS)}"

        # ── Sheet 2: Code-skip ──
        ws2 = xwb.create_sheet("Code-skip")
        ws2.merge_cells("A1:E1")
        ws2["A1"] = "ANAK DI-SKIP (KOLOM CODE TERISI)"
        ws2["A1"].font = title_font
        ws2["A1"].alignment = XAlign(horizontal="center")
        skip_h = ["No", "Nama Anak", "Code", "Desa", "Posyandu"]
        skip_w = [5, 22, 22, 16, 28]
        for ci, h in enumerate(skip_h, 1):
            c = ws2.cell(row=3, column=ci, value=h)
            c.font, c.fill, c.alignment, c.border = hdr_font, XFill("solid", fgColor="FFC000"), ctr, thin_bdr
            ws2.column_dimensions[get_column_letter(ci)].width = skip_w[ci-1]
        for ri, d in enumerate(CODE_SKIP_LIST, 1):
            vals = [ri, d["nama"], d["code"], d["desa"], d["posyandu"]]
            for ci, v in enumerate(vals, 1):
                c = ws2.cell(row=3+ri, column=ci, value=v)
                c.font, c.fill, c.border = nrm_font, ylw_fill, thin_bdr
                c.alignment = ctr if ci in (1, 3) else lft
        ws2.freeze_panes = "A4"

        # ── Sheet 3: Ringkasan ──
        ws3 = xwb.create_sheet("Ringkasan")
        ws3.merge_cells("A1:C1")
        ws3["A1"] = "RINGKASAN LAPORAN"
        ws3["A1"].font = title_font
        ws3["A1"].alignment = XAlign(horizontal="center")
        for ci, h in enumerate(["Keterangan", "Jumlah", "Persentase"], 1):
            c = ws3.cell(row=3, column=ci, value=h)
            c.font, c.fill, c.alignment, c.border = hdr_font, hdr_fill, ctr, thin_bdr
        ws3.column_dimensions["A"].width = 28
        ws3.column_dimensions["B"].width = 12
        ws3.column_dimensions["C"].width = 15

        total_all = sukses_count + gagal_count + len(CODE_SKIP_LIST)
        summary = [
            ("Total Data", total_all, None),
            ("Diproses", sukses_count + gagal_count, None),
            ("Berhasil Disimpan", sukses_count, grn_fill),
            ("Gagal / Tidak Ditemukan", gagal_count, red_fill),
            ("Di-skip (Code Terisi)", len(CODE_SKIP_LIST), ylw_fill),
        ]
        for ri, (label, cnt, fill) in enumerate(summary, 1):
            pct = f"{cnt/total_all*100:.1f}%" if total_all > 0 else "0%"
            for ci, v in enumerate([label, cnt, pct], 1):
                c = ws3.cell(row=3+ri, column=ci, value=v)
                c.font, c.border = bld_font, thin_bdr
                c.alignment = ctr if ci >= 2 else lft
                if fill:
                    c.fill = fill

        xwb.save(REPORT_XLSX)
        log(f"  📊 Report XLSX: {REPORT_XLSX}")
    except Exception as e:
        log(f"  ! Gagal buat Excel: {e}")


def tanya(pertanyaan: str) -> str:
    global AUTO_APPROVE
    if AUTO_APPROVE:
        log(f"   [AUTO] {pertanyaan} -> y")
        return "y"
    print(f"\n   +-- KONFIRMASI ------")
    print(f"   |  {pertanyaan}")
    print(f"   |  y=Lanjut  n=Skip  a=Auto semua  q=Berhenti")
    print(f"   +--------------------")
    while True:
        jawab = input("   >> Pilihan [y/n/a/q]: ").strip().lower()
        if jawab in ("y", "n", "q", "a"):
            if jawab == "a":
                AUTO_APPROVE = True
                log(f"   [INFO] Mode AUTO aktif")
                return "y"
            log(f"   [USER] {pertanyaan} -> {jawab}")
            return jawab
        print("   Ketik y, n, a, atau q")


def parse_bulan_angka(text: str) -> int:
    text = text.strip().lower()
    for nama, angka in BULAN_ANGKA.items():
        if nama in text:
            return angka
    return -1


def baca_excel(path: str) -> list[dict]:
    """
    Baca file Excel v2. Kolom:
      A: Desa | B: Posyandu | C: Usia (Bulan) | D: Nama | E: Bulan | F: Code
    """
    wb = openpyxl.load_workbook(path)
    ws = wb.active
    data = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not any(row):
            continue
        desa     = str(row[0]).strip() if row[0] else ""
        posyandu = str(row[1]).strip() if row[1] else ""
        usia     = str(row[2]).strip() if row[2] else ""
        nama     = str(row[3]).strip() if row[3] else ""
        bulan    = str(row[4]).strip() if row[4] else ""
        code     = str(row[5]).strip() if len(row) > 5 and row[5] else ""
        if nama and bulan:
            data.append({
                "desa": desa, "posyandu": posyandu,
                "usia": usia, "nama": nama, "bulan": bulan,
                "code": code
            })
    log(f"Total data di Excel: {len(data)} baris")
    return data


# ─── HELPER: SET SELECT2 ─────────────────────────────────────────────────────────

async def set_select2(page, select_name: str, pilihan_text: str, urutan: int = 0) -> bool:
    """
    Isi dropdown Select2.
    - select_name : name attribute dari <select> (misal 'kel' atau 'POSY')
    - pilihan_text: teks yang mau dicari/dipilih
    - urutan      : fallback index (0=pertama, 1=kedua)
    """
    try:
        # Cari span.select2-container setelah <select name=...>
        container = page.locator(
            f"select[name='{select_name}'] + span.select2-container"
        ).first

        # Fallback berdasarkan urutan
        if not await container.is_visible(timeout=1500):
            log(f"   [debug] Selector langsung tidak ketemu, coba urutan ke-{urutan}")
            all_c = page.locator("span.select2-container")
            total = await all_c.count()
            if urutan < total:
                container = all_c.nth(urutan)
            else:
                log(f"   ! Select2 '{select_name}' tidak ditemukan (total={total})")
                return False

        # Klik untuk buka dropdown
        await container.click(timeout=5000)
        await page.wait_for_timeout(700)

        # Cari search field
        search_box = page.locator(
            ".select2-dropdown .select2-search__field, "
            ".select2-container--open .select2-search__field"
        ).first
        await search_box.wait_for(state="visible", timeout=4000)
        await search_box.fill("")

        # Ketik lebih banyak karakter untuk filter yang lebih akurat
        # Gunakan minimal 15 karakter atau seluruh teks
        type_len = min(len(pilihan_text), 15)
        await search_box.type(pilihan_text[:type_len], delay=80)
        await page.wait_for_timeout(1200)

        # ── Cari opsi yang PALING COCOK dari semua opsi ──────────────
        opsi_all = page.locator(".select2-results__option")
        count = await opsi_all.count()
        log(f"   [debug] Jumlah opsi dropdown: {count}")

        if count == 0:
            log(f"   ! Tidak ada opsi untuk '{pilihan_text}'")
            return False

        # Log semua opsi yang muncul
        all_options_text = []
        for i in range(count):
            teks = (await opsi_all.nth(i).text_content() or "").strip()
            all_options_text.append(teks)
        log(f"   [debug] Opsi tersedia: {all_options_text}")

        # PRIORITAS 1: Exact match (case-insensitive)
        klik_done = False
        target_lower = pilihan_text.lower().strip()
        for i, teks in enumerate(all_options_text):
            if teks.lower().strip() == target_lower:
                await opsi_all.nth(i).click(timeout=3000)
                log(f"   [debug] Exact match ditemukan: '{teks}'")
                klik_done = True
                break

        # PRIORITAS 2: Target text terkandung dalam opsi
        if not klik_done:
            for i, teks in enumerate(all_options_text):
                if target_lower in teks.lower():
                    await opsi_all.nth(i).click(timeout=3000)
                    log(f"   [debug] Partial match (target in opsi): '{teks}'")
                    klik_done = True
                    break

        # PRIORITAS 3: Opsi terkandung dalam target text
        if not klik_done:
            for i, teks in enumerate(all_options_text):
                if teks.lower().strip() in target_lower and len(teks.strip()) > 3:
                    await opsi_all.nth(i).click(timeout=3000)
                    log(f"   [debug] Partial match (opsi in target): '{teks}'")
                    klik_done = True
                    break

        # PRIORITAS 4: Cari opsi yang mengandung kata-kata kunci dari target
        if not klik_done:
            # Pecah target jadi kata-kata penting (skip kata pendek)
            kata_kunci = [k for k in pilihan_text.split() if len(k) > 2]
            best_score = 0
            best_idx = -1
            for i, teks in enumerate(all_options_text):
                if "silahkan" in teks.lower() or "pilih" in teks.lower():
                    continue
                teks_lower = teks.lower()
                score = sum(1 for k in kata_kunci if k.lower() in teks_lower)
                if score > best_score:
                    best_score = score
                    best_idx = i
            if best_idx >= 0:
                await opsi_all.nth(best_idx).click(timeout=3000)
                log(f"   [debug] Best keyword match ({best_score}/{len(kata_kunci)}): '{all_options_text[best_idx]}'")
                klik_done = True

        # PRIORITAS 5: Pilih opsi pertama yang bukan placeholder
        if not klik_done:
            for i, teks in enumerate(all_options_text):
                if teks and "silahkan" not in teks.lower() and "pilih" not in teks.lower():
                    await opsi_all.nth(i).click(timeout=3000)
                    log(f"   ! Tidak ada match, fallback pilih: '{teks}'")
                    klik_done = True
                    break

        if not klik_done:
            log(f"   ! Tidak ada opsi valid untuk '{pilihan_text}'")
            return False

        await page.wait_for_timeout(400)
        log(f"   OK Dropdown '{select_name}' = {pilihan_text}")
        return True

    except Exception as e:
        log(f"   ! Error Select2 '{select_name}': {e}")
        return False


# ─── PROSES UTAMA ────────────────────────────────────────────────────────────────

async def proses_satu_balita(page, data: dict, nomor: int, total: int) -> str:
    nama  = data["nama"]
    bulan = data["bulan"]
    code  = data["code"]

    # ── AUTO-SKIP jika kolom Code terisi DAN bukan M/P ──────────────
    code_upper = code.strip().upper() if code else ""
    if code and code_upper not in ("M", "P") and not INCLUDE_CODE:
        log(f"\n[{nomor}/{total}] SKIP (Code terisi): {nama} | Code: {code} | {data['desa']} / {data['posyandu']}")
        CODE_SKIP_LIST.append({
            "nama": nama, "code": code,
            "desa": data["desa"], "posyandu": data["posyandu"],
            "usia": data["usia"] or "-", "bulan": bulan
        })
        return "code_skip"

    print(f"\n{'='*60}")
    print(f"  DATA [{nomor}/{total}]")
    print(f"  Nama     : {nama}")
    print(f"  Desa     : {data['desa']}")
    print(f"  Posyandu : {data['posyandu']}")
    print(f"  Usia     : {data['usia'] or '-'}")
    print(f"  Bulan    : {bulan} {TARGET_YEAR}")
    print(f"{'='*60}")
    log(f"\n[{nomor}/{total}] Nama: {nama} | Bulan: {bulan}")

    # ── KONFIRMASI 1 ─────────────────────────────────────────────────
    jwb = tanya(f"Proses data '{nama}' - {bulan} {TARGET_YEAR}?")
    if jwb == "q": return "quit"
    if jwb == "n":
        log(f"   >> Skip: {nama}")
        return "skip"

    # ── STEP 1: Buka halaman Daftar Balita ──────────────────────────
    log(f"\n   STEP 1: Buka halaman Daftar Balita")
    try:
        await page.goto(DAFTAR_URL, wait_until="domcontentloaded", timeout=30000)
        await page.wait_for_timeout(2000)
        log(f"   OK Halaman terbuka")
    except Exception as e:
        log(f"   FAIL Gagal buka halaman: {e}")
        return "skip"

    # Debug: tampilkan select fields
    select_names = await page.evaluate(
        "() => Array.from(document.querySelectorAll('select')).map(s => s.name || s.id || '?')"
    )
    log(f"   [debug] Select fields: {select_names}")

    # ── KONFIRMASI 2: Isi filter ─────────────────────────────────────
    jwb = tanya(f"Isi filter Desa='{data['desa']}', Posyandu='{data['posyandu']}', Nama='{nama}'?")
    if jwb == "q": return "quit"
    if jwb == "n": return "skip"

    # ══════════════════════════════════════════════════════════════════
    # ── DROPDOWN FLOW: DESA dulu → TUNGGU → baru POSYANDU ──────────
    # ══════════════════════════════════════════════════════════════════

    # ── Desa/Kelurahan (name='kel', urutan ke-0) ─────────────────────
    log(f"   >> Isi Desa/Kelurahan: '{data['desa']}'")
    desa_ok = await set_select2(page, "kel", data["desa"], urutan=0)

    if not desa_ok:
        log(f"   FAIL Desa '{data['desa']}' gagal dipilih!")
        return "skip"

    # PENTING: Tunggu Posyandu populate setelah Desa dipilih
    log(f"   >> Tunggu dropdown Posyandu load setelah Desa dipilih...")
    await page.wait_for_timeout(2000)

    # ── Posyandu (name='POSY', urutan ke-1) ──────────────────────────
    log(f"   >> Isi Posyandu: '{data['posyandu']}'")
    posy_ok = await set_select2(page, "POSY", data["posyandu"], urutan=1)

    if not posy_ok:
        log(f"   ! Posyandu '{data['posyandu']}' gagal, coba tunggu lebih lama...")
        await page.wait_for_timeout(2000)
        posy_ok = await set_select2(page, "POSY", data["posyandu"], urutan=1)
        if not posy_ok:
            log(f"   FAIL Posyandu gagal dipilih setelah retry!")
            return "skip"

    await page.wait_for_timeout(500)

    # ── Usia (dinamis: 0-59 atau >59 berdasarkan data Excel) ──────────
    try:
        usia_num = int(data["usia"]) if data["usia"] and str(data["usia"]).isdigit() else 0
        if usia_num >= 60:
            usia_value = "590"   # > 59 Bulan
            usia_label = "> 59 Bulan"
        else:
            usia_value = "059"   # 0 - 59 Bulan
            usia_label = "0 - 59 Bulan"
        sel = page.locator("select[name='usia']")
        if await sel.is_visible(timeout=1000):
            await sel.select_option(value=usia_value)
            log(f"   OK Usia: {usia_label} (value={usia_value}, data={data['usia']})")
    except Exception as e:
        log(f"   ! Usia: {e}")

    # ══════════════════════════════════════════════════════════════════
    # ── HELPER: Isi nama + Cari + Cek hasil ─────────────────────────
    # ══════════════════════════════════════════════════════════════════

    async def _isi_nama_dan_cari(search_term: str) -> bool:
        """Isi field nama dengan search_term, klik Cari Data, return True jika ada hasil."""
        # Isi field nama
        filled = False
        for selector in [
            "input[name='nama']", "input[name='nm_balita']",
            "input[placeholder*='Nama']", "input[placeholder*='nama']"
        ]:
            try:
                el = page.locator(selector).first
                if await el.is_visible(timeout=1000):
                    await el.clear()
                    await el.fill(search_term)
                    log(f"   OK Nama field diisi: '{search_term}'")
                    filled = True
                    break
            except Exception:
                continue
        if not filled:
            try:
                inputs = await page.locator("input[type='text']:visible").all()
                if inputs:
                    await inputs[-1].clear()
                    await inputs[-1].fill(search_term)
                    log(f"   OK Nama field diisi (fallback): '{search_term}'")
                    filled = True
            except Exception as e:
                log(f"   ! Nama field error: {e}")
                return False

        if not filled:
            return False

        # Klik tombol Cari Data
        cari_clicked = False
        for selector in [
            "button:has-text('Cari Data')", "a:has-text('Cari Data')",
            "input[value*='Cari']", "button[type='submit']"
        ]:
            try:
                btn = page.locator(selector).first
                if await btn.is_visible(timeout=1500):
                    await btn.click()
                    await page.wait_for_timeout(2500)
                    log(f"   OK Klik Cari Data")
                    cari_clicked = True
                    break
            except Exception:
                continue

        if not cari_clicked:
            log(f"   ! Tombol Cari Data tidak ditemukan")
            return False

        # Cek apakah ada hasil di tabel
        try:
            rows = await page.locator("table tbody tr").all()
            if not rows:
                log(f"   [cek] Tidak ada baris hasil untuk '{search_term}'")
                return False

            first_row_text = (await rows[0].text_content() or "").strip().lower()
            # Cek indikator "tidak ditemukan" / empty
            no_result_keywords = ["tidak ditemukan", "no data", "data kosong", "tidak ada data"]
            for kw in no_result_keywords:
                if kw in first_row_text:
                    log(f"   [cek] Tidak ada hasil untuk '{search_term}' ('{kw}')")
                    return False

            # Cek apakah ada link input_kia (indikator pasti ada data)
            kia_links = page.locator("a[href*='input_kia']")
            kia_count = await kia_links.count()
            if kia_count > 0:
                log(f"   [cek] DITEMUKAN {kia_count} hasil untuk '{search_term}'")
                return True

            # Ada baris tapi tidak ada link input_kia, anggap tidak match
            log(f"   [cek] Ada baris tapi tidak ada link input_kia untuk '{search_term}'")
            return False

        except Exception as e:
            log(f"   [cek] Error cek hasil: {e}")
            return False

    # ══════════════════════════════════════════════════════════════════
    # ── PROGRESSIVE NAME SEARCH: Full → Kata 1 → Kata 2 → ... ──────
    # ══════════════════════════════════════════════════════════════════

    # ── KONFIRMASI 3: Klik Cari Data ─────────────────────────────────
    jwb = tanya("Klik 'Cari Data'?")
    if jwb == "q": return "quit"
    if jwb == "n": return "skip"

    # Bangun daftar search terms: [full nama, kata1, kata2, ...]
    # Skip awalan umum yang terlalu banyak hasil (MOH, MUH, dll)
    # Skip kata yang terlalu pendek (< 3 huruf) karena terlalu banyak hasil
    SKIP_PREFIXES = {"MOH", "MUH", "MOHAMMAD", "MUHAMMAD", "MOH.", "MUH."}
    MIN_KATA_LEN = 3
    kata_kata = nama.split()
    search_terms = [nama]  # Full nama selalu pertama
    if len(kata_kata) >= 2:
        for kata in kata_kata:
            if kata.upper().rstrip(".") in {p.rstrip(".") for p in SKIP_PREFIXES}:
                log(f"   [search] Skip kata '{kata}' (awalan umum)")
                continue
            if len(kata) < MIN_KATA_LEN:
                log(f"   [search] Skip kata '{kata}' (terlalu pendek)")
                continue
            if kata not in search_terms:  # Hindari duplikat jika nama 1 kata
                search_terms.append(kata)

    log(f"   [search] Strategi pencarian: {search_terms}")

    search_berhasil = False
    used_search_term = nama

    for idx, term in enumerate(search_terms):
        if idx == 0:
            log(f"\n   >> Coba search dengan FULL NAMA: '{term}'")
        else:
            log(f"\n   >> Full nama tidak ditemukan, coba KATA KE-{idx}: '{term}'")

        found = await _isi_nama_dan_cari(term)
        if found:
            # Jika search term BERBEDA dari nama lengkap (berarti pakai per-kata),
            # verifikasi bahwa hasil pertama mengandung minimal 1 kata dari nama target.
            if term != nama:
                try:
                    first_row_text = (await page.locator("table tbody tr:first-child").text_content() or "").upper()
                    nama_kata = [k.upper() for k in nama.split() if len(k) >= MIN_KATA_LEN
                                 and k.upper().rstrip(".") not in {p.rstrip(".") for p in SKIP_PREFIXES}]
                    match_ok = any(k in first_row_text for k in nama_kata)
                    if not match_ok:
                        log(f"   ✗ Hasil '{term}' tidak cocok dengan nama target '{nama}' — SKIP term ini")
                        continue
                except Exception:
                    pass  # Kalau gagal cek, tetap lanjut
            search_berhasil = True
            used_search_term = term
            log(f"   ✓ BERHASIL ditemukan dengan search term: '{term}'")
            break
        else:
            log(f"   ✗ Tidak ditemukan dengan: '{term}'")

    if not search_berhasil:
        log(f"   FAIL Nama '{nama}' tidak ditemukan dengan semua variasi pencarian!")
        add_report(nama, data["desa"], data["posyandu"], data["usia"] or "-",
                   bulan, code or "-", "-", "-", "TIDAK DITEMUKAN")
        return "skip"

    # ── Ambil NIK dari hasil search ───────────────────────────────────
    nik_found = "-"
    try:
        first_row = page.locator("table tbody tr:first-child")
        cells = await first_row.locator("td").all()
        if len(cells) >= 2:
            nik_found = (await cells[1].text_content() or "-").strip()
        hasil_text = (await first_row.text_content() or "")
        hasil_text = " ".join(hasil_text.split())[:80]
        log(f"   [hasil] {hasil_text}")
        log(f"   [NIK] {nik_found}")
    except Exception:
        hasil_text = "(tidak bisa baca)"

    search_info = f" (dicari: '{used_search_term}')" if used_search_term != nama else ""
    jwb = tanya(f"Klik 'Input KIA' untuk: {hasil_text[-60:]}?{search_info}")
    if jwb == "q": return "quit"
    if jwb == "n": return "skip"

    try:
        input_kia_link = page.locator("a[href*='input_kia']").first
        await input_kia_link.wait_for(state="visible", timeout=8000)
        await input_kia_link.click()
        await page.wait_for_timeout(2500)
        log(f"   OK Masuk halaman Input KIA: {page.url}")
    except Exception as e:
        await page.screenshot(path=f"debug_{nama.replace(' ','_')}_kia.png")
        log(f"   FAIL Tombol Input KIA tidak ditemukan: {e}")
        return "skip"

    # ── STEP 5: Cari & konfirmasi bulan TARGET_YEAR ──────────────────
    log(f"\n   STEP 5: Cari bulan {bulan} {TARGET_YEAR} di tabel")
    target_angka = parse_bulan_angka(bulan)
    bulan_dipilih = "-"
    await page.wait_for_timeout(1500)

    try:
        rows = await page.locator("table tbody tr").all()
        log(f"   [debug] Total baris tabel: {len(rows)}")

        kandidat_target = []
        kandidat_lain   = []

        for i, row in enumerate(rows):
            cells = await row.locator("td").all()
            if len(cells) < 2:
                continue
            try:
                cell_text = (await cells[1].text_content() or "").strip()
                row_angka = parse_bulan_angka(cell_text)
                if row_angka == target_angka:
                    if TARGET_YEAR in cell_text:
                        kandidat_target.append((i + 1, cell_text, row))
                    else:
                        kandidat_lain.append((i + 1, cell_text, row))
            except Exception:
                continue

        pilihan = kandidat_target if kandidat_target else kandidat_lain
        if not pilihan:
            log(f"   FAIL Bulan '{bulan} {TARGET_YEAR}' tidak ditemukan di tabel")
            log(f"   INFO Kemungkinan: data bulan ini belum ada di SiGizi untuk anak ini")
            add_report(nama, data["desa"], data["posyandu"], data["usia"] or "-",
                       bulan, code or "-", nik_found, "-", "BULAN TIDAK ADA DI TABEL")
            return "skip"

        row_no, cell_text, target_row = pilihan[0]

        # ── KONFIRMASI 5 ─────────────────────────────────────────────
        jwb = tanya(f"Klik 'Pilih' pada baris {row_no}: '{cell_text}'?")
        if jwb == "q": return "quit"
        if jwb == "n": return "skip"

        pilih_btn = target_row.locator("a.btn, button").last
        await pilih_btn.click(timeout=5000)
        await page.wait_for_timeout(2000)
        bulan_dipilih = cell_text
        log(f"   OK Pilih: '{cell_text}'")

    except Exception as e:
        log(f"   FAIL Error cari bulan: {e}")
        return "skip"

    # ── STEP 6: Pilih jawaban pertanyaan (berdasarkan Code) ──────────
    # Code "M" → 2 random TIDAK, sisanya YA
    # Code "P" → 6 random TIDAK, sisanya YA
    # Code kosong → semua YA
    await page.wait_for_timeout(1000)

    try:
        ya_radios = page.locator("input[type='radio'][value='1']")
        tidak_radios = page.locator("input[type='radio'][value='2']")
        count = await ya_radios.count()

        # Tentukan jumlah TIDAK berdasarkan Code
        jumlah_tidak = 0
        if code_upper == "M":
            jumlah_tidak = min(2, count)
        elif code_upper == "P":
            jumlah_tidak = min(6, count)

        if jumlah_tidak > 0:
            log(f"\n   STEP 6: Code='{code_upper}' → {jumlah_tidak} TIDAK, {count - jumlah_tidak} YA")
        else:
            log(f"\n   STEP 6: Pilih YA pada semua {count} pertanyaan")

        try:
            pertanyaan_list = await page.locator("table tbody tr td:first-child").all_text_contents()
            pertanyaan_list = [p.strip() for p in pertanyaan_list if len(p.strip()) > 5]
            if pertanyaan_list:
                log(f"   Pertanyaan ({count} total):")
                for p in pertanyaan_list[:5]:
                    log(f"     - {p}")
                if len(pertanyaan_list) > 5:
                    log(f"     ... dan {len(pertanyaan_list)-5} lainnya")
        except Exception:
            log(f"   ({count} pertanyaan ditemukan)")

        # ── KONFIRMASI 6 ─────────────────────────────────────────────
        if jumlah_tidak > 0:
            jwb = tanya(f"Pilih {jumlah_tidak} TIDAK + {count - jumlah_tidak} YA (Code={code_upper})?")
        else:
            jwb = tanya(f"Pilih YA pada semua {count} pertanyaan?")
        if jwb == "q": return "quit"
        if jwb == "n": return "skip"

        # Pilih index mana yang dapat TIDAK (random)
        if jumlah_tidak > 0:
            tidak_indices = set(random.sample(range(count), jumlah_tidak))
        else:
            tidak_indices = set()

        for i in range(count):
            try:
                if i in tidak_indices:
                    await tidak_radios.nth(i).click(force=True, timeout=2000)
                    log(f"     [{i+1}/{count}] TIDAK")
                else:
                    await ya_radios.nth(i).click(force=True, timeout=2000)
            except Exception:
                pass

        if tidak_indices:
            log(f"   OK Jawaban: {count - jumlah_tidak} YA + {jumlah_tidak} TIDAK (posisi: {sorted(x+1 for x in tidak_indices)})")
        else:
            log(f"   OK Pilih YA pada {count} pertanyaan")

    except Exception as e:
        log(f"   ! Error pilih jawaban: {e}")

    # ── KONFIRMASI 7: SIMPAN ──────────────────────────────────────────
    print(f"\n   {'!'*50}")
    print(f"   !! KONFIRMASI TERAKHIR - DATA AKAN DISIMPAN !!")
    print(f"   !! Nama  : {nama}")
    print(f"   !! Bulan : {bulan} {TARGET_YEAR}")
    if code:
        print(f"   !! Code  : {code}")
    print(f"   {'!'*50}")

    jwb = tanya(f"SIMPAN data '{nama}' - {bulan} {TARGET_YEAR}?")
    if jwb == "q": return "quit"
    if jwb == "n":
        log(f"   >> Dibatalkan sebelum simpan")
        return "skip"

    try:
        page.once("dialog", lambda d: asyncio.ensure_future(d.accept()))
        simpan_btn = page.locator(
            "button[type='submit']:has-text('Simpan'), "
            "input[type='submit'][value*='Simpan'], "
            "button:has-text('Simpan')"
        ).first
        await simpan_btn.click(timeout=5000)
        await page.wait_for_timeout(3000)
        log(f"   OK Simpan berhasil")
        log(f"   SUKSES: {nama} - {bulan} {TARGET_YEAR}")
        add_report(nama, data["desa"], data["posyandu"], data["usia"] or "-",
                   bulan, code or "-", nik_found, bulan_dipilih, "BERHASIL DISIMPAN")
        return "sukses"

    except Exception as e:
        await page.screenshot(path=f"debug_{nama.replace(' ','_')}_simpan.png")
        log(f"   FAIL Gagal Simpan: {e}")
        add_report(nama, data["desa"], data["posyandu"], data["usia"] or "-",
                   bulan, code or "-", nik_found, bulan_dipilih, f"GAGAL SIMPAN: {e}")
        return "skip"


# ─── MAIN ────────────────────────────────────────────────────────────────────────

def parse_usia_range(usia_str):
    """Parse --usia argument: '0-24', '12-36', '60+', '60' → (min, max)."""
    if "+" in usia_str:
        return int(usia_str.replace("+", "")), 999
    if "-" in usia_str:
        parts = usia_str.split("-")
        return int(parts[0]), int(parts[1])
    val = int(usia_str)
    return val, val


def apply_filters(data_list, args):
    """Apply all CLI filters to data list."""
    original = len(data_list)
    filters_active = []

    # --desa
    if args.desa:
        target = args.desa.lower()
        data_list = [d for d in data_list if target in d["desa"].lower()]
        filters_active.append(f"Desa='{args.desa}'")

    # --posyandu
    if args.posyandu:
        target = args.posyandu.lower()
        data_list = [d for d in data_list if target in d["posyandu"].lower()]
        filters_active.append(f"Posyandu='{args.posyandu}'")

    # --bulan
    if args.bulan:
        target = args.bulan.lower()
        data_list = [d for d in data_list if target in d["bulan"].lower()]
        filters_active.append(f"Bulan='{args.bulan}'")

    # --usia
    if args.usia:
        usia_min, usia_max = parse_usia_range(args.usia)
        filtered = []
        for d in data_list:
            try:
                u = int(d["usia"]) if d["usia"] and str(d["usia"]).isdigit() else -1
                if usia_min <= u <= usia_max:
                    filtered.append(d)
            except ValueError:
                pass
        data_list = filtered
        filters_active.append(f"Usia={args.usia}")

    # --nama
    if args.nama:
        target = args.nama.lower()
        data_list = [d for d in data_list if target in d["nama"].lower()]
        filters_active.append(f"Nama='{args.nama}'")

    # --retry
    if args.retry:
        report_files = sorted(Path(".").glob("report_*.md"), reverse=True)
        sukses_keys = set()
        if report_files:
            log(f"  [RETRY] Ditemukan {len(report_files)} report file")
            for rfile in report_files:
                count_before = len(sukses_keys)
                with open(rfile, "r", encoding="utf-8") as rf:
                    for line in rf:
                        if "BERHASIL DISIMPAN" in line and line.strip().startswith("|"):
                            cols = [c.strip() for c in line.split("|")]
                            if len(cols) >= 8:
                                key = f"{cols[3]}|{cols[4]}|{cols[5]}|{cols[7]}".upper()
                                sukses_keys.add(key)
                added = len(sukses_keys) - count_before
                if added > 0:
                    log(f"    - {rfile.name}: +{added} sukses")
            log(f"  [RETRY] Total sukses dari semua report: {len(sukses_keys)}")
            before = len(data_list)
            data_list = [
                d for d in data_list
                if f"{d['nama']}|{d['desa']}|{d['posyandu']}|{d['bulan']}".upper() not in sukses_keys
            ]
            log(f"  [RETRY] {before - len(data_list)} sudah berhasil, {len(data_list)} tersisa")
        else:
            log("  [RETRY] Tidak ada report sebelumnya!")
        filters_active.append("Retry")

    # --limit
    if args.limit and args.limit > 0:
        data_list = data_list[:args.limit]
        filters_active.append(f"Limit={args.limit}")

    if filters_active:
        log(f"  [FILTER] {' + '.join(filters_active)}")
        log(f"  [FILTER] {original} -> {len(data_list)} data")

    return data_list


async def main():
    global AUTO_APPROVE, INCLUDE_CODE
    args = parse_args()

    # --auto mode
    if args.auto:
        AUTO_APPROVE = True
    if args.include_code:
        INCLUDE_CODE = True

    log("\n" + "="*60)
    log(f"  Bot Input Data KIA - SiGizi Kesga  v7.0")
    log(f"  Tahun: {TARGET_YEAR} | Auto: {'ON' if args.auto else 'OFF'}")
    active_modes = []
    if args.desa:         active_modes.append(f"desa={args.desa}")
    if args.posyandu:     active_modes.append(f"posyandu={args.posyandu}")
    if args.bulan:        active_modes.append(f"bulan={args.bulan}")
    if args.usia:         active_modes.append(f"usia={args.usia}")
    if args.nama:         active_modes.append(f"nama={args.nama}")
    if args.retry:        active_modes.append("retry")
    if args.limit:        active_modes.append(f"limit={args.limit}")
    if args.dry_run:      active_modes.append("dry-run")
    if args.include_code: active_modes.append("include-code")
    if active_modes:
        log(f"  Mode: {' | '.join(active_modes)}")
    log("="*60)
    if not args.auto:
        log("  y=Lanjut  n=Skip  a=Auto semua  q=Berhenti")
        log("="*60)

    # ── Excel ──
    excel_path = args.excel or EXCEL_FILE
    if not Path(excel_path).exists():
        candidates = list(Path(".").glob("*.xlsx"))
        if candidates:
            excel_path = str(candidates[0])
            log(f"File Excel: {excel_path}")
        else:
            log(f"FAIL File Excel tidak ditemukan!")
            sys.exit(1)

    data_list = baca_excel(excel_path)
    if not data_list:
        log("FAIL Tidak ada data di Excel!")
        sys.exit(1)

    # ── Apply filters ──
    data_list = apply_filters(data_list, args)

    if not data_list:
        log("Tidak ada data yang cocok dengan filter!")
        return

    # Preview
    print(f"\n{'_'*70}")
    print(f"  DATA YANG AKAN DIPROSES ({len(data_list)} baris):")
    print(f"{'_'*70}")
    for i, d in enumerate(data_list, 1):
        code_tag = f" [{d['code']}]" if d['code'] else ""
        print(f"  {i:3}. {d['nama']:<25} | {d['bulan']:<10} | {d['desa']} / {d['posyandu']}{code_tag}")
    print(f"{'_'*70}")

    # --dry-run: preview only
    if args.dry_run:
        log(f"\n  [DRY-RUN] Preview selesai. {len(data_list)} data ditemukan.")
        return

    jwb = tanya(f"Mulai proses {len(data_list)} data di atas?")
    if jwb in ("n", "q"):
        log("Program dibatalkan.")
        return

    async with async_playwright() as pw:
        has_session = Path(SESSION_FILE).exists()
        browser = await pw.chromium.launch(headless=False, args=["--start-maximized"])

        if has_session:
            print(f"\nSesi login ditemukan. Pakai sesi lama? (y/n): ", end="")
            if input().strip().lower() == "y":
                context = await browser.new_context(storage_state=SESSION_FILE, no_viewport=True)
                page = await context.new_page()
                await page.goto(DAFTAR_URL, wait_until="domcontentloaded", timeout=20000)
                await page.wait_for_timeout(2000)
                if "login" in page.url.lower():
                    log("   ! Sesi expired. Login ulang...")
                    await _do_login(page)
                else:
                    log("   OK Sesi masih valid")
            else:
                context = await browser.new_context(no_viewport=True)
                page = await context.new_page()
                await _do_login(page)
        else:
            context = await browser.new_context(no_viewport=True)
            page = await context.new_page()
            await _do_login(page)

        await page.context.storage_state(path=SESSION_FILE)

        # ── Loop proses data ─────────────────────────────────────────────
        sukses = 0
        skip   = 0
        code_skipped = 0
        gagal_list = []
        total  = len(data_list)

        for i, data in enumerate(data_list, 1):
            hasil = await proses_satu_balita(page, data, i, total)
            if hasil == "sukses":
                sukses += 1
            elif hasil == "code_skip":
                code_skipped += 1
            elif hasil == "skip":
                skip += 1
                gagal_list.append(f"{data['nama']} ({data['bulan']})")
            elif hasil == "quit":
                log(f"\n  STOP Dihentikan user pada data ke-{i}")
                break
            await page.wait_for_timeout(500 if hasil == "code_skip" else 1000)

        # ── Tulis report detail ───────────────────────────────────────────
        write_reports()

        # ── Ringkasan ────────────────────────────────────────────────────
        log(f"\n{'='*60}")
        log(f"  SELESAI!")
        log(f"  ✅ Sukses     : {sukses}")
        log(f"  ⏭️  Code-skip : {code_skipped}")
        log(f"  ❌ Skip/Gagal : {skip}")
        if gagal_list:
            log(f"  Data yang di-skip/gagal:")
            for g in gagal_list:
                log(f"    - {g}")
        if CODE_SKIP_LIST:
            log(f"  Data di-skip karena Code terisi:")
            for d in CODE_SKIP_LIST:
                log(f"    - {d['nama']} (Code: {d['code']})")
        log(f"  Log   : {LOG_FILE}")
        log(f"  Report: {REPORT_TXT} / {REPORT_MD}")
        log(f"{'='*60}")

        input("\n  Tekan ENTER untuk menutup browser...")
        await browser.close()


async def _do_login(page):
    log("\nSilakan LOGIN MANUAL di browser...")
    await page.goto(f"{BASE_URL}/login_sisfo/index.php/login2.html")
    input("   >> Setelah login & halaman utama terbuka, tekan ENTER: ")
    log("OK Login selesai")


if __name__ == "__main__":
    asyncio.run(main())
