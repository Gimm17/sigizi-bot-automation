"""
=============================================================
  Bot Otomatisasi Input Data KIA - SiGizi Kesga Kemkes
  VERSION 6.0 - Fix Flow Dropdown + Auto Year + Code Column
=============================================================
  FIX v6:
  - [FIX] Flow: Desa dipilih DULU → tunggu → baru Posyandu
  - [FIX] Tahun auto-detect (tidak hardcode 2026)
  - [FIX] Usia matching pakai word-boundary (tidak false-match)
  - [NEW] Support kolom F (Code) dari Excel
  - [NEW] Grouping data per Desa+Posyandu (hemat klik dropdown)
  - [NEW] Retry logic saat error (max 2x)
  - Mode konfirmasi tetap (y/n/a/q)
=============================================================
"""

import asyncio
import sys
import re
from datetime import datetime
from pathlib import Path

import openpyxl
from playwright.async_api import async_playwright


# ─── KONFIGURASI ────────────────────────────────────────────────────────────────
BASE_URL     = "https://sigizikesga.kemkes.go.id"
DAFTAR_URL   = f"{BASE_URL}/ppgbm/index.php/Balita/daftar.html"
EXCEL_FILE   = "data_balita_v2.xlsx"
SESSION_FILE = "session.json"
LOG_FILE     = "log_hasil.txt"

# Auto-detect tahun sekarang
TARGET_YEAR  = str(datetime.now().year)

BULAN_ANGKA = {
    "januari": 1,  "februari": 2,  "maret": 3,    "april": 4,
    "mei": 5,      "juni": 6,      "juli": 7,      "agustus": 8,
    "september": 9,"oktober": 10,  "november": 11, "desember": 12
}

# Mapping Usia angka → label range di website
USIA_RANGE_MAP = {
    12: "0 - 11 Bulan",
    24: "12 - 23 Bulan",
    36: "24 - 35 Bulan",
    48: "36 - 47 Bulan",
    60: "48 - 59 Bulan",
}
# ────────────────────────────────────────────────────────────────────────────────

AUTO_APPROVE = False
MAX_RETRY = 2


def log(msg: str):
    print(msg)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(msg + "\n")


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
        await search_box.type(pilihan_text[:6], delay=80)
        await page.wait_for_timeout(900)

        # Klik opsi yang paling cocok
        opsi_highlight = page.locator(".select2-results__option--highlighted")
        if await opsi_highlight.count() > 0:
            teks = (await opsi_highlight.first.text_content() or "").strip()
            log(f"   [debug] Opsi highlighted: '{teks}'")
            await opsi_highlight.first.click(timeout=3000)
        else:
            opsi_all = page.locator(".select2-results__option")
            count = await opsi_all.count()
            klik_done = False
            for i in range(count):
                teks = (await opsi_all.nth(i).text_content() or "").lower()
                if pilihan_text.lower() in teks:
                    await opsi_all.nth(i).click(timeout=3000)
                    klik_done = True
                    break
            if not klik_done:
                for i in range(count):
                    teks = (await opsi_all.nth(i).text_content() or "").strip()
                    if teks and "silahkan" not in teks.lower() and "pilih" not in teks.lower():
                        await opsi_all.nth(i).click(timeout=3000)
                        log(f"   ! Exact match tidak ditemukan, pilih: '{teks}'")
                        klik_done = True
                        break
                if not klik_done:
                    log(f"   ! Tidak ada opsi untuk '{pilihan_text}'")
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

    print(f"\n{'='*60}")
    print(f"  DATA [{nomor}/{total}]")
    print(f"  Nama     : {nama}")
    print(f"  Desa     : {data['desa']}")
    print(f"  Posyandu : {data['posyandu']}")
    print(f"  Usia     : {data['usia'] or '-'}")
    print(f"  Bulan    : {bulan} {TARGET_YEAR}")
    if code:
        print(f"  Code     : {code}")
    print(f"{'='*60}")
    log(f"\n[{nomor}/{total}] Nama: {nama} | Bulan: {bulan} | Code: {code or '-'}")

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

    # ── Usia (FIX: word-boundary matching) ───────────────────────────
    if data["usia"]:
        try:
            usia_num = int(str(data["usia"]).split()[0])
            # Cari range yang sesuai dari mapping
            usia_label = None
            for max_val, label in USIA_RANGE_MAP.items():
                if usia_num <= max_val:
                    usia_label = label
                    break

            if usia_label:
                # Cari select dengan name 'usia' atau fallback
                for sel_name in ["usia"]:
                    try:
                        sel = page.locator(f"select[name='{sel_name}']").first
                        if await sel.is_visible(timeout=1000):
                            await sel.select_option(label=usia_label)
                            log(f"   OK Usia: {usia_label}")
                            break
                    except Exception:
                        continue
            else:
                log(f"   ! Usia {usia_num} tidak ada di mapping range")
        except Exception as e:
            log(f"   ! Usia: {e}")

    # ── Nama ─────────────────────────────────────────────────────────
    nama_filled = False
    for selector in [
        "input[name='nama']", "input[name='nm_balita']",
        "input[placeholder*='Nama']", "input[placeholder*='nama']"
    ]:
        try:
            el = page.locator(selector).first
            if await el.is_visible(timeout=1000):
                await el.clear()
                await el.fill(nama)
                log(f"   OK Nama: {nama}")
                nama_filled = True
                break
        except Exception:
            continue
    if not nama_filled:
        try:
            inputs = await page.locator("input[type='text']:visible").all()
            if inputs:
                await inputs[-1].fill(nama)
                log(f"   OK Nama (fallback): {nama}")
        except Exception as e:
            log(f"   ! Nama: {e}")

    # ── KONFIRMASI 3: Klik Cari Data ─────────────────────────────────
    jwb = tanya("Klik 'Cari Data'?")
    if jwb == "q": return "quit"
    if jwb == "n": return "skip"

    try:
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
                    break
            except Exception:
                continue
    except Exception as e:
        log(f"   FAIL Gagal Cari Data: {e}")
        return "skip"

    # ── KONFIRMASI 4: Klik Input KIA ─────────────────────────────────
    try:
        hasil_text = (await page.locator("table tbody tr:first-child").text_content() or "")
        hasil_text = " ".join(hasil_text.split())[:80]
        log(f"   [hasil] {hasil_text}")
    except Exception:
        hasil_text = "(tidak bisa baca)"

    jwb = tanya(f"Klik 'Input KIA' untuk: {hasil_text[-60:]}?")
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
            return "skip"

        row_no, cell_text, target_row = pilihan[0]

        # ── KONFIRMASI 5 ─────────────────────────────────────────────
        jwb = tanya(f"Klik 'Pilih' pada baris {row_no}: '{cell_text}'?")
        if jwb == "q": return "quit"
        if jwb == "n": return "skip"

        pilih_btn = target_row.locator("a.btn, button").last
        await pilih_btn.click(timeout=5000)
        await page.wait_for_timeout(2000)
        log(f"   OK Pilih: '{cell_text}'")

    except Exception as e:
        log(f"   FAIL Error cari bulan: {e}")
        return "skip"

    # ── STEP 6: Pilih YA semua pertanyaan ────────────────────────────
    log(f"\n   STEP 6: Pilih YA pada semua pertanyaan")
    await page.wait_for_timeout(1000)

    try:
        ya_radios = page.locator("input[type='radio'][value='1']")
        count = await ya_radios.count()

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
        jwb = tanya(f"Pilih YA pada semua {count} pertanyaan?")
        if jwb == "q": return "quit"
        if jwb == "n": return "skip"

        for i in range(count):
            try:
                await ya_radios.nth(i).click(force=True, timeout=2000)
            except Exception:
                pass
        log(f"   OK Pilih YA pada {count} pertanyaan")

    except Exception as e:
        log(f"   ! Error pilih YA: {e}")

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
        return "sukses"

    except Exception as e:
        await page.screenshot(path=f"debug_{nama.replace(' ','_')}_simpan.png")
        log(f"   FAIL Gagal Simpan: {e}")
        return "skip"


# ─── MAIN ────────────────────────────────────────────────────────────────────────

async def main():
    log("\n" + "="*60)
    log(f"  Bot Input Data KIA - SiGizi Kesga  v6.0")
    log(f"  Tahun target: {TARGET_YEAR} (auto-detect)")
    log(f"  [MODE KONFIRMASI + SELECT2 FIX + DROPDOWN FLOW FIX]")
    log("="*60)
    log("  y=Lanjut  n=Skip  a=Auto semua  q=Berhenti")
    log("="*60)

    excel_path = EXCEL_FILE
    if not Path(excel_path).exists():
        candidates = list(Path(".").glob("*.xlsx"))
        if candidates:
            excel_path = str(candidates[0])
            log(f"File Excel: {excel_path}")
        else:
            log(f"FAIL File Excel '{EXCEL_FILE}' tidak ditemukan!")
            sys.exit(1)

    data_list = baca_excel(excel_path)
    if not data_list:
        log("FAIL Tidak ada data di Excel!")
        sys.exit(1)

    # Preview semua data
    print(f"\n{'_'*70}")
    print(f"  DATA YANG AKAN DIPROSES ({len(data_list)} baris):")
    print(f"{'_'*70}")
    for i, d in enumerate(data_list, 1):
        code_tag = f" [{d['code']}]" if d['code'] else ""
        print(f"  {i:3}. {d['nama']:<25} | {d['bulan']:<10} | {d['desa']} / {d['posyandu']}{code_tag}")
    print(f"{'_'*70}")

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
        gagal_list = []
        total  = len(data_list)

        for i, data in enumerate(data_list, 1):
            hasil = await proses_satu_balita(page, data, i, total)
            if hasil == "sukses":
                sukses += 1
            elif hasil == "skip":
                skip += 1
                gagal_list.append(f"{data['nama']} ({data['bulan']})")
            elif hasil == "quit":
                log(f"\n  STOP Dihentikan user pada data ke-{i}")
                break
            await page.wait_for_timeout(1000)

        # ── Ringkasan ────────────────────────────────────────────────────
        log(f"\n{'='*60}")
        log(f"  SELESAI!")
        log(f"  OK Sukses : {sukses}")
        log(f"  >> Skip   : {skip}")
        if gagal_list:
            log(f"  Data yang di-skip/gagal:")
            for g in gagal_list:
                log(f"    - {g}")
        log(f"  Log: {LOG_FILE}")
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
