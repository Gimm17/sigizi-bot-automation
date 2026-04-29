"""
=============================================================
  Bot Otomatisasi Input Data KIA - SiGizi Kesga Kemkes
  VERSION 2.0 - Bug Fixed
=============================================================
  FIX v2:
  - [FIX] Dropdown Desa/Posyandu: pakai jQuery Chosen via JS inject
  - [FIX] Select Usia: pakai select_option dengan value string biasa
  - [FIX] Cocokkan bulan: cari di cell tabel spesifik, bukan seluruh row
  - [FIX] Tambah delay & retry agar lebih stabil
=============================================================
"""

import asyncio
import sys
import time
from pathlib import Path

import openpyxl
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout


# ─── KONFIGURASI ────────────────────────────────────────────────────────────────
BASE_URL   = "https://sigizikesga.kemkes.go.id"
DAFTAR_URL = f"{BASE_URL}/ppgbm/index.php/Balita/daftar.html"
EXCEL_FILE = "data_balita.xlsx"
SESSION_FILE = "session.json"
LOG_FILE     = "log_hasil.txt"

# Mapping nama bulan Indonesia → value 2-digit (untuk select option)
BULAN_MAP = {
    "januari": "01",  "februari": "02", "maret": "03",    "april": "04",
    "mei": "05",      "juni": "06",     "juli": "07",      "agustus": "08",
    "september": "09","oktober": "10",  "november": "11",  "desember": "12"
}

# Mapping nama bulan → angka (untuk cocokkan di tabel)
BULAN_ANGKA = {
    "januari": 1,  "februari": 2,  "maret": 3,    "april": 4,
    "mei": 5,      "juni": 6,      "juli": 7,      "agustus": 8,
    "september": 9,"oktober": 10,  "november": 11, "desember": 12
}
# ────────────────────────────────────────────────────────────────────────────────


def log(msg: str):
    print(msg)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(msg + "\n")


def parse_bulan_angka(text: str) -> int:
    """Ambil angka bulan dari string seperti 'Maret 2026' atau 'maret'"""
    text = text.strip().lower()
    for nama, angka in BULAN_ANGKA.items():
        if nama in text:
            return angka
    return -1


def baca_excel(path: str) -> list[dict]:
    """
    Baca file Excel. Kolom yang diharapkan:
      A: Desa  |  B: Posyandu  |  C: Usia  |  D: Nama  |  E: Bulan
    Kolom C (Usia) boleh kosong - akan di-skip filternya.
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
        if nama and bulan:
            data.append({
                "desa": desa, "posyandu": posyandu,
                "usia": usia, "nama": nama, "bulan": bulan
            })
    log(f"📋 Total data di Excel: {len(data)} baris")
    return data


async def set_chosen_dropdown(page, select_name: str, pilihan_text: str):
    """
    Set nilai jQuery Chosen dropdown.
    Strategi:
      1. Set value pada <select> asli via JS
      2. Trigger event 'chosen:updated' agar Chosen refresh
      3. Kalau gagal, coba klik chosen-container lalu ketik
    """
    try:
        # Strategi 1: Set langsung via JavaScript (paling reliable)
        result = await page.evaluate(f"""
            () => {{
                // Cari select berdasarkan name
                let sel = document.querySelector('select[name="{select_name}"]');
                if (!sel) return 'select_not_found';
                
                // Cari option yang cocok (case-insensitive)
                let opts = sel.options;
                let target = '{pilihan_text}'.toLowerCase().trim();
                let found = false;
                for (let i = 0; i < opts.length; i++) {{
                    if (opts[i].text.toLowerCase().includes(target)) {{
                        sel.value = opts[i].value;
                        found = true;
                        break;
                    }}
                }}
                if (!found) return 'option_not_found:' + target;
                
                // Trigger events untuk update Chosen/Select2
                sel.dispatchEvent(new Event('change', {{bubbles: true}}));
                if (window.jQuery) {{
                    jQuery(sel).trigger('chosen:updated').trigger('change');
                }}
                return 'ok:' + sel.value;
            }}
        """)
        
        if result and result.startswith("ok:"):
            log(f"   ✓ Dropdown '{select_name}' = {pilihan_text} (via JS)")
            return True
        elif result == "select_not_found":
            log(f"   ⚠ Select '{select_name}' tidak ditemukan di halaman")
            return False
        else:
            log(f"   ⚠ Option tidak ditemukan: {result}")
            # Fallback: coba klik chosen UI
            await klik_chosen_ui(page, select_name, pilihan_text)
            return False
    except Exception as e:
        log(f"   ⚠ Error set dropdown '{select_name}': {e}")
        return False


async def klik_chosen_ui(page, select_name: str, pilihan_text: str):
    """Fallback: klik UI chosen dropdown lalu ketik untuk search"""
    try:
        # Klik chosen-container yang bersebelahan dengan select yg kita mau
        container = page.locator(f"select[name='{select_name}'] + .chosen-container, "
                                  f"select[name='{select_name}'] ~ .chosen-container").first
        await container.click(timeout=3000)
        await page.wait_for_timeout(400)
        
        # Ketik di search field
        search = page.locator(".chosen-search input, .chosen-drop input").first
        await search.type(pilihan_text[:5], delay=80)
        await page.wait_for_timeout(600)
        
        # Klik hasil pertama
        result = page.locator(".chosen-results li.active-result").first
        await result.click(timeout=3000)
        log(f"   ✓ Chosen UI: '{select_name}' = {pilihan_text}")
    except Exception as e:
        log(f"   ⚠ Chosen UI fallback juga gagal: {e}")


async def isi_form_filter(page, data: dict):
    """Isi form filter di halaman Daftar Balita"""
    
    # Tunggu form load dulu
    await page.wait_for_timeout(1500)
    
    # Cari semua select di halaman & cetak namanya (debug sekali)
    select_names = await page.evaluate("""
        () => Array.from(document.querySelectorAll('select')).map(s => s.name || s.id || '(no name)')
    """)
    log(f"   [debug] Select fields: {select_names}")
    
    # ── Desa / Kelurahan ────────────────────────────────────────────────
    # Coba berbagai kemungkinan name attribute
    for name_candidate in ["id_desa", "desa", "kelurahan", "id_kelurahan", "kode_desa"]:
        r = await set_chosen_dropdown(page, name_candidate, data["desa"])
        if r:
            await page.wait_for_timeout(800)
            break

    # ── Posyandu ────────────────────────────────────────────────────────
    await page.wait_for_timeout(500)
    for name_candidate in ["id_posyandu", "posyandu", "kode_posyandu"]:
        r = await set_chosen_dropdown(page, name_candidate, data["posyandu"])
        if r:
            await page.wait_for_timeout(800)
            break

    # ── Usia ────────────────────────────────────────────────────────────
    # FIX: select_option pakai string biasa, bukan re.compile
    if data["usia"]:
        try:
            usia_selects = await page.locator("select").all()
            for sel in usia_selects:
                options_text = await sel.evaluate(
                    "s => Array.from(s.options).map(o => o.text)"
                )
                # Cari option yang mengandung angka dari usia kita
                usia_num = str(data["usia"]).split()[0]  # ambil angka pertama
                matched = [o for o in options_text if usia_num in o and "Bulan" in o]
                if matched:
                    await sel.select_option(label=matched[0])
                    log(f"   ✓ Usia: {matched[0]}")
                    break
        except Exception as e:
            log(f"   ⚠ Usia: {e}")

    # ── Nama ────────────────────────────────────────────────────────────
    try:
        # Coba berbagai cara temukan input Nama
        nama_filled = False
        for selector in [
            "input[name='nama']", "input[name='nm_balita']",
            "input[placeholder*='Nama']", "input[placeholder*='nama']"
        ]:
            try:
                el = page.locator(selector).first
                if await el.is_visible(timeout=1000):
                    await el.clear()
                    await el.fill(data["nama"])
                    log(f"   ✓ Nama: {data['nama']} (via {selector})")
                    nama_filled = True
                    break
            except Exception:
                continue
        
        if not nama_filled:
            # Fallback: isi input text terakhir yang visible sebelum tombol Cari
            inputs = await page.locator("input[type='text']:visible").all()
            if inputs:
                await inputs[-1].fill(data["nama"])
                log(f"   ✓ Nama (fallback): {data['nama']}")
    except Exception as e:
        log(f"   ⚠ Nama: {e}")


async def cocokkan_bulan_dan_klik_pilih(page, bulan_text: str) -> bool:
    """
    Di halaman input_kia (tabel bulan), cari baris yang bulannya cocok
    dengan prioritas tahun 2026.
    Contoh: Excel "Maret" → cari "Maret 2026", bukan "Maret 2023"
    """
    target_angka = parse_bulan_angka(bulan_text)
    log(f"   [debug] Cari bulan: {bulan_text} (angka={target_angka}), prioritas tahun 2026")

    await page.wait_for_timeout(1500)

    try:
        rows = await page.locator("table tbody tr").all()
        log(f"   [debug] Total row tabel: {len(rows)}")

        kandidat_2026 = []   # baris yang bulan cocok DAN tahun 2026
        kandidat_lain = []   # baris yang bulan cocok tapi tahun lain (fallback)

        for i, row in enumerate(rows):
            cells = await row.locator("td").all()
            if len(cells) < 2:
                continue
            try:
                cell_text = (await cells[1].text_content() or "").strip()
                row_bulan_angka = parse_bulan_angka(cell_text)
                log(f"   [debug] Row {i+1}: '{cell_text}' → bulan={row_bulan_angka}")

                if row_bulan_angka == target_angka:
                    if "2026" in cell_text:
                        kandidat_2026.append((i+1, cell_text, row))
                    else:
                        kandidat_lain.append((i+1, cell_text, row))
            except Exception as e:
                log(f"   [debug] Error row {i+1}: {e}")
                continue

        # Pilih kandidat 2026 dulu, kalau tidak ada baru fallback
        pilihan = kandidat_2026 if kandidat_2026 else kandidat_lain

        if not pilihan:
            log(f"   ✗ Bulan '{bulan_text}' (2026) tidak ditemukan di tabel")
            log(f"   [debug] Kandidat 2026: {[(r,t) for r,t,_ in kandidat_2026]}")
            log(f"   [debug] Kandidat lain: {[(r,t) for r,t,_ in kandidat_lain]}")
            return False

        # Ambil baris pertama dari kandidat terpilih
        row_no, cell_text, row = pilihan[0]
        pilih_btn = row.locator("a.btn, button").last
        await pilih_btn.click(timeout=5000)
        await page.wait_for_timeout(2000)
        log(f"   ✓ Pilih: Row {row_no} '{cell_text}'")
        return True

    except Exception as e:
        log(f"   ✗ Error cocokkan bulan: {e}")
        return False


async def proses_satu_balita(page, data: dict) -> bool:
    """Proses lengkap untuk 1 baris data balita."""
    nama  = data["nama"]
    bulan = data["bulan"]

    log(f"\n{'='*60}")
    log(f"▶ Memproses: {nama} | Bulan: {bulan}")
    log(f"{'='*60}")

    # ── STEP 1: Buka halaman Daftar Balita ──────────────────────────
    try:
        await page.goto(DAFTAR_URL, wait_until="domcontentloaded", timeout=30000)
        await page.wait_for_timeout(2000)
        log(f"   ✓ Halaman Daftar Balita terbuka")
    except Exception as e:
        log(f"   ✗ Gagal buka halaman: {e}")
        return False

    # ── STEP 2: Isi form filter ──────────────────────────────────────
    await isi_form_filter(page, data)

    # ── STEP 3: Klik Cari Data ───────────────────────────────────────
    try:
        # Coba berbagai selector tombol Cari
        for selector in [
            "button:has-text('Cari Data')",
            "a:has-text('Cari Data')",
            "input[value*='Cari']",
            "button[type='submit']",
        ]:
            try:
                btn = page.locator(selector).first
                if await btn.is_visible(timeout=1500):
                    await btn.click()
                    await page.wait_for_timeout(2500)
                    log(f"   ✓ Klik Cari Data")
                    break
            except Exception:
                continue
    except Exception as e:
        log(f"   ✗ Gagal klik Cari Data: {e}")
        return False

    # ── STEP 4: Klik tombol Input KIA (biru) baris pertama ──────────
    try:
        # Tombol Input KIA di screenshot berwarna biru (btn-primary atau btn-info)
        # Link mengarah ke /input_kia/NIK
        input_kia_link = page.locator("a[href*='input_kia']").first
        await input_kia_link.wait_for(state="visible", timeout=8000)
        await input_kia_link.click()
        await page.wait_for_timeout(2500)
        log(f"   ✓ Klik tombol Input KIA → {page.url}")
    except Exception as e:
        # Coba screenshot untuk debug
        await page.screenshot(path=f"debug_{nama.replace(' ','_')}_step4.png")
        log(f"   ✗ Tombol Input KIA tidak ditemukan: {e}")
        log(f"   [debug] Screenshot disimpan: debug_{nama.replace(' ','_')}_step4.png")
        log(f"   [debug] URL saat ini: {page.url}")
        return False

    # ── STEP 5: Cocokkan bulan & klik Pilih ─────────────────────────
    found = await cocokkan_bulan_dan_klik_pilih(page, bulan)
    if not found:
        await page.screenshot(path=f"debug_{nama.replace(' ','_')}_step5.png")
        return False

    # ── STEP 6: Pilih YA pada semua pertanyaan ───────────────────────
    try:
        await page.wait_for_timeout(1000)
        # Radio value=1 = Ya
        ya_radios = page.locator("input[type='radio'][value='1']")
        count = await ya_radios.count()
        log(f"   [debug] Radio YA ditemukan: {count}")
        
        for i in range(count):
            try:
                await ya_radios.nth(i).click(force=True, timeout=2000)
            except Exception:
                pass
        
        if count > 0:
            log(f"   ✓ Pilih YA pada {count} pertanyaan")
        else:
            log(f"   ⚠ Tidak ada pertanyaan radio button ditemukan")
    except Exception as e:
        log(f"   ⚠ Error pilih YA: {e}")

    # ── STEP 7: Simpan ───────────────────────────────────────────────
    try:
        # Handle confirm dialog
        page.once("dialog", lambda d: asyncio.ensure_future(d.accept()))
        
        simpan_btn = page.locator(
            "button[type='submit']:has-text('Simpan'), "
            "input[type='submit'][value*='Simpan'], "
            "button:has-text('Simpan')"
        ).first
        await simpan_btn.click(timeout=5000)
        await page.wait_for_timeout(3000)
        
        log(f"   ✓ Klik Simpan")
        log(f"   🎉 SUKSES: {nama} - {bulan}")
        return True

    except Exception as e:
        await page.screenshot(path=f"debug_{nama.replace(' ','_')}_step7.png")
        log(f"   ✗ Gagal Simpan: {e}")
        return False


async def main():
    log("\n" + "="*60)
    log("  Bot Otomatisasi Input Data KIA - SiGizi Kesga v2.0")
    log("="*60)

    # Cek file Excel
    excel_path = EXCEL_FILE
    if not Path(excel_path).exists():
        candidates = list(Path(".").glob("*.xlsx"))
        if candidates:
            excel_path = str(candidates[0])
            log(f"📂 File Excel ditemukan: {excel_path}")
        else:
            log(f"❌ File Excel '{EXCEL_FILE}' tidak ditemukan!")
            sys.exit(1)

    data_list = baca_excel(excel_path)
    if not data_list:
        log("❌ Tidak ada data di Excel!")
        sys.exit(1)

    async with async_playwright() as pw:
        has_session = Path(SESSION_FILE).exists()

        browser = await pw.chromium.launch(
            headless=False,
            args=["--start-maximized"]
        )

        if has_session:
            print(f"\n📂 Sesi login ditemukan. Pakai sesi lama? (y/n): ", end="")
            jawab = input().strip().lower()
            if jawab == "y":
                context = await browser.new_context(
                    storage_state=SESSION_FILE,
                    no_viewport=True
                )
                page = await context.new_page()
                await page.goto(DAFTAR_URL, wait_until="domcontentloaded", timeout=20000)
                await page.wait_for_timeout(2000)
                if "login" in page.url.lower():
                    log("   ⚠ Sesi expired. Login ulang...")
                    await _do_login(page)
                else:
                    log("   ✅ Sesi masih valid")
            else:
                context = await browser.new_context(no_viewport=True)
                page = await context.new_page()
                await _do_login(page)
        else:
            context = await browser.new_context(no_viewport=True)
            page = await context.new_page()
            await _do_login(page)

        # Simpan sesi setelah login
        await page.context.storage_state(path=SESSION_FILE)

        # ── Proses semua data ────────────────────────────────────────────
        sukses = 0
        gagal  = 0

        for i, data in enumerate(data_list, 1):
            log(f"\n[{i}/{len(data_list)}]")
            hasil = await proses_satu_balita(page, data)
            if hasil:
                sukses += 1
            else:
                gagal += 1
            await page.wait_for_timeout(1500)

        # ── Ringkasan ────────────────────────────────────────────────────
        log(f"\n{'='*60}")
        log(f"  SELESAI!")
        log(f"  ✅ Sukses : {sukses}")
        log(f"  ❌ Gagal  : {gagal}")
        log(f"  📝 Log: {LOG_FILE}")
        log(f"{'='*60}")

        input("\n  Tekan ENTER untuk menutup browser...")
        await browser.close()


async def _do_login(page):
    log("\n🔐 Silakan LOGIN MANUAL di browser...")
    await page.goto(f"{BASE_URL}/login_sisfo/index.php/login2.html")
    input("   >> Setelah login & halaman utama terbuka, tekan ENTER: ")
    log("✅ Login selesai")


if __name__ == "__main__":
    asyncio.run(main())
