"""
=============================================================
  Bot Otomatisasi Input Data KIA - SiGizi Kesga Kemkes
  VERSION 4.0 - Mode Konfirmasi (Terkontrol)
=============================================================
  Setiap tindakan penting akan meminta persetujuan user
  sebelum dieksekusi. User bisa:
    y  = lanjut (yes)
    n  = skip data ini, lanjut ke berikutnya
    q  = berhenti total (quit)
    a  = setujui semua otomatis (auto-approve seterusnya)
=============================================================
"""

import asyncio
import sys
from pathlib import Path

import openpyxl
from playwright.async_api import async_playwright


# ─── KONFIGURASI ────────────────────────────────────────────────────────────────
BASE_URL     = "https://sigizikesga.kemkes.go.id"
DAFTAR_URL   = f"{BASE_URL}/ppgbm/index.php/Balita/daftar.html"
EXCEL_FILE   = "data_balita.xlsx"
SESSION_FILE = "session.json"
LOG_FILE     = "log_hasil.txt"

BULAN_ANGKA = {
    "januari": 1,  "februari": 2,  "maret": 3,    "april": 4,
    "mei": 5,      "juni": 6,      "juli": 7,      "agustus": 8,
    "september": 9,"oktober": 10,  "november": 11, "desember": 12
}
# ────────────────────────────────────────────────────────────────────────────────

# Flag global: True = skip semua konfirmasi (mode auto)
AUTO_APPROVE = False


def log(msg: str):
    print(msg)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(msg + "\n")


def tanya(pertanyaan: str) -> str:
    """
    Tampilkan pertanyaan konfirmasi ke user.
    Return: 'y' / 'n' / 'q' / 'a'
    Kalau AUTO_APPROVE aktif, langsung return 'y'.
    """
    global AUTO_APPROVE
    if AUTO_APPROVE:
        log(f"   [AUTO] {pertanyaan} → y")
        return "y"

    print(f"\n   ┌─ KONFIRMASI ──────────────────────────────")
    print(f"   │  {pertanyaan}")
    print(f"   │  y = Lanjut  │  n = Skip data ini")
    print(f"   │  a = Auto semua  │  q = Berhenti")
    print(f"   └──────────────────────────────────────────")
    while True:
        jawab = input("   >> Pilihan kamu [y/n/a/q]: ").strip().lower()
        if jawab in ("y", "n", "q", "a"):
            if jawab == "a":
                AUTO_APPROVE = True
                log(f"   [INFO] Mode AUTO aktif — semua langkah berikutnya disetujui otomatis")
                return "y"
            log(f"   [USER] {pertanyaan} → {jawab}")
            return jawab
        print("   Ketik y, n, a, atau q")


def parse_bulan_angka(text: str) -> int:
    text = text.strip().lower()
    for nama, angka in BULAN_ANGKA.items():
        if nama in text:
            return angka
    return -1


def baca_excel(path: str) -> list[dict]:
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


# ─── HELPERS ────────────────────────────────────────────────────────────────────

async def set_chosen_dropdown(page, select_name: str, pilihan_text: str):
    try:
        result = await page.evaluate(f"""
            () => {{
                let sel = document.querySelector('select[name="{select_name}"]');
                if (!sel) return 'select_not_found';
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
                sel.dispatchEvent(new Event('change', {{bubbles: true}}));
                if (window.jQuery) {{
                    jQuery(sel).trigger('chosen:updated').trigger('change');
                }}
                return 'ok:' + sel.value;
            }}
        """)
        if result and result.startswith("ok:"):
            log(f"   ✓ Dropdown '{select_name}' = {pilihan_text}")
            return True
        elif result == "select_not_found":
            log(f"   ⚠ Select '{select_name}' tidak ditemukan")
            return False
        else:
            log(f"   ⚠ Option tidak ditemukan: {result}")
            await klik_chosen_ui(page, select_name, pilihan_text)
            return False
    except Exception as e:
        log(f"   ⚠ Error dropdown '{select_name}': {e}")
        return False


async def klik_chosen_ui(page, select_name: str, pilihan_text: str):
    try:
        container = page.locator(
            f"select[name='{select_name}'] + .chosen-container, "
            f"select[name='{select_name}'] ~ .chosen-container"
        ).first
        await container.click(timeout=3000)
        await page.wait_for_timeout(400)
        search = page.locator(".chosen-search input, .chosen-drop input").first
        await search.type(pilihan_text[:5], delay=80)
        await page.wait_for_timeout(600)
        result = page.locator(".chosen-results li.active-result").first
        await result.click(timeout=3000)
        log(f"   ✓ Chosen UI: '{select_name}' = {pilihan_text}")
    except Exception as e:
        log(f"   ⚠ Chosen UI fallback gagal: {e}")


# ─── PROSES UTAMA ────────────────────────────────────────────────────────────────

async def proses_satu_balita(page, data: dict, nomor: int, total: int) -> str:
    """
    Proses satu baris data dengan konfirmasi di setiap langkah.
    Return: 'sukses' / 'skip' / 'quit'
    """
    nama  = data["nama"]
    bulan = data["bulan"]

    print(f"\n{'━'*60}")
    print(f"  DATA [{nomor}/{total}]")
    print(f"  Nama     : {nama}")
    print(f"  Desa     : {data['desa']}")
    print(f"  Posyandu : {data['posyandu']}")
    print(f"  Usia     : {data['usia'] or '-'}")
    print(f"  Bulan    : {bulan} (akan cari yang 2026)")
    print(f"{'━'*60}")
    log(f"\n[{nomor}/{total}] Nama: {nama} | Bulan: {bulan}")

    # ── KONFIRMASI 1: Mulai proses data ini ─────────────────────────
    jwb = tanya(f"Proses data '{nama}' - {bulan} 2026?")
    if jwb == "q":
        return "quit"
    if jwb == "n":
        log(f"   ⏭ Skip: {nama}")
        return "skip"

    # ── STEP 1: Buka halaman Daftar Balita ──────────────────────────
    log(f"\n   STEP 1: Buka halaman Daftar Balita")
    try:
        await page.goto(DAFTAR_URL, wait_until="domcontentloaded", timeout=30000)
        await page.wait_for_timeout(2000)
        log(f"   ✓ Halaman terbuka")
    except Exception as e:
        log(f"   ✗ Gagal buka halaman: {e}")
        return "skip"

    # ── STEP 2: Isi form filter ──────────────────────────────────────
    log(f"\n   STEP 2: Isi form filter")

    # Debug: lihat select fields
    select_names = await page.evaluate(
        "() => Array.from(document.querySelectorAll('select')).map(s => s.name || s.id || '(no name)')"
    )
    log(f"   [debug] Select fields di halaman: {select_names}")

    # ── KONFIRMASI 2: Isi filter ─────────────────────────────────────
    jwb = tanya(
        f"Isi filter: Desa='{data['desa']}', Posyandu='{data['posyandu']}', Nama='{nama}'?"
    )
    if jwb == "q": return "quit"
    if jwb == "n":
        log(f"   ⏭ Skip step filter")
        return "skip"

    # Desa
    for name_c in ["id_desa", "desa", "kelurahan", "id_kelurahan", "kode_desa"]:
        r = await set_chosen_dropdown(page, name_c, data["desa"])
        if r:
            await page.wait_for_timeout(800)
            break

    # Posyandu
    await page.wait_for_timeout(500)
    for name_c in ["id_posyandu", "posyandu", "kode_posyandu"]:
        r = await set_chosen_dropdown(page, name_c, data["posyandu"])
        if r:
            await page.wait_for_timeout(800)
            break

    # Usia
    if data["usia"]:
        try:
            usia_selects = await page.locator("select").all()
            for sel in usia_selects:
                opts = await sel.evaluate("s => Array.from(s.options).map(o => o.text)")
                usia_num = str(data["usia"]).split()[0]
                matched = [o for o in opts if usia_num in o and "Bulan" in o]
                if matched:
                    await sel.select_option(label=matched[0])
                    log(f"   ✓ Usia: {matched[0]}")
                    break
        except Exception as e:
            log(f"   ⚠ Usia: {e}")

    # Nama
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
                log(f"   ✓ Nama: {nama}")
                nama_filled = True
                break
        except Exception:
            continue
    if not nama_filled:
        try:
            inputs = await page.locator("input[type='text']:visible").all()
            if inputs:
                await inputs[-1].fill(nama)
                log(f"   ✓ Nama (fallback): {nama}")
        except Exception as e:
            log(f"   ⚠ Nama: {e}")

    # ── KONFIRMASI 3: Klik Cari Data ─────────────────────────────────
    jwb = tanya("Klik tombol 'Cari Data'?")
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
                    log(f"   ✓ Klik Cari Data")
                    break
            except Exception:
                continue
    except Exception as e:
        log(f"   ✗ Gagal Cari Data: {e}")
        return "skip"

    # ── KONFIRMASI 4: Klik Input KIA ─────────────────────────────────
    # Tampilkan hasil pencarian dulu biar user bisa lihat
    try:
        hasil_text = await page.locator("table tbody tr:first-child").text_content()
        hasil_text = (hasil_text or "").strip().replace("\n", " ")[:80]
        log(f"   [hasil pencarian] {hasil_text}")
    except Exception:
        hasil_text = "(tidak bisa baca hasil)"

    jwb = tanya(f"Klik tombol 'Input KIA' pada hasil: ...{hasil_text[-50:]}?")
    if jwb == "q": return "quit"
    if jwb == "n": return "skip"

    try:
        input_kia_link = page.locator("a[href*='input_kia']").first
        await input_kia_link.wait_for(state="visible", timeout=8000)
        await input_kia_link.click()
        await page.wait_for_timeout(2500)
        log(f"   ✓ Masuk halaman Input KIA")
    except Exception as e:
        await page.screenshot(path=f"debug_{nama.replace(' ','_')}_kia.png")
        log(f"   ✗ Tombol Input KIA tidak ditemukan: {e}")
        return "skip"

    # ── STEP 5: Tampilkan tabel bulan, minta konfirmasi ──────────────
    log(f"\n   STEP 5: Cari bulan {bulan} 2026 di tabel")

    target_angka = parse_bulan_angka(bulan)
    await page.wait_for_timeout(1500)

    try:
        rows = await page.locator("table tbody tr").all()
        log(f"   [debug] Total baris tabel: {len(rows)}")

        kandidat_2026 = []
        kandidat_lain = []

        for i, row in enumerate(rows):
            cells = await row.locator("td").all()
            if len(cells) < 2:
                continue
            try:
                cell_text = (await cells[1].text_content() or "").strip()
                row_angka = parse_bulan_angka(cell_text)
                if row_angka == target_angka:
                    if "2026" in cell_text:
                        kandidat_2026.append((i + 1, cell_text, row))
                    else:
                        kandidat_lain.append((i + 1, cell_text, row))
            except Exception:
                continue

        pilihan = kandidat_2026 if kandidat_2026 else kandidat_lain

        if not pilihan:
            log(f"   ✗ Bulan '{bulan} 2026' tidak ditemukan")
            return "skip"

        row_no, cell_text, target_row = pilihan[0]

        # ── KONFIRMASI 5: Klik Pilih bulan ───────────────────────────
        jwb = tanya(f"Klik 'Pilih' pada baris {row_no}: '{cell_text}'?")
        if jwb == "q": return "quit"
        if jwb == "n": return "skip"

        pilih_btn = target_row.locator("a.btn, button").last
        await pilih_btn.click(timeout=5000)
        await page.wait_for_timeout(2000)
        log(f"   ✓ Pilih baris '{cell_text}'")

    except Exception as e:
        log(f"   ✗ Error cari bulan: {e}")
        return "skip"

    # ── STEP 6: Pilih YA semua pertanyaan ────────────────────────────
    log(f"\n   STEP 6: Pilih YA pada semua pertanyaan")
    await page.wait_for_timeout(1000)

    try:
        ya_radios = page.locator("input[type='radio'][value='1']")
        count = await ya_radios.count()

        # Tampilkan preview pertanyaan
        pertanyaan_list = await page.locator("table tbody tr td:first-child").all_text_contents()
        if pertanyaan_list:
            log(f"   Pertanyaan yang akan dijawab YA:")
            for p in pertanyaan_list[:5]:
                log(f"     • {p.strip()}")
            if len(pertanyaan_list) > 5:
                log(f"     ... dan {len(pertanyaan_list)-5} lainnya")

        # ── KONFIRMASI 6: Pilih YA semua ─────────────────────────────
        jwb = tanya(f"Pilih YA pada semua {count} pertanyaan?")
        if jwb == "q": return "quit"
        if jwb == "n":
            log(f"   ⏭ Skip pilih YA - tidak jadi simpan")
            return "skip"

        for i in range(count):
            try:
                await ya_radios.nth(i).click(force=True, timeout=2000)
            except Exception:
                pass
        log(f"   ✓ Pilih YA pada {count} pertanyaan")

    except Exception as e:
        log(f"   ⚠ Error pilih YA: {e}")

    # ── KONFIRMASI 7: SIMPAN (paling penting!) ────────────────────────
    print(f"\n   {'!'*50}")
    print(f"   !! KONFIRMASI TERAKHIR - DATA AKAN DISIMPAN !!")
    print(f"   !! Nama   : {nama}")
    print(f"   !! Bulan  : {bulan} 2026")
    print(f"   {'!'*50}")

    jwb = tanya(f"SIMPAN data '{nama}' - {bulan} 2026 ke website?")
    if jwb == "q": return "quit"
    if jwb == "n":
        log(f"   ⏭ Dibatalkan sebelum simpan")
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
        log(f"   ✓ Simpan berhasil")
        log(f"   🎉 SUKSES: {nama} - {bulan} 2026")
        return "sukses"

    except Exception as e:
        await page.screenshot(path=f"debug_{nama.replace(' ','_')}_simpan.png")
        log(f"   ✗ Gagal Simpan: {e}")
        return "skip"


# ─── MAIN ────────────────────────────────────────────────────────────────────────

async def main():
    log("\n" + "="*60)
    log("  Bot Input Data KIA - SiGizi Kesga  [MODE KONFIRMASI]")
    log("="*60)
    log("  Kontrol:")
    log("    y = Lanjut/Setuju")
    log("    n = Skip data ini")
    log("    a = Auto-setujui semua (tanpa tanya lagi)")
    log("    q = Berhenti sekarang")
    log("="*60)

    # Cek file Excel
    excel_path = EXCEL_FILE
    if not Path(excel_path).exists():
        candidates = list(Path(".").glob("*.xlsx"))
        if candidates:
            excel_path = str(candidates[0])
            log(f"📂 File Excel: {excel_path}")
        else:
            log(f"❌ File Excel '{EXCEL_FILE}' tidak ditemukan!")
            sys.exit(1)

    data_list = baca_excel(excel_path)
    if not data_list:
        log("❌ Tidak ada data di Excel!")
        sys.exit(1)

    # Preview semua data sebelum mulai
    print(f"\n{'─'*60}")
    print(f"  DATA YANG AKAN DIPROSES ({len(data_list)} baris):")
    print(f"{'─'*60}")
    for i, d in enumerate(data_list, 1):
        print(f"  {i}. {d['nama']:<25} │ {d['bulan']} 2026 │ {d['desa']}")
    print(f"{'─'*60}")

    jwb = tanya(f"Mulai proses {len(data_list)} data di atas?")
    if jwb in ("n", "q"):
        log("Program dibatalkan.")
        return

    async with async_playwright() as pw:
        has_session = Path(SESSION_FILE).exists()
        browser = await pw.chromium.launch(headless=False, args=["--start-maximized"])

        if has_session:
            print(f"\n📂 Sesi login ditemukan. Pakai sesi lama? (y/n): ", end="")
            pakai_lama = input().strip().lower() == "y"
            if pakai_lama:
                context = await browser.new_context(storage_state=SESSION_FILE, no_viewport=True)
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

        await page.context.storage_state(path=SESSION_FILE)

        # ── Loop proses data ─────────────────────────────────────────────
        sukses = 0
        skip   = 0
        total  = len(data_list)

        for i, data in enumerate(data_list, 1):
            hasil = await proses_satu_balita(page, data, i, total)

            if hasil == "sukses":
                sukses += 1
            elif hasil == "skip":
                skip += 1
            elif hasil == "quit":
                log(f"\n  🛑 Dihentikan oleh user pada data ke-{i}")
                break

            await page.wait_for_timeout(1000)

        # ── Ringkasan ────────────────────────────────────────────────────
        log(f"\n{'='*60}")
        log(f"  SELESAI!")
        log(f"  ✅ Sukses : {sukses}")
        log(f"  ⏭ Skip   : {skip}")
        log(f"  📝 Log   : {LOG_FILE}")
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
