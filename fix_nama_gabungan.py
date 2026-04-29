"""
Fix report_gabungan_final.xlsx menggunakan Log Perubahan Nama RESMI dari Excel.
- Baca sheet 'Log Perubahan Nama' dari data_balita_v5.xlsx
- Di report: nama LAMA (salah) yang gagal → hapus jika nama BARU (benar) sudah BERHASIL
- Tambah sheet 'Perubahan Nama' yang mendokumentasikan semua koreksi
"""
import openpyxl, shutil
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime

INPUT  = "report_gabungan_final.xlsx"
LOG_SOURCE = "data_balita_v5.xlsx"  # File dengan sheet Log Perubahan Nama

# ─── Styles ──────────────────────────────────────────────────────────────────
HDR_FILL  = PatternFill("solid", fgColor="2E75B6")
HDR_FONT  = Font(name="Segoe UI", bold=True, color="FFFFFF", size=11)
GRN_FILL  = PatternFill("solid", fgColor="C6EFCE")
RED_FILL  = PatternFill("solid", fgColor="FFC7CE")
YLW_FILL  = PatternFill("solid", fgColor="FFEB9C")
ORG_FILL  = PatternFill("solid", fgColor="FCE4D6")
BLU_FILL  = PatternFill("solid", fgColor="DDEEFF")
GRY_FILL  = PatternFill("solid", fgColor="F2F2F2")
NRM  = Font(name="Segoe UI", size=10)
BLD  = Font(name="Segoe UI", bold=True, size=10)
BDR  = Border(*(Side(style="thin", color="D0D0D0") for _ in range(4)))
CTR  = Alignment(horizontal="center", vertical="center")
LFT  = Alignment(horizontal="left", vertical="center", wrap_text=True)
TITLE_FONT = Font(name="Segoe UI", bold=True, size=14, color="1F4E79")
SUB_FONT   = Font(name="Segoe UI", size=10, italic=True, color="666666")


def load_name_log():
    """Baca sheet 'Log Perubahan Nama' dari Excel."""
    wb = openpyxl.load_workbook(LOG_SOURCE)
    ws = wb["Log Perubahan Nama"]
    entries = []
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row[0] or not isinstance(row[0], int):
            continue
        no, desa, posy, nama_lama, nama_baru, status = row[0], row[1], row[2], row[3], row[4], row[5]
        if nama_lama and nama_baru:
            entries.append({
                "no": no,
                "desa": str(desa or "").strip(),
                "posy": str(posy or "").strip(),
                "nama_lama": str(nama_lama).strip(),
                "nama_baru": str(nama_baru).strip(),
                "status": str(status or "").strip(),
            })
    return entries


def read_report_rows(ws):
    """Baca semua row data dari sheet (mulai row 5, skip header)."""
    rows = []
    for row in ws.iter_rows(min_row=5, values_only=True):
        if not any(row): continue
        rows.append(list(row))
    return rows


def main():
    now = datetime.now().strftime("%d %B %Y %H:%M")

    # ── 1. Baca Log Perubahan Nama ────────────────────────────────────────
    print("=== Baca Log Perubahan Nama (resmi) ===")
    log_entries = load_name_log()
    print(f"  {len(log_entries)} entri ditemukan")
    diperbarui  = [e for e in log_entries if e["status"] == "Diperbarui"]
    tidak_berubah = [e for e in log_entries if e["status"] in ("Tidak Ada Perubahan", "Tidak Ada Koreksi")]
    print(f"  Diperbarui: {len(diperbarui)}, Tidak berubah: {len(tidak_berubah)}")

    # Build lookup: NAMA_LAMA|DESA|POSY -> nama_baru  (hanya yang Diperbarui)
    old_to_new = {}
    for e in diperbarui:
        key = f"{e['nama_lama']}|{e['desa']}|{e['posy']}".upper()
        old_to_new[key] = e["nama_baru"]

    # ── 2. Buka report_gabungan_final.xlsx ───────────────────────────────
    wb = openpyxl.load_workbook(INPUT)
    ws_main = wb["Hasil Gabungan"]
    data_rows = read_report_rows(ws_main)

    # Kumpulkan nama BARU yang sudah BERHASIL di report
    # Key: NAMA_BARU|DESA|POSY
    sukses_baru = set()
    for r in data_rows:
        nama  = str(r[1] or "").strip()
        desa  = str(r[2] or "").strip()
        posy  = str(r[3] or "").strip()
        status = str(r[8] or "").upper()
        if "BERHASIL" in status:
            sukses_baru.add(f"{nama}|{desa}|{posy}".upper())

    # ── 3. Filter: hapus nama LAMA jika nama BARU sudah berhasil ─────────
    removed = []
    kept    = []

    for r in data_rows:
        nama = str(r[1] or "").strip()
        desa = str(r[2] or "").strip()
        posy = str(r[3] or "").strip()

        lama_key = f"{nama}|{desa}|{posy}".upper()
        if lama_key in old_to_new:
            nama_baru = old_to_new[lama_key]
            baru_key  = f"{nama_baru}|{desa}|{posy}".upper()
            if baru_key in sukses_baru:
                bulan_raw = str(r[5] or "").strip()
                removed.append({
                    "nama_lama": nama, "nama_baru": nama_baru,
                    "desa": desa, "posy": posy,
                    "bulan": bulan_raw, "usia": str(r[4] or ""),
                    "status_lama": str(r[8] or ""), "run": str(r[9] or ""),
                    "timestamp": str(r[11] or ""),
                })
                print(f"  HAPUS: '{nama}' -> '{nama_baru}' sudah BERHASIL ({desa}/{posy})")
                continue
        kept.append(r)

    print(f"\n  Total dihapus : {len(removed)}")
    print(f"  Total tersisa : {len(kept)}")

    # ── 4. Sort kept rows ─────────────────────────────────────────────────
    bulan_order = {"januari":1,"februari":2,"maret":3,"april":4,"mei":5,
                   "juni":6,"juli":7,"agustus":8,"september":9,
                   "oktober":10,"november":11,"desember":12}
    sorted_kept = sorted(kept, key=lambda r: (
        str(r[2]).upper(), str(r[3]).upper(),
        bulan_order.get(str(r[5]).lower().split()[0], 0),
        str(r[1]).upper()
    ))

    berhasil = sum(1 for r in sorted_kept if "BERHASIL" in str(r[8]).upper())
    gagal    = len(sorted_kept) - berhasil

    # ── 5. Rebuild sheet "Hasil Gabungan" ─────────────────────────────────
    for row in ws_main.iter_rows(min_row=5):
        for cell in row:
            cell.value = None
            cell.fill  = PatternFill("none")

    ws_main["A2"] = f"Gabungan 6 Run + Fix Koreksi Nama | Generated: {now}"
    ws_main["A2"].font = SUB_FONT
    ws_main["A2"].alignment = Alignment(horizontal="center")

    for ri, r in enumerate(sorted_kept, 1):
        row_n = 4 + ri
        vals  = [ri, r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11]]
        for ci, v in enumerate(vals, 1):
            c = ws_main.cell(row=row_n, column=ci, value=v)
            c.font   = NRM
            c.border = BDR
            c.alignment = CTR if ci in (1, 5, 9, 10) else LFT
            if ci == 9:
                if "BERHASIL" in str(v).upper():
                    c.fill = GRN_FILL
                    c.font = Font(name="Segoe UI", size=10, bold=True, color="006100")
                else:
                    c.fill = RED_FILL
                    c.font = Font(name="Segoe UI", size=10, color="9C0006")
            elif ci == 7 and v and str(v) not in ("-", ""):
                c.font = Font(name="Consolas", size=10)

    ws_main.freeze_panes = "A5"

    # ── 6. Rebuild sheet Berhasil & Tidak Ditemukan ───────────────────────
    for sname in ["Berhasil", "Tidak Ditemukan"]:
        if sname in wb.sheetnames:
            del wb[sname]

    # Berhasil
    ws_ok = wb.create_sheet("Berhasil", 1)
    ws_ok.sheet_properties.tabColor = "70AD47"
    ws_ok.merge_cells("A1:I1")
    ws_ok["A1"] = f"ANAK BERHASIL DIINPUT — {berhasil} anak"
    ws_ok["A1"].font = TITLE_FONT
    ws_ok["A1"].alignment = Alignment(horizontal="center")
    ok_h = ["No","Nama Anak","Desa","Posyandu","Usia","Bulan","NIK","Bulan Dipilih","Timestamp"]
    ok_w = [5,24,16,28,8,12,20,18,20]
    for ci, h in enumerate(ok_h, 1):
        c = ws_ok.cell(row=3, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = HDR_FONT, PatternFill("solid",fgColor="70AD47"), CTR, BDR
        ws_ok.column_dimensions[get_column_letter(ci)].width = ok_w[ci-1]
    for ri, r in enumerate([x for x in sorted_kept if "BERHASIL" in str(x[8]).upper()], 1):
        vals = [ri, r[1],r[2],r[3],r[4],r[5],r[6],r[7],r[11]]
        for ci, v in enumerate(vals, 1):
            c = ws_ok.cell(row=3+ri, column=ci, value=v)
            c.font, c.border, c.fill = NRM, BDR, GRN_FILL
            c.alignment = CTR if ci in (1,5) else LFT
            if ci == 7 and v and str(v) not in ("-",""):
                c.font = Font(name="Consolas", size=10)
    ws_ok.freeze_panes = "A4"

    # Tidak Ditemukan
    ws_fail = wb.create_sheet("Tidak Ditemukan", 2)
    ws_fail.sheet_properties.tabColor = "FF0000"
    ws_fail.merge_cells("A1:G1")
    ws_fail["A1"] = f"ANAK TIDAK DITEMUKAN — {gagal} anak"
    ws_fail["A1"].font = TITLE_FONT
    ws_fail["A1"].alignment = Alignment(horizontal="center")
    f_h = ["No","Nama Anak","Desa","Posyandu","Usia","Bulan","Keterangan"]
    f_w = [5,24,16,28,8,12,40]
    for ci, h in enumerate(f_h, 1):
        c = ws_fail.cell(row=3, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = HDR_FONT, PatternFill("solid",fgColor="C00000"), CTR, BDR
        ws_fail.column_dimensions[get_column_letter(ci)].width = f_w[ci-1]
    for ri, r in enumerate([x for x in sorted_kept if "BERHASIL" not in str(x[8]).upper()], 1):
        st = str(r[8] or "")
        ket = ("Bulan tidak tersedia di tabel SiGizi" if "BULAN TIDAK ADA" in st.upper()
               else "Nama tidak cocok di database SiGizi (perlu cek manual)")
        vals = [ri, r[1],r[2],r[3],r[4],r[5], ket]
        for ci, v in enumerate(vals, 1):
            c = ws_fail.cell(row=3+ri, column=ci, value=v)
            c.font, c.border, c.fill = NRM, BDR, RED_FILL
            c.alignment = CTR if ci in (1,5) else LFT
    ws_fail.freeze_panes = "A4"

    # ── 7. Sheet "Perubahan Nama" ─────────────────────────────────────────
    if "Perubahan Nama" in wb.sheetnames:
        del wb["Perubahan Nama"]

    ws_pn = wb.create_sheet("Perubahan Nama")
    ws_pn.sheet_properties.tabColor = "FF6B35"

    ws_pn.merge_cells("A1:H1")
    ws_pn["A1"] = "RIWAYAT KOREKSI NAMA ANAK (dari Log Resmi)"
    ws_pn["A1"].font = TITLE_FONT
    ws_pn["A1"].alignment = Alignment(horizontal="center")

    ws_pn.merge_cells("A2:H2")
    ws_pn["A2"] = f"Source: {LOG_SOURCE} > Sheet 'Log Perubahan Nama' | Generated: {now}"
    ws_pn["A2"].font = SUB_FONT
    ws_pn["A2"].alignment = Alignment(horizontal="center")

    # Sub-section 1: Nama yang dihapus dari report
    ws_pn.merge_cells("A4:H4")
    ws_pn["A4"] = f"NAMA LAMA DIHAPUS DARI REPORT (nama baru sudah BERHASIL) — {len(removed)} entri"
    ws_pn["A4"].font = Font(name="Segoe UI", bold=True, size=12, color="C00000")
    ws_pn["A4"].fill = PatternFill("solid", fgColor="FCE4D6")

    h1 = ["No","Nama Lama (dihapus)","Nama Baru (aktif)","Desa","Posyandu","Bulan","Status Lama","Run"]
    w1 = [5, 26, 26, 16, 28, 14, 28, 14]
    for ci, h in enumerate(h1, 1):
        c = ws_pn.cell(row=5, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = HDR_FONT, PatternFill("solid",fgColor="FF6B35"), CTR, BDR
        ws_pn.column_dimensions[get_column_letter(ci)].width = w1[ci-1]

    for ri, r in enumerate(removed, 1):
        vals = [ri, r["nama_lama"], r["nama_baru"], r["desa"], r["posy"],
                r["bulan"], r["status_lama"], r["run"]]
        for ci, v in enumerate(vals, 1):
            c = ws_pn.cell(row=5+ri, column=ci, value=v)
            c.font, c.border = NRM, BDR
            c.alignment = CTR if ci == 1 else LFT
            if ci == 2:
                c.fill = RED_FILL
                c.font = Font(name="Segoe UI", size=10, color="9C0006", strikethrough=True)
            elif ci == 3:
                c.fill = GRN_FILL
                c.font = Font(name="Segoe UI", size=10, bold=True, color="006100")
            else:
                c.fill = ORG_FILL

    # Sub-section 2: Semua log resmi
    row_start2 = 5 + len(removed) + 3
    ws_pn.merge_cells(f"A{row_start2}:H{row_start2}")
    ws_pn[f"A{row_start2}"] = f"LOG LENGKAP KOREKSI NAMA (dari {LOG_SOURCE}) — {len(log_entries)} entri"
    ws_pn[f"A{row_start2}"].font = Font(name="Segoe UI", bold=True, size=12, color="2E75B6")
    ws_pn[f"A{row_start2}"].fill = BLU_FILL

    h2 = ["No","Desa","Posyandu","Nama Awal (Salah)","Nama Setelah Perubahan (Benar)","Status","Ada di Report?","Status di Report"]
    w2 = [5, 16, 28, 26, 26, 20, 14, 28]
    row_hdr2 = row_start2 + 1
    for ci, h in enumerate(h2, 1):
        c = ws_pn.cell(row=row_hdr2, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = HDR_FONT, HDR_FILL, CTR, BDR
        ws_pn.column_dimensions[get_column_letter(ci)].width = w2[ci-1]

    # Build report lookup: NAMA|DESA|POSY -> status
    report_lookup = {}
    for r in data_rows:
        key = f"{str(r[1] or '').strip()}|{str(r[2] or '').strip()}|{str(r[3] or '').strip()}".upper()
        report_lookup[key] = str(r[8] or "").strip()

    for ri, e in enumerate(log_entries, 1):
        # Cek di report dengan nama BARU
        baru_key = f"{e['nama_baru']}|{e['desa']}|{e['posy']}".upper()
        lama_key = f"{e['nama_lama']}|{e['desa']}|{e['posy']}".upper()
        rep_status = report_lookup.get(baru_key) or report_lookup.get(lama_key) or "-"
        ada_di_rep = "Ya" if rep_status != "-" else "Tidak"

        vals = [e["no"], e["desa"], e["posy"], e["nama_lama"], e["nama_baru"],
                e["status"], ada_di_rep, rep_status]

        row_n = row_hdr2 + ri
        for ci, v in enumerate(vals, 1):
            c = ws_pn.cell(row=row_n, column=ci, value=v)
            c.font, c.border = NRM, BDR
            c.alignment = CTR if ci in (1, 7) else LFT

            if e["status"] == "Diperbarui":
                if ci == 4:  # nama lama
                    c.fill = RED_FILL
                    c.font = Font(name="Segoe UI", size=10, color="9C0006", strikethrough=True)
                elif ci == 5:  # nama baru
                    c.fill = GRN_FILL
                    c.font = Font(name="Segoe UI", size=10, bold=True, color="006100")
                elif ci == 6:
                    c.fill = GRN_FILL
                else:
                    c.fill = PatternFill("solid", fgColor="EBF5EC")
            elif e["status"] == "Tidak Ada Koreksi":
                c.fill = YLW_FILL
            else:
                c.fill = GRY_FILL

            if ci == 8 and "BERHASIL" in str(v).upper():
                c.font = Font(name="Segoe UI", size=10, bold=True, color="006100")
                c.fill = GRN_FILL
            elif ci == 8 and "TIDAK" in str(v).upper():
                c.font = Font(name="Segoe UI", size=10, color="9C0006")
                c.fill = RED_FILL

    ws_pn.freeze_panes = "A4"  # Freeze judul saja (baris 1-3)

    # ── 8. Update Ringkasan ───────────────────────────────────────────────
    ws_sum = wb["Ringkasan"]
    total_code_skip = 7
    total_all = len(sorted_kept) + total_code_skip

    sum_data = [
        ("Total Anak Diproses (unik)", len(sorted_kept), None),
        ("Berhasil Disimpan", berhasil, GRN_FILL),
        ("Tidak Ditemukan / Gagal", gagal, RED_FILL),
        ("Di-skip (Code Terisi)", total_code_skip, YLW_FILL),
        ("Nama Lama Dihapus (koreksi)", len(removed), ORG_FILL),
    ]
    for ri, (label, cnt, fill) in enumerate(sum_data, 1):
        pct = f"{cnt/total_all*100:.1f}%" if total_all > 0 else "0%"
        for ci, v in enumerate([label, cnt, pct], 1):
            c = ws_sum.cell(row=3+ri, column=ci, value=v)
            c.font, c.border = BLD, BDR
            c.alignment = CTR if ci >= 2 else LFT
            if fill: c.fill = fill

    # ── 9. Simpan ─────────────────────────────────────────────────────────
    TEMP = "report_gabungan_final_temp.xlsx"
    wb.save(TEMP)
    saved_as = INPUT
    try:
        shutil.move(TEMP, INPUT)
    except Exception:
        saved_as = TEMP
        print(f"  [INFO] Tutup Excel dulu! Disimpan sementara sebagai: {TEMP}")

    print(f"\n[OK] Tersimpan: {saved_as}")
    print(f"  Hasil Gabungan : {len(sorted_kept)} anak ({berhasil} berhasil, {gagal} gagal)")
    print(f"  Berhasil       : {berhasil}")
    print(f"  Tidak Ditemukan: {gagal}")
    print(f"  Nama dihapus   : {len(removed)} (nama lama koreksi ejaan)")
    print(f"  Sheet baru     : 'Perubahan Nama' ({len(log_entries)} entri log resmi)")


if __name__ == "__main__":
    main()
