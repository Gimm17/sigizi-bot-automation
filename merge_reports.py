"""
Gabungkan SEMUA report MD menjadi 1 Excel final.
Auto-discover semua report_*.md → ambil status terbaik per anak.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
from pathlib import Path

OUTPUT = "report_gabungan_final.xlsx"


def parse_md(filepath):
    """Parse MD report → (code_skip_rows, hasil_rows)."""
    with open(filepath, "r", encoding="utf-8") as f:
        lines = f.readlines()

    code_skip, hasil = [], []
    section = None

    for i, line in enumerate(lines):
        if "Anak Di-skip" in line:
            section = "skip"
            continue
        elif "Hasil Proses" in line:
            section = "hasil"
            continue
        elif "Ringkasan" in line:
            section = None
            continue

        if not line.strip().startswith("|") or set(line.strip().strip("|")) <= {"-", " ", "|"}:
            continue

        cells = [c.strip() for c in line.split("|")[1:-1]]

        # Skip header rows
        if cells and cells[0] == "No":
            continue

        if section == "skip" and len(cells) >= 5:
            code_skip.append({
                "nama": cells[1], "code": cells[2],
                "desa": cells[3], "posyandu": cells[4]
            })
        elif section == "hasil" and len(cells) >= 11:
            hasil.append({
                "timestamp": cells[1], "nama": cells[2], "desa": cells[3],
                "posyandu": cells[4], "usia": cells[5], "bulan": cells[6],
                "code": cells[7], "nik": cells[8], "bulan_dipilih": cells[9],
                "status": cells[10].replace("✅ ", "").replace("❌ ", "").strip()
            })

    return code_skip, hasil


def main():
    # Auto-discover all report files
    report_files = sorted(Path(".").glob("report_*.md"))
    if not report_files:
        print("Tidak ada file report_*.md ditemukan!")
        return

    print(f"Ditemukan {len(report_files)} report file:")

    # Parse all reports
    all_skip = []
    merged = {}
    bulan_order = {"januari": 1, "februari": 2, "maret": 3, "april": 4, "mei": 5,
                   "juni": 6, "juli": 7, "agustus": 8, "september": 9,
                   "oktober": 10, "november": 11, "desember": 12}

    for run_idx, rfile in enumerate(report_files, 1):
        skip, hasil = parse_md(str(rfile))
        run_label = f"Run {run_idx}"
        print(f"  {run_label}: {rfile.name} -> {len(hasil)} hasil, {len(skip)} code-skip")
        all_skip.extend(skip)

        for r in hasil:
            key = f"{r['nama']}|{r['desa']}|{r['posyandu']}|{r['bulan']}".upper()
            if key in merged:
                # Update jika run ini berhasil (status terbaik menang)
                if "BERHASIL" in r["status"].upper():
                    merged[key] = r.copy()
                    merged[key]["run"] = f"{run_label} (sukses)"
                elif "BERHASIL" not in merged[key]["status"].upper():
                    merged[key] = r.copy()
                    merged[key]["run"] = run_label
            else:
                merged[key] = r.copy()
                merged[key]["run"] = run_label

    # Sort by desa, posyandu, bulan
    all_rows = sorted(merged.values(), key=lambda r: (
        r["desa"].upper(), r["posyandu"].upper(),
        bulan_order.get(r["bulan"].lower().split()[0], 0), r["nama"].upper()
    ))

    # Code-skip: deduplicate
    skip_keys = set()
    code_skip_merged = []
    for s in all_skip:
        key = f"{s['nama']}|{s['desa']}".upper()
        if key not in skip_keys:
            skip_keys.add(key)
            code_skip_merged.append(s)

    berhasil = sum(1 for r in all_rows if "BERHASIL" in r["status"].upper())
    gagal = len(all_rows) - berhasil

    print(f"\nMerged: {len(all_rows)} anak (Berhasil={berhasil}, Gagal={gagal})")
    print(f"Code-skip: {len(code_skip_merged)}")

    # ═══════════════════════════════════════════════════════════
    # BUILD EXCEL
    # ═══════════════════════════════════════════════════════════
    wb = openpyxl.Workbook()

    # Styles
    HDR_FILL = PatternFill("solid", fgColor="2E75B6")
    HDR_FONT = Font(name="Segoe UI", bold=True, color="FFFFFF", size=11)
    GRN_FILL = PatternFill("solid", fgColor="C6EFCE")
    RED_FILL = PatternFill("solid", fgColor="FFC7CE")
    YLW_FILL = PatternFill("solid", fgColor="FFEB9C")
    TITLE_FONT = Font(name="Segoe UI", bold=True, size=14, color="1F4E79")
    SUB_FONT = Font(name="Segoe UI", size=10, italic=True, color="666666")
    NRM = Font(name="Segoe UI", size=10)
    BLD = Font(name="Segoe UI", bold=True, size=10)
    BDR = Border(*(Side(style="thin", color="D0D0D0") for _ in range(4)))
    CTR = Alignment(horizontal="center", vertical="center")
    LFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

    now = datetime.now().strftime("%d %B %Y %H:%M")

    # ── SHEET 1: Semua Hasil ──────────────────────────────────
    ws = wb.active
    ws.title = "Hasil Gabungan"
    ws.sheet_properties.tabColor = "2E75B6"

    ws.merge_cells("A1:L1")
    ws["A1"] = "LAPORAN GABUNGAN INPUT DATA KIA - SiGizi Kesga"
    ws["A1"].font = TITLE_FONT
    ws["A1"].alignment = Alignment(horizontal="center")

    ws.merge_cells("A2:L2")
    ws["A2"] = f"Gabungan {len(report_files)} Run | Generated: {now}"
    ws["A2"].font = SUB_FONT
    ws["A2"].alignment = Alignment(horizontal="center")

    headers = ["No", "Nama Anak", "Desa", "Posyandu", "Usia (Bln)", "Bulan",
               "NIK", "Bulan Dipilih", "Status", "Run", "Code", "Timestamp"]
    widths = [5, 22, 16, 28, 10, 12, 20, 18, 22, 10, 8, 20]

    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=4, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = HDR_FONT, HDR_FILL, CTR, BDR
        ws.column_dimensions[get_column_letter(ci)].width = widths[ci - 1]

    for ri, r in enumerate(all_rows, 1):
        row_n = 4 + ri
        vals = [ri, r["nama"], r["desa"], r["posyandu"], r["usia"], r["bulan"],
                r["nik"], r["bulan_dipilih"], r["status"], r.get("run", ""),
                r["code"], r["timestamp"]]
        for ci, v in enumerate(vals, 1):
            c = ws.cell(row=row_n, column=ci, value=v)
            c.font, c.border = NRM, BDR
            c.alignment = CTR if ci in (1, 5, 9, 10) else LFT
            if ci == 9:  # Status
                if "BERHASIL" in str(v).upper():
                    c.fill = GRN_FILL
                    c.font = Font(name="Segoe UI", size=10, bold=True, color="006100")
                else:
                    c.fill = RED_FILL
                    c.font = Font(name="Segoe UI", size=10, color="9C0006")
            elif ci == 7 and v and v != "-":  # NIK
                c.font = Font(name="Consolas", size=10)

    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:L{4 + len(all_rows)}"

    # ── SHEET 2: Hanya Berhasil ───────────────────────────────
    ws_ok = wb.create_sheet("Berhasil")
    ws_ok.sheet_properties.tabColor = "70AD47"

    ws_ok.merge_cells("A1:I1")
    ws_ok["A1"] = f"ANAK BERHASIL DIINPUT — {berhasil} anak"
    ws_ok["A1"].font = TITLE_FONT
    ws_ok["A1"].alignment = Alignment(horizontal="center")

    ok_headers = ["No", "Nama Anak", "Desa", "Posyandu", "Usia", "Bulan", "NIK", "Bulan Dipilih", "Timestamp"]
    ok_widths = [5, 22, 16, 28, 8, 12, 20, 18, 20]
    for ci, h in enumerate(ok_headers, 1):
        c = ws_ok.cell(row=3, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = HDR_FONT, PatternFill("solid", fgColor="70AD47"), CTR, BDR
        ws_ok.column_dimensions[get_column_letter(ci)].width = ok_widths[ci - 1]

    ok_rows = [r for r in all_rows if "BERHASIL" in r["status"].upper()]
    for ri, r in enumerate(ok_rows, 1):
        vals = [ri, r["nama"], r["desa"], r["posyandu"], r["usia"], r["bulan"],
                r["nik"], r["bulan_dipilih"], r["timestamp"]]
        for ci, v in enumerate(vals, 1):
            c = ws_ok.cell(row=3 + ri, column=ci, value=v)
            c.font, c.border = NRM, BDR
            c.fill = GRN_FILL
            c.alignment = CTR if ci in (1, 5) else LFT
            if ci == 7 and v and v != "-":
                c.font = Font(name="Consolas", size=10)
    ws_ok.freeze_panes = "A4"

    # ── SHEET 3: Hanya Gagal ──────────────────────────────────
    ws_fail = wb.create_sheet("Tidak Ditemukan")
    ws_fail.sheet_properties.tabColor = "FF0000"

    ws_fail.merge_cells("A1:G1")
    ws_fail["A1"] = f"ANAK TIDAK DITEMUKAN — {gagal} anak"
    ws_fail["A1"].font = TITLE_FONT
    ws_fail["A1"].alignment = Alignment(horizontal="center")

    fail_headers = ["No", "Nama Anak", "Desa", "Posyandu", "Usia", "Bulan", "Keterangan"]
    fail_widths = [5, 22, 16, 28, 8, 12, 30]
    for ci, h in enumerate(fail_headers, 1):
        c = ws_fail.cell(row=3, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = HDR_FONT, PatternFill("solid", fgColor="C00000"), CTR, BDR
        ws_fail.column_dimensions[get_column_letter(ci)].width = fail_widths[ci - 1]

    fail_rows = [r for r in all_rows if "BERHASIL" not in r["status"].upper()]
    for ri, r in enumerate(fail_rows, 1):
        vals = [ri, r["nama"], r["desa"], r["posyandu"], r["usia"], r["bulan"],
                "Tidak ditemukan di SiGizi (2x percobaan)"]
        for ci, v in enumerate(vals, 1):
            c = ws_fail.cell(row=3 + ri, column=ci, value=v)
            c.font, c.border = NRM, BDR
            c.fill = RED_FILL
            c.alignment = CTR if ci in (1, 5) else LFT
    ws_fail.freeze_panes = "A4"

    # ── SHEET 4: Code-skip ────────────────────────────────────
    ws_skip = wb.create_sheet("Code-skip")
    ws_skip.sheet_properties.tabColor = "FFC000"

    ws_skip.merge_cells("A1:E1")
    ws_skip["A1"] = f"ANAK DI-SKIP (CODE TERISI) — {len(code_skip_merged)} anak"
    ws_skip["A1"].font = TITLE_FONT
    ws_skip["A1"].alignment = Alignment(horizontal="center")

    skip_h = ["No", "Nama Anak", "Code", "Desa", "Posyandu"]
    skip_w = [5, 22, 22, 16, 28]
    for ci, h in enumerate(skip_h, 1):
        c = ws_skip.cell(row=3, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = HDR_FONT, PatternFill("solid", fgColor="FFC000"), CTR, BDR
        ws_skip.column_dimensions[get_column_letter(ci)].width = skip_w[ci - 1]
    for ri, d in enumerate(code_skip_merged, 1):
        vals = [ri, d["nama"], d["code"], d["desa"], d["posyandu"]]
        for ci, v in enumerate(vals, 1):
            c = ws_skip.cell(row=3 + ri, column=ci, value=v)
            c.font, c.fill, c.border = NRM, YLW_FILL, BDR
            c.alignment = CTR if ci in (1, 3) else LFT
    ws_skip.freeze_panes = "A4"

    # ── SHEET 5: Ringkasan ────────────────────────────────────
    ws_sum = wb.create_sheet("Ringkasan")
    ws_sum.sheet_properties.tabColor = "4472C4"

    ws_sum.merge_cells("A1:C1")
    ws_sum["A1"] = "RINGKASAN FINAL"
    ws_sum["A1"].font = TITLE_FONT
    ws_sum["A1"].alignment = Alignment(horizontal="center")

    for ci, h in enumerate(["Keterangan", "Jumlah", "Persentase"], 1):
        c = ws_sum.cell(row=3, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = HDR_FONT, HDR_FILL, CTR, BDR
    ws_sum.column_dimensions["A"].width = 30
    ws_sum.column_dimensions["B"].width = 12
    ws_sum.column_dimensions["C"].width = 15

    total_all = len(all_rows) + len(code_skip_merged)
    summary = [
        ("Total Anak di Excel", total_all, None),
        ("Total Diproses (2 Run)", len(all_rows), None),
        ("✅ Berhasil Disimpan", berhasil, GRN_FILL),
        ("❌ Tidak Ditemukan", gagal, RED_FILL),
        ("⏭️ Di-skip (Code Terisi)", len(code_skip_merged), YLW_FILL),
    ]
    for ri, (label, cnt, fill) in enumerate(summary, 1):
        pct = f"{cnt / total_all * 100:.1f}%" if total_all > 0 else "0%"
        for ci, v in enumerate([label, cnt, pct], 1):
            c = ws_sum.cell(row=3 + ri, column=ci, value=v)
            c.font, c.border = BLD, BDR
            c.alignment = CTR if ci >= 2 else LFT
            if fill:
                c.fill = fill

    # Per Desa breakdown
    ws_sum.merge_cells("A10:D10")
    ws_sum["A10"] = "BREAKDOWN PER DESA"
    ws_sum["A10"].font = Font(name="Segoe UI", bold=True, size=11, color="2E75B6")

    desa_stats = {}
    for r in all_rows:
        d = r["desa"]
        if d not in desa_stats:
            desa_stats[d] = {"ok": 0, "fail": 0}
        if "BERHASIL" in r["status"].upper():
            desa_stats[d]["ok"] += 1
        else:
            desa_stats[d]["fail"] += 1

    for ci, h in enumerate(["Desa", "Berhasil", "Gagal", "Total"], 1):
        c = ws_sum.cell(row=11, column=ci, value=h)
        c.font, c.fill, c.alignment, c.border = HDR_FONT, HDR_FILL, CTR, BDR
    ws_sum.column_dimensions["D"].width = 10

    for ri, (desa, s) in enumerate(sorted(desa_stats.items()), 1):
        row_n = 11 + ri
        ws_sum.cell(row=row_n, column=1, value=desa).font = NRM
        ws_sum.cell(row=row_n, column=1).border = BDR

        c_ok = ws_sum.cell(row=row_n, column=2, value=s["ok"])
        c_ok.font, c_ok.alignment, c_ok.fill, c_ok.border = NRM, CTR, GRN_FILL, BDR

        c_f = ws_sum.cell(row=row_n, column=3, value=s["fail"])
        c_f.font, c_f.alignment, c_f.border = NRM, CTR, BDR
        if s["fail"] > 0:
            c_f.fill = RED_FILL

        c_t = ws_sum.cell(row=row_n, column=4, value=s["ok"] + s["fail"])
        c_t.font, c_t.alignment, c_t.border = BLD, CTR, BDR

    wb.save(OUTPUT)
    print(f"\n[OK] Excel gabungan tersimpan: {OUTPUT}")
    print(f"   Sheet 1: Hasil Gabungan ({len(all_rows)} anak)")
    print(f"   Sheet 2: Berhasil ({berhasil} anak)")
    print(f"   Sheet 3: Tidak Ditemukan ({gagal} anak)")
    print(f"   Sheet 4: Code-skip ({len(code_skip_merged)} anak)")
    print(f"   Sheet 5: Ringkasan + Breakdown per Desa")


if __name__ == "__main__":
    main()
