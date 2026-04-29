"""
Generate Excel report from report MD file.
"""
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import re

INPUT_MD = "report_20260428_015002.md"
OUTPUT_XLSX = "report_20260428_015002.xlsx"


def parse_md_table(lines, start_idx):
    """Parse markdown table rows starting from start_idx (skip header + separator)."""
    rows = []
    for line in lines[start_idx:]:
        line = line.strip()
        if not line.startswith("|"):
            break
        cells = [c.strip() for c in line.split("|")[1:-1]]
        # Skip separator rows
        if all(set(c) <= {"-", " "} for c in cells):
            continue
        rows.append(cells)
    return rows


def main():
    with open(INPUT_MD, "r", encoding="utf-8") as f:
        lines = f.readlines()

    # Find code-skip table and hasil table
    code_skip_data = []
    hasil_data = []

    for i, line in enumerate(lines):
        if "Anak Di-skip" in line:
            # Find table header
            for j in range(i + 1, min(i + 10, len(lines))):
                if lines[j].strip().startswith("| No"):
                    # j = header, j+1 = separator, j+2 = data start
                    code_skip_data = parse_md_table(lines, j + 2)
                    break
        elif "Hasil Proses" in line:
            for j in range(i + 1, min(i + 10, len(lines))):
                if lines[j].strip().startswith("| No"):
                    hasil_data = parse_md_table(lines, j + 2)
                    break

    # Parse ringkasan
    berhasil = gagal = code_skip = 0
    for line in lines:
        if "**Berhasil:**" in line:
            berhasil = int(re.search(r"\d+", line.split("**Berhasil:**")[1]).group())
        elif "**Gagal/Skip:**" in line:
            gagal = int(re.search(r"\d+", line.split("**Gagal/Skip:**")[1]).group())
        elif "**Code-skip:**" in line:
            code_skip = int(re.search(r"\d+", line.split("**Code-skip:**")[1]).group())

    wb = openpyxl.Workbook()

    # ── COLORS ──
    GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
    RED_FILL = PatternFill("solid", fgColor="FFC7CE")
    YELLOW_FILL = PatternFill("solid", fgColor="FFEB9C")
    HEADER_FILL = PatternFill("solid", fgColor="4472C4")
    HEADER_FONT = Font(name="Segoe UI", bold=True, color="FFFFFF", size=11)
    TITLE_FONT = Font(name="Segoe UI", bold=True, size=14, color="1F4E79")
    SUBTITLE_FONT = Font(name="Segoe UI", bold=True, size=11, color="2E75B6")
    NORMAL_FONT = Font(name="Segoe UI", size=10)
    BOLD_FONT = Font(name="Segoe UI", bold=True, size=10)
    THIN_BORDER = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    CENTER = Alignment(horizontal="center", vertical="center")
    LEFT = Alignment(horizontal="left", vertical="center")

    # ═══════════════════════════════════════════════════════════
    # SHEET 1: Hasil Proses
    # ═══════════════════════════════════════════════════════════
    ws1 = wb.active
    ws1.title = "Hasil Proses"
    ws1.sheet_properties.tabColor = "4472C4"

    # Title
    ws1.merge_cells("A1:K1")
    ws1["A1"] = "LAPORAN HASIL INPUT DATA KIA - SiGizi Kesga"
    ws1["A1"].font = TITLE_FONT
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws1.merge_cells("A2:K2")
    ws1["A2"] = "Tanggal: 28 April 2026 | Jam: 01:50 - 02:39 WITA"
    ws1["A2"].font = Font(name="Segoe UI", size=10, italic=True, color="666666")
    ws1["A2"].alignment = Alignment(horizontal="center")

    # Headers
    headers = ["No", "Timestamp", "Nama Anak", "Desa", "Posyandu", "Usia (Bln)", "Bulan", "Code", "NIK", "Bulan Dipilih", "Status"]
    col_widths = [5, 20, 22, 16, 28, 10, 12, 8, 20, 18, 22]

    row = 4
    for col_idx, h in enumerate(headers, 1):
        cell = ws1.cell(row=row, column=col_idx, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = THIN_BORDER
        ws1.column_dimensions[get_column_letter(col_idx)].width = col_widths[col_idx - 1]

    # Data rows
    for r_idx, data_row in enumerate(hasil_data, 1):
        row = 4 + r_idx
        # data_row: [No, Timestamp, Nama, Desa, Posyandu, Usia, Bulan, Code, NIK, Bulan Dipilih, Status]
        for col_idx, val in enumerate(data_row, 1):
            # Clean emoji from status
            clean_val = val.replace("✅ ", "").replace("❌ ", "").strip()
            cell = ws1.cell(row=row, column=col_idx, value=clean_val)
            cell.font = NORMAL_FONT
            cell.border = THIN_BORDER
            if col_idx in (1, 6):  # No, Usia
                cell.alignment = CENTER
            elif col_idx == 11:  # Status
                cell.alignment = CENTER
                if "BERHASIL" in clean_val.upper():
                    cell.fill = GREEN_FILL
                    cell.font = Font(name="Segoe UI", size=10, color="006100")
                else:
                    cell.fill = RED_FILL
                    cell.font = Font(name="Segoe UI", size=10, color="9C0006")
            elif col_idx == 9:  # NIK
                cell.alignment = LEFT
                if clean_val and clean_val != "-":
                    cell.font = Font(name="Consolas", size=10)
            else:
                cell.alignment = LEFT

    # Freeze panes
    ws1.freeze_panes = "A5"

    # Auto-filter
    ws1.auto_filter.ref = f"A4:K{4 + len(hasil_data)}"

    # ═══════════════════════════════════════════════════════════
    # SHEET 2: Code-skip
    # ═══════════════════════════════════════════════════════════
    ws2 = wb.create_sheet("Code-skip")
    ws2.sheet_properties.tabColor = "FFC000"

    ws2.merge_cells("A1:E1")
    ws2["A1"] = "ANAK DI-SKIP (KOLOM CODE TERISI)"
    ws2["A1"].font = TITLE_FONT
    ws2["A1"].alignment = Alignment(horizontal="center")

    ws2.merge_cells("A2:E2")
    ws2["A2"] = f"Total: {len(code_skip_data)} anak di-skip karena sudah memiliki Code"
    ws2["A2"].font = Font(name="Segoe UI", size=10, italic=True, color="666666")
    ws2["A2"].alignment = Alignment(horizontal="center")

    skip_headers = ["No", "Nama Anak", "Code", "Desa", "Posyandu"]
    skip_widths = [5, 22, 22, 16, 28]

    for col_idx, h in enumerate(skip_headers, 1):
        cell = ws2.cell(row=4, column=col_idx, value=h)
        cell.font = HEADER_FONT
        cell.fill = PatternFill("solid", fgColor="FFC000")
        cell.alignment = CENTER
        cell.border = THIN_BORDER
        ws2.column_dimensions[get_column_letter(col_idx)].width = skip_widths[col_idx - 1]

    for r_idx, data_row in enumerate(code_skip_data, 1):
        for col_idx, val in enumerate(data_row, 1):
            cell = ws2.cell(row=4 + r_idx, column=col_idx, value=val.strip())
            cell.font = NORMAL_FONT
            cell.fill = YELLOW_FILL
            cell.border = THIN_BORDER
            cell.alignment = CENTER if col_idx in (1, 3) else LEFT

    ws2.freeze_panes = "A5"

    # ═══════════════════════════════════════════════════════════
    # SHEET 3: Ringkasan
    # ═══════════════════════════════════════════════════════════
    ws3 = wb.create_sheet("Ringkasan")
    ws3.sheet_properties.tabColor = "70AD47"

    ws3.merge_cells("A1:C1")
    ws3["A1"] = "RINGKASAN LAPORAN"
    ws3["A1"].font = TITLE_FONT
    ws3["A1"].alignment = Alignment(horizontal="center")

    summary = [
        ("Total Data di Excel", berhasil + gagal + code_skip, None),
        ("Total Diproses", berhasil + gagal, None),
        ("Berhasil Disimpan", berhasil, GREEN_FILL),
        ("Gagal / Tidak Ditemukan", gagal, RED_FILL),
        ("Di-skip (Code Terisi)", code_skip, YELLOW_FILL),
    ]

    ws3.column_dimensions["A"].width = 28
    ws3.column_dimensions["B"].width = 12
    ws3.column_dimensions["C"].width = 15

    # Header
    for col_idx, h in enumerate(["Keterangan", "Jumlah", "Persentase"], 1):
        cell = ws3.cell(row=3, column=col_idx, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    total_all = berhasil + gagal + code_skip
    for r_idx, (label, count, fill) in enumerate(summary, 1):
        row_n = 3 + r_idx
        cell_a = ws3.cell(row=row_n, column=1, value=label)
        cell_a.font = BOLD_FONT
        cell_a.border = THIN_BORDER

        cell_b = ws3.cell(row=row_n, column=2, value=count)
        cell_b.font = BOLD_FONT
        cell_b.alignment = CENTER
        cell_b.border = THIN_BORDER

        pct = f"{count/total_all*100:.1f}%" if total_all > 0 else "0%"
        cell_c = ws3.cell(row=row_n, column=3, value=pct)
        cell_c.font = NORMAL_FONT
        cell_c.alignment = CENTER
        cell_c.border = THIN_BORDER

        if fill:
            for c in (cell_a, cell_b, cell_c):
                c.fill = fill

    # ── Per Desa breakdown ──
    ws3.merge_cells("A10:D10")
    ws3["A10"] = "BREAKDOWN PER DESA"
    ws3["A10"].font = SUBTITLE_FONT

    desa_stats = {}
    for data_row in hasil_data:
        desa = data_row[3].strip()
        status = data_row[10].strip()
        if desa not in desa_stats:
            desa_stats[desa] = {"berhasil": 0, "gagal": 0}
        if "BERHASIL" in status.upper():
            desa_stats[desa]["berhasil"] += 1
        else:
            desa_stats[desa]["gagal"] += 1

    for col_idx, h in enumerate(["Desa", "Berhasil", "Gagal", "Total"], 1):
        cell = ws3.cell(row=11, column=col_idx, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = THIN_BORDER

    ws3.column_dimensions["D"].width = 10
    for r_idx, (desa, stats) in enumerate(sorted(desa_stats.items()), 1):
        row_n = 11 + r_idx
        ws3.cell(row=row_n, column=1, value=desa).font = NORMAL_FONT
        ws3.cell(row=row_n, column=1).border = THIN_BORDER

        cell_b = ws3.cell(row=row_n, column=2, value=stats["berhasil"])
        cell_b.font = NORMAL_FONT
        cell_b.alignment = CENTER
        cell_b.fill = GREEN_FILL
        cell_b.border = THIN_BORDER

        cell_g = ws3.cell(row=row_n, column=3, value=stats["gagal"])
        cell_g.font = NORMAL_FONT
        cell_g.alignment = CENTER
        cell_g.fill = RED_FILL if stats["gagal"] > 0 else PatternFill()
        cell_g.border = THIN_BORDER

        cell_t = ws3.cell(row=row_n, column=4, value=stats["berhasil"] + stats["gagal"])
        cell_t.font = BOLD_FONT
        cell_t.alignment = CENTER
        cell_t.border = THIN_BORDER

    wb.save(OUTPUT_XLSX)
    print(f"Excel report saved: {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
