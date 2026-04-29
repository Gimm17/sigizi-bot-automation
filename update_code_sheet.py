import openpyxl, shutil
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

GRN_FILL = PatternFill("solid", fgColor="C6EFCE")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
YLW_FILL = PatternFill("solid", fgColor="FFEB9C")
NRM  = Font(name="Segoe UI", size=10)
BLD  = Font(name="Segoe UI", bold=True, size=10)
BDR  = Border(*(Side(style="thin", color="D0D0D0") for _ in range(4)))
CTR  = Alignment(horizontal="center", vertical="center")
LFT  = Alignment(horizontal="left", vertical="center", wrap_text=True)
HDR_FONT   = Font(name="Segoe UI", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Segoe UI", bold=True, size=14, color="1F4E79")
SUB_FONT   = Font(name="Segoe UI", size=10, italic=True, color="666666")

# Data anak ber-code dengan status aktual
CODED_DATA = [
    # (nama, code, desa, posyandu, usia, bulan, status, keterangan)
    ("Tenri",            "M", "Kasiguncu", "Mawar Merah 3 (Ratolene)", 12, "Januari",  "BERHASIL DISIMPAN", "2 checklist TIDAK random"),
    ("Nursafia",         "M", "Kasiguncu", "Mawar Merah 3 (Ratolene)", 12, "Februari", "TIDAK DITEMUKAN",   "2 checklist TIDAK random"),
    ("Diandra",          "M", "Betania",   "Seruni",                   36, "Januari",  "TIDAK DITEMUKAN",   "2 checklist TIDAK random"),
    ("Aleavandirga",     "M", "Lanto Jaya","Bougenvil 1",              36, "Januari",  "TIDAK DITEMUKAN",   "Nama lama - sudah diganti MOH ABDULLAH"),
    ("Feriyanto",        "P", "Pinedapa",  "Kamboja",                  48, "Februari", "BERHASIL DISIMPAN", "6 checklist TIDAK random"),
    ("Sya'ban Saputra",  "M", "Pinedapa",  "Kamboja",                  12, "Februari", "TIDAK DITEMUKAN",   "Nama lama - sudah diganti Moh Fatih Al faqih"),
    ("Feiran",           "M", "Pinedapa",  "Kamboja",                  24, "Februari", "DIHAPUS",           "Nama salah - diganti Feriyanto (P)"),
]

wb = openpyxl.load_workbook("report_gabungan_final.xlsx")

# Hapus sheet lama
if "Code-skip" in wb.sheetnames:
    idx = wb.sheetnames.index("Code-skip")
    del wb["Code-skip"]
else:
    idx = 4

# Buat sheet baru
ws = wb.create_sheet("Code Khusus M-P", idx)
ws.sheet_properties.tabColor = "FFC000"

# Judul
ws.merge_cells("A1:I1")
ws["A1"] = "ANAK DENGAN CODE M/P — DIPROSES DENGAN ATURAN KHUSUS"
ws["A1"].font = TITLE_FONT
ws["A1"].alignment = Alignment(horizontal="center")

ws.merge_cells("A2:I2")
ws["A2"] = "Code M = 2 pertanyaan TIDAK (random) | Code P = 6 pertanyaan TIDAK (random) | Sisanya YA"
ws["A2"].font = SUB_FONT
ws["A2"].alignment = Alignment(horizontal="center")

berhasil_code = sum(1 for d in CODED_DATA if d[6] == "BERHASIL DISIMPAN")
ws.merge_cells("A3:I3")
ws["A3"] = f"Total: {len(CODED_DATA)} anak ber-code  |  Berhasil: {berhasil_code}  |  Gagal/Hapus: {len(CODED_DATA)-berhasil_code}"
ws["A3"].font = Font(name="Segoe UI", bold=True, size=11)
ws["A3"].alignment = Alignment(horizontal="center")

# Header
headers = ["No", "Nama Anak", "Code", "Desa", "Posyandu", "Usia", "Bulan", "Status", "Keterangan"]
widths  = [5, 22, 8, 16, 28, 8, 12, 24, 38]
for ci, (h, w) in enumerate(zip(headers, widths), 1):
    c = ws.cell(row=5, column=ci, value=h)
    c.font      = HDR_FONT
    c.fill      = PatternFill("solid", fgColor="FFC000")
    c.alignment = CTR
    c.border    = BDR
    ws.column_dimensions[get_column_letter(ci)].width = w

# Data rows
for ri, d in enumerate(CODED_DATA, 1):
    nama, code, desa, posy, usia, bulan, status, ket = d
    vals = [ri, nama, code, desa, posy, usia, bulan, status, ket]
    for ci, v in enumerate(vals, 1):
        c = ws.cell(row=5+ri, column=ci, value=v)
        c.font, c.border = NRM, BDR
        c.alignment = CTR if ci in (1, 3, 6) else LFT

        if status == "BERHASIL DISIMPAN":
            if ci == 3:
                c.fill = PatternFill("solid", fgColor="00B050")
                c.font = Font(name="Segoe UI", bold=True, color="FFFFFF", size=11)
            elif ci == 8:
                c.fill = GRN_FILL
                c.font = Font(name="Segoe UI", bold=True, color="006100", size=10)
            else:
                c.fill = PatternFill("solid", fgColor="EBF5EC")
        elif status == "DIHAPUS":
            if ci == 2:
                c.font = Font(name="Segoe UI", size=10, color="888888", strikethrough=True)
            if ci == 8:
                c.fill = PatternFill("solid", fgColor="EEEEEE")
                c.font = Font(name="Segoe UI", size=10, color="888888")
            if ci not in (2, 8):
                c.fill = PatternFill("solid", fgColor="F5F5F5")
        else:  # TIDAK DITEMUKAN
            if ci == 3:
                c.fill = PatternFill("solid", fgColor="C00000")
                c.font = Font(name="Segoe UI", bold=True, color="FFFFFF", size=11)
            elif ci == 8:
                c.fill = RED_FILL
                c.font = Font(name="Segoe UI", bold=True, color="9C0006", size=10)
            else:
                c.fill = PatternFill("solid", fgColor="FFF0F0")

ws.freeze_panes = "A6"

# Legend
leg_row = 5 + len(CODED_DATA) + 2
ws.merge_cells(f"A{leg_row}:I{leg_row}")
ws[f"A{leg_row}"] = "KETERANGAN"
ws[f"A{leg_row}"].font = BLD

leg_items = [
    ("Code M", "Masalah ringan - 2 pertanyaan dijawab TIDAK secara acak, sisanya YA"),
    ("Code P", "Masalah berat - 6 pertanyaan dijawab TIDAK secara acak, sisanya YA"),
    ("BERHASIL DISIMPAN", "Data berhasil diinput ke SiGizi dengan aturan checklist code"),
    ("TIDAK DITEMUKAN",   "Nama tidak cocok di database SiGizi (perlu cek manual nakes)"),
    ("DIHAPUS",           "Nama salah/duplikat, telah dihapus dari laporan utama"),
]
for i, (label, desc) in enumerate(leg_items):
    c1 = ws.cell(row=leg_row+1+i, column=1, value=label)
    c1.font = BLD
    c1.border = BDR
    c1.fill = YLW_FILL
    ws.merge_cells(f"B{leg_row+1+i}:I{leg_row+1+i}")
    c2 = ws.cell(row=leg_row+1+i, column=2, value=desc)
    c2.font = NRM
    c2.border = BDR
    c2.alignment = LFT

# Simpan
TEMP = "report_gabungan_final_temp.xlsx"
wb.save(TEMP)
try:
    shutil.move(TEMP, "report_gabungan_final.xlsx")
    print("OK: Sheet Code-skip diganti Code Khusus (M/P)")
except Exception as e:
    print(f"Tutup Excel! Tersimpan sebagai: {TEMP}")
print(f"Total: {len(CODED_DATA)} anak | Berhasil: {berhasil_code} | Gagal: {len(CODED_DATA)-berhasil_code}")
