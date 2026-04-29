# 🤖 Bot SiGizi - Otomatisasi Input Data KIA

> Bot otomatis untuk input data kesehatan balita ke portal **SiGizi Kesga Kemkes** (`sigizikesga.kemkes.go.id`)

## 📋 Daftar Isi

- [Persyaratan](#-persyaratan)
- [Instalasi](#-instalasi)
- [Format Excel](#-format-excel)
- [Penggunaan Dasar](#-penggunaan-dasar)
- [Mode & Filter CLI](#-mode--filter-cli)
- [Contoh Kombinasi](#-contoh-kombinasi)
- [Output & Report](#-output--report)
- [Tools Tambahan](#-tools-tambahan)
- [FAQ & Troubleshooting](#-faq--troubleshooting)

---

## 🔧 Persyaratan

| Software | Versi |
|----------|-------|
| Python | 3.10+ |
| pip packages | `playwright`, `openpyxl` |
| Browser | Chromium (auto-install) |

## 📦 Instalasi

```bash
# Install dependencies
pip install playwright openpyxl

# Install browser Chromium
python -m playwright install chromium
```

## 📊 Format Excel

File: `data_balita_v2.xlsx` (default)

| Kolom | Isi | Contoh |
|-------|-----|--------|
| A | Desa/Kelurahan | Kasiguncu |
| B | Posyandu | Mawar Merah 2 (Patirobajo) |
| C | Usia (Bulan) | 48 |
| D | Nama Anak | Wahyu |
| E | Bulan | Januari |
| F | Code *(opsional)* | M / P / kosong |

> **Catatan:** Baris 1 = header, data mulai baris 2. Anak dengan **Code terisi** akan otomatis di-skip (kecuali pakai `--include-code`).

---

## 🚀 Penggunaan Dasar

### Proses semua data (dengan konfirmasi manual)
```bash
py bot_sigizi_v7.py
```

### Mode auto (tanpa konfirmasi)
```bash
py bot_sigizi_v7.py --auto
```

### Preview tanpa membuka browser
```bash
py bot_sigizi_v7.py --dry-run
```

---

## 🎯 Mode & Filter CLI

### Filter Data

| Flag | Fungsi | Contoh |
|------|--------|--------|
| `--desa NAMA` | Hanya proses desa tertentu | `--desa Kasiguncu` |
| `--posyandu NAMA` | Hanya proses posyandu tertentu | `--posyandu "Melati 1"` |
| `--bulan NAMA` | Hanya proses bulan tertentu | `--bulan Maret` |
| `--usia RANGE` | Filter rentang usia (bulan) | `--usia 0-24` atau `--usia 60+` |
| `--nama NAMA` | Hanya proses anak tertentu | `--nama Wahyu` |

> Semua filter bersifat **partial match** dan **case-insensitive**.

### Behavior Mode

| Flag | Fungsi |
|------|--------|
| `--auto` | Mode otomatis tanpa konfirmasi (setara tekan `a`) |
| `--retry` | Skip anak yang sudah **BERHASIL** di report sebelumnya |
| `--limit N` | Batasi jumlah anak yang diproses |
| `--dry-run` | Preview data saja, browser tidak dibuka |
| `--include-code` | Ikut proses anak yang kolom Code-nya terisi |
| `--excel PATH` | Gunakan file Excel custom |

---

## 🔀 Contoh Kombinasi

### Proses hanya 1 desa dalam mode auto
```bash
py bot_sigizi_v7.py --desa Mapane --auto
```

### Retry anak yang gagal + hanya bulan Januari
```bash
py bot_sigizi_v7.py --retry --bulan Januari --auto
```

### Preview anak usia 0-24 bulan di posyandu tertentu
```bash
py bot_sigizi_v7.py --posyandu "Nemalinga 1" --usia 0-24 --dry-run
```

### Proses 5 anak pertama desa Betania
```bash
py bot_sigizi_v7.py --desa Betania --limit 5
```

### Retry semua yang gagal, termasuk yang punya Code
```bash
py bot_sigizi_v7.py --retry --include-code --auto
```

### Cari anak tertentu saja
```bash
py bot_sigizi_v7.py --nama Wahyu --auto
```

### Pakai file Excel lain
```bash
py bot_sigizi_v7.py --excel data_batch2.xlsx --auto
```

### Proses usia >59 bulan di semua desa
```bash
py bot_sigizi_v7.py --usia 60+ --auto
```

---

## 📄 Output & Report

Setiap kali bot selesai, 3 file report otomatis di-generate:

| File | Format | Isi |
|------|--------|-----|
| `report_YYYYMMDD_HHMMSS.txt` | Plain text | Tabel ASCII + ringkasan |
| `report_YYYYMMDD_HHMMSS.md` | Markdown | Tabel markdown + emoji status |
| `report_YYYYMMDD_HHMMSS.xlsx` | Excel | Multi-sheet berwarna + auto-filter |

### Isi Report

Setiap baris mencatat:
- **Timestamp** — Waktu proses
- **Nama, Desa, Posyandu, Usia, Bulan** — Dari Excel
- **NIK** — Diambil dari hasil pencarian di SiGizi
- **Bulan Dipilih** — Bulan yang diklik di halaman Input KIA
- **Status** — `BERHASIL DISIMPAN` / `TIDAK DITEMUKAN` / `BULAN TIDAK DITEMUKAN`

### Sheet Excel Report

| Sheet | Warna | Isi |
|-------|-------|-----|
| Hasil Proses | 🔵 Biru | Semua data + status hijau/merah |
| Code-skip | 🟡 Kuning | Anak yang di-skip karena Code |
| Ringkasan | 🔵 Biru | Total + persentase |

---

## 🛠️ Tools Tambahan

### Merge Reports (Gabungkan hasil 2 run)
```bash
py merge_reports.py
```
Gabungkan `report_*01*.md` + `report_*02*.md` → `report_gabungan_final.xlsx` dengan 5 sheet:
- Hasil Gabungan, Berhasil, Tidak Ditemukan, Code-skip, Ringkasan

### Generate Excel dari Report MD
```bash
py generate_excel_report.py
```
Convert report `.md` → `.xlsx` (standalone).

---

## ❓ FAQ & Troubleshooting

### Bot memilih Posyandu yang salah
Bot menggunakan prioritas: **Exact match** > **Partial match** > **Keyword match**. Pastikan nama Posyandu di Excel sesuai dengan di SiGizi.

### Anak usia 60+ tidak dicari dengan benar
v7 otomatis memilih dropdown **"> 59 Bulan"** untuk anak usia ≥60 bulan.

### Saya ingin melanjutkan yang gagal saja
```bash
py bot_sigizi_v7.py --retry --auto
```
Bot membaca report `.md` terakhir dan skip anak yang sudah BERHASIL.

### Saya ingin proses anak yang sudah ada Code-nya
```bash
py bot_sigizi_v7.py --include-code
```

### Timeout / koneksi lambat
Bot sudah memiliki retry logic. Jika masih gagal, coba jalankan ulang. Pastikan koneksi internet stabil.

### Bagaimana cara lihat semua opsi?
```bash
py bot_sigizi_v7.py --help
```

---

## 📁 Struktur File

```
AUTOMASI_SIGIZI/
├── bot_sigizi_v7.py           # Bot utama v7 (CLI)
├── bot_sigizi_v6.1.py         # Versi sebelumnya
├── data_balita_v2.xlsx        # Data input (Desa, Posyandu, Usia, Nama, Bulan, Code)
├── session.json               # Session login (auto-generated)
├── log_hasil.txt              # Log console
├── report_*.txt               # Report plain text
├── report_*.md                # Report markdown
├── report_*.xlsx              # Report Excel
├── report_gabungan_final.xlsx # Hasil merge 2 report
├── merge_reports.py           # Tool merge reports
├── generate_excel_report.py   # Tool generate Excel
└── README.md                  # Dokumentasi ini
```

---

**Version:** 7.0  
**Author:** Bot Otomasi SiGizi  
**Last Updated:** April 2026
