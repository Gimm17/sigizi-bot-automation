# 📋 CHANGELOG - Bot SiGizi Otomasi Input Data KIA

Semua perubahan penting pada proyek Bot SiGizi dicatat di sini.

---

## [v7.2] — 2026-04-29

### 🎯 Pencarian & Validasi Nama (`bot_sigizi_v7.py`)
- **NEW** **Smart Prefix Skipping:** Otomatis melewati kata awalan umum (MOH, MUH, MOHAMMAD, MUHAMMAD) saat melakukan pencarian per kata untuk mengurangi *noise* pencarian.
- **NEW** **Short-word Filtering:** Skip pencarian menggunakan kata yang terlalu pendek (< 3 huruf) seperti "M" atau "A".
- **NEW** **Strict Name Verification:** Sebelum klik hasil pencarian parsial, bot melakukan verifikasi silang (cross-check) apakah kata yang dicari benar-benar ada sebagai kata utuh di nama hasil (bukan sekadar substring di kata lain).
- **IMPROVED** Log error untuk bulan yang tidak ada diubah menjadi lebih jelas: `BULAN TIDAK ADA DI TABEL` (skip normal, bukan error crash).
- **IMPROVED** Mode `--retry` sekarang membaca **semua** file `report_*.md` yang ada (aggregasi history penuh), sehingga tidak mengulang anak yang sudah berhasil di sesi sebelumnya yang jauh.

### 📊 Excel Report & Merge (`merge_reports.py` & `fix_nama_gabungan.py`)
- **NEW** **Dynamic Merge:** `merge_reports.py` sekarang otomatis menemukan dan menggabungkan semua `report_*.md` di direktori.
- **NEW** **Koreksi Ejaan:** Diimplementasikan logika untuk mendeteksi log "Perubahan Nama" resmi dari `data_balita_v5.xlsx`. Nama lama (yang salah) akan dihapus otomatis dari laporan gabungan jika nama barunya sudah "BERHASIL".
- **NEW** Sheet baru **"Perubahan Nama"** di `report_gabungan_final.xlsx` untuk tracking nama yang dikoreksi (merah coret) beserta log resmi.
- **IMPROVED** Sheet "Code-skip" diganti menjadi **"Code Khusus M-P"** dengan tracking status aktual anak yang ber-code (BERHASIL/TIDAK DITEMUKAN), beserta legend penjelasannya.
- **NEW** Kolom **Code** ditambahkan ke dalam sheet "Tidak Ditemukan" untuk memudahkan tracking manual oleh nakes.

---

## [v7.1] — 2026-04-28

### 🎯 Logic Checklist Berdasarkan Code (`bot_sigizi_v7.py`)
- **NEW** Jawaban pertanyaan KIA sekarang **dinamis berdasarkan kolom Code** di Excel:

| Code | Perilaku |
|------|----------|
| Kosong | Semua pertanyaan dijawab **YA** (default) |
| `M` | **2 pertanyaan random** dijawab **TIDAK**, sisanya YA |
| `P` | **6 pertanyaan random** dijawab **TIDAK**, sisanya YA |
| Lainnya | Anak **di-skip** (tidak diproses) |

- **NEW** Posisi TIDAK di-**randomize** (`random.sample`) setiap anak agar terlihat natural
- **NEW** Log mencatat posisi mana yang dapat TIDAK: `OK Jawaban: 6 YA + 2 TIDAK (posisi: [3, 7])`
- **CHANGED** Skip logic: Code `M` dan `P` **tidak di-skip lagi** — hanya code selain M/P yang di-skip
- **NEW** Locator `input[type='radio'][value='2']` untuk klik radio button TIDAK

---

## [v7.0 GUI] — 2026-04-28

### 🖥️ GUI Desktop App (`bot_sigizi_app.py`)
- **NEW** Aplikasi GUI menggunakan **CustomTkinter** dengan dark theme premium
- **NEW** Panel kontrol kiri: file picker, dropdown filter, checkbox opsi, tombol aksi
- **NEW** Panel log kanan: stats bar, progress bar, log area (Consolas), tombol report
- **NEW** Dropdown filter **auto-populate dari isi Excel** (Desa, Posyandu, Bulan)
- **NEW** Dropdown Posyandu **dependent** — berubah otomatis saat Desa dipilih
- **NEW** Tombol **"Sudah Login"** muncul dinamis saat login diperlukan (gantikan `input()`)
- **NEW** Tombol **Stop** untuk menghentikan bot di tengah proses
- **NEW** Progress bar + stats real-time (✅ Sukses, ❌ Gagal, ⏭️ Skip)
- **NEW** Bot engine **embedded langsung** ke GUI (bukan subprocess) — fully portable

### 📦 Build Executable
- **NEW** Build `BotSiGizi.exe` (74.5 MB) menggunakan PyInstaller `--onefile --windowed`
- **FIX** Patch bug Python 3.10.0 `dis.py` line 292 (`IndexError: tuple index out of range`)
  - Tambah bounds check: `const_list[const_index] if const_index < len(const_list) else const_index`
  - Backup original: `dis.py.bak`
- **FIX** Upgrade PyInstaller 6.13.0 → 6.20.0
- **NEW** `BotSiGizi.bat` — launcher alternatif (double-click tanpa terminal)

---

## [v7.0 CLI] — 2026-04-28

### 🎯 Multi-Mode CLI (`bot_sigizi_v7.py`)
- **NEW** Migrasi dari `sys.argv` manual ke **`argparse`** dengan help lengkap
- **NEW** 11 flag CLI yang bisa dikombinasikan:

| Flag | Fungsi |
|------|--------|
| `--desa NAMA` | Filter desa tertentu (partial match, case-insensitive) |
| `--posyandu NAMA` | Filter posyandu tertentu |
| `--bulan NAMA` | Filter bulan tertentu (Januari, Maret, dll) |
| `--usia RANGE` | Filter rentang usia (`0-24`, `12-36`, `60+`) |
| `--nama NAMA` | Filter nama anak tertentu |
| `--retry` | Skip anak yang sudah BERHASIL di report sebelumnya |
| `--auto` | Mode otomatis tanpa konfirmasi |
| `--limit N` | Batasi jumlah anak yang diproses |
| `--dry-run` | Preview data saja, browser tidak dibuka |
| `--include-code` | Proses anak yang kolom Code-nya terisi |
| `--excel PATH` | Gunakan file Excel custom |

- **NEW** Fungsi `parse_usia_range()` — parsing format `0-24`, `60+`, `60`
- **NEW** Fungsi `apply_filters()` — semua filter diterapkan secara berurutan
- **NEW** Header startup menampilkan mode yang aktif
- **NEW** `INCLUDE_CODE` global flag untuk kontrol skip-code behavior

### 📖 README.md
- **NEW** Dokumentasi lengkap: instalasi, format Excel, penggunaan dasar
- **NEW** Tabel semua mode & filter CLI
- **NEW** 8 contoh kombinasi command
- **NEW** Penjelasan output & report (TXT, MD, XLSX)
- **NEW** FAQ & troubleshooting
- **NEW** Struktur file proyek

---

## [v6.1] — 2026-04-28

### 🔧 Perbaikan & Fitur Baru

#### Pencarian Nama Progresif
- **NEW** Logika pencarian bertahap: Full Name → Kata 1 → Kata 2 → dst.
- Jika "Wahyu Pratama" tidak ditemukan, otomatis coba "Wahyu", lalu "Pratama"
- Log strategi pencarian dan term yang berhasil

#### Auto-Skip Anak dengan Code
- **NEW** Anak yang kolom Code-nya terisi (`F` di Excel) otomatis di-skip
- Dicatat terpisah di `CODE_SKIP_LIST` dan dilaporkan di report

#### Sistem Report Otomatis (TXT + MD + XLSX)
- **NEW** Setiap run menghasilkan 3 file report:
  - `report_YYYYMMDD_HHMMSS.txt` — plain text tabel ASCII
  - `report_YYYYMMDD_HHMMSS.md` — Markdown dengan emoji status
  - `report_YYYYMMDD_HHMMSS.xlsx` — Excel multi-sheet berwarna
- **Detail per baris:** Timestamp, Nama, Desa, Posyandu, Usia, Bulan, Code, NIK, Bulan Dipilih, Status
- **Excel 3 sheet:** Hasil Proses (conditional formatting hijau/merah), Code-skip (kuning), Ringkasan

#### Usia Dinamis (0-59 / >59 Bulan)
- **FIX** Anak usia ≥60 bulan sekarang otomatis pilih dropdown `> 59 Bulan` (value=`590`)
- Sebelumnya hardcode `059` untuk semua usia

#### Mode Retry (`--retry`)
- **NEW** Baca file report `.md` terakhir, skip anak yang sudah `BERHASIL DISIMPAN`
- Hanya proses anak yang gagal/belum diproses

### 📊 Merge Reports (`merge_reports.py`)
- **NEW** Script untuk menggabungkan 2 report MD menjadi 1 Excel final
- Logika merge: status terbaik menang (Run 1 gagal + Run 2 berhasil → BERHASIL)
- **5 Sheet:** Hasil Gabungan, Berhasil, Tidak Ditemukan, Code-skip, Ringkasan + Breakdown per Desa
- Output: `report_gabungan_final.xlsx`

### 📊 Generate Excel Report (`generate_excel_report.py`)
- **NEW** Script standalone untuk convert report `.md` → `.xlsx`
- Bisa dijalankan terpisah tanpa menjalankan bot

---

## [v6.0] — 2026-04-27

### 🔧 Fix Dropdown Select2
- **FIX** Flow: Desa dipilih DULU → tunggu → baru Posyandu (dependent dropdown)
- **FIX** Select2 exact-match: prioritas Exact → Partial (target in opsi) → Partial (opsi in target) → Keyword → Fallback
- **FIX** Tahun auto-detect dari `datetime.now().year` (tidak hardcode 2026)
- **FIX** Usia matching pakai word-boundary (tidak false-match)
- **NEW** Support kolom F (Code) dari Excel (`data_balita_v2.xlsx`)
- **NEW** Retry logic saat error (max 2x)
- **NEW** Mode konfirmasi: `y`=Lanjut, `n`=Skip, `a`=Auto semua, `q`=Berhenti

---

## [v2.0] — 2026-04-27 (Awal)

### 🐛 Bug yang diperbaiki
1. **Dropdown Desa/Posyandu gagal**
   - Root cause: Script sebelumnya mencari Select2, padahal website pakai jQuery Chosen
   - Fix: Set nilai via JavaScript langsung ke `<select>` asli, lalu trigger event `change`

2. **Error "re.Pattern object is not iterable" pada Usia**
   - Root cause: `select_option(label=re.compile(...))` tidak valid di Playwright
   - Fix: Ambil semua option text dulu, cari yang cocok, baru `select_option(label=matched)`

3. **Bulan tidak ditemukan di tabel**
   - Root cause: `row.text_content()` mengambil semua teks row termasuk angka berat/tinggi
   - Fix: Cek hanya cell ke-2 (kolom Pengukuran Bulan) per row

### ✨ Fitur tambahan
- Screenshot otomatis saat error (untuk debug)
- Debug log nama field select yang ada di halaman
- Fallback selector yang lebih banyak

---

## 📁 File yang Dihasilkan Session Ini

| File | Deskripsi |
|------|-----------|
| `bot_sigizi_v7.py` | Bot CLI v7 dengan argparse multi-mode |
| `bot_sigizi_app.py` | GUI app (CustomTkinter) — fully integrated |
| `bot_sigizi_gui.py` | GUI app (subprocess mode) — versi awal |
| `merge_reports.py` | Gabungkan semua report MD → 1 Excel |
| `generate_excel_report.py` | Convert MD report → Excel |
| `fix_nama_gabungan.py` | Utility fix nama lama di laporan final |
| `update_code_sheet.py` | Utility update layout sheet Code Khusus |
| `README.md` | Dokumentasi lengkap |
| `CHANGELOG.md` | File ini |
| `BotSiGizi.bat` | Launcher batch file |
| `BotSiGizi.exe` | Executable portable (dist/) |
| `patch_dis.py` | Patch bug Python 3.10.0 dis.py |

---

**Maintained by:** Bot Otomasi SiGizi  
**Last Updated:** 29 April 2026
