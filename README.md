<div align="center">
  <h1>🤖 SiGizi Automation Bot v7.2</h1>
  <p><strong>Sistem Input Data Kesehatan Anak Terotomatisasi untuk Portal SiGizi Kesga Kemkes</strong></p>
  <img src="https://img.shields.io/badge/Python-3.10+-blue.svg?logo=python&logoColor=white" alt="Python">
  <img src="https://img.shields.io/badge/Playwright-Automation-green.svg?logo=playwright&logoColor=white" alt="Playwright">
  <img src="https://img.shields.io/badge/OpenPyXL-Excel-orange.svg" alt="OpenPyXL">
</div>

---

## 🌟 Tentang Proyek

**SiGizi Automation Bot** adalah *engine* otomasi browser tingkat lanjut yang dirancang khusus untuk memproses ribuan data KIA (Kesehatan Ibu dan Anak) ke portal **SiGizi Kesga Kemkes** (`sigizikesga.kemkes.go.id`). 

Dibangun dengan Python & Playwright, bot ini mengurangi ratusan jam kerja manual tenaga kesehatan (nakes) menjadi hitungan menit, dengan tingkat akurasi tinggi dan laporan (*audit trail*) yang komprehensif.

## **DIBANGUN DENGAN TUJUAN MEMPERMUDAH PARA NAKES, KARENA WEBSITE PEMERINAH JUSTRU MEMPERSULIT NAKES DENGAN INPUT MANUAL**
## **JUGA KALO BUAT WEBSITE ITU PAKE OTAK BUKAN PAKE FULL AI**

---

## ✨ Fitur Utama

- 🚀 **Input Otomatis:** Navigasi, pengisian form dropdown bersarang (*dependent dropdown*), pencarian nama anak, hingga simulasi pengisian survei checklist sesuai instruksi spesifik.
- 🧠 **Smart Search Engine:** Pencarian *progressive* bertahap (nama lengkap -> per kata), deteksi kata terlalu pendek, ignoransi kata sapaan umum (Moh, Muh), dan verifikasi silang (cross-check) meminimalkan risiko salah klik nama anak.
- 🔄 **Robust Retry System (`--retry`):** Resume proses yang terhenti secara otomatis. Bot membaca riwayat *report markdown* agregat dan hanya mengeksekusi data anak yang sebelumnya gagal atau belum diinput.
- 📊 **Dynamic Laporan Excel:** Setiap eksekusi menghasilkan laporan MD, TXT, dan Excel yang diwarnai bersyarat (*conditional formatting*). Terdapat *tools* khusus untuk menyatukan dan membersihkan ribuan report ke satu *dashboard* Excel akhir.
- 🖥️ **Mode CLI:** Dukungan argumen CLI yang kaya untuk eksekusi terminal yang fleksibel dan otomatis.

---

## 🔧 Persyaratan Sistem

- **OS:** Windows / macOS / Linux
- **Python:** Versi `3.10` atau yang lebih baru
- **Library:** `playwright`, `openpyxl`

---

## 📦 Instalasi

1. **Clone Repositori:**
   ```bash
   git clone https://github.com/Gimm17/sigizi-bot-automation.git
   cd sigizi-bot-automation
   ```

2. **Install Dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

3. **Install Chromium Engine:**
   ```bash
   playwright install chromium
   ```

---

## 📂 Struktur File Excel (`data_balita_v5.xlsx`)

Bot membaca data secara presisi berdasarkan format berikut (baris 1 adalah header):

| 🅰️ Kolom A | 🅱️ Kolom B | 🇨 Kolom C | 🇩 Kolom D | 🇪 Kolom E | 🇫 Kolom F |
| --- | --- | --- | --- | --- | --- |
| **Desa/Kelurahan** | **Posyandu** | **Usia (Bulan)** | **Nama Anak** | **Bulan Pengukuran** | **Code** *(Opsional)* |
| Kasiguncu | Mawar Merah 2 | 48 | Wahyu Pratama | Januari | *[Kosong / M / P]* |

> **💡 Apa itu Kolom Code?**
> - **Kosong:** Semua pertanyaan checklist KIA dijawab **"YA"**.
> - **M (Masalah Ringan):** 2 pertanyaan dipilih secara acak (random) dijawab **"TIDAK"**, sisanya "YA".
> - **P (Masalah Berat):** 6 pertanyaan dipilih secara acak (random) dijawab **"TIDAK"**, sisanya "YA".

---

## 💻 Penggunaan Cepat (CLI)

Gunakan *command prompt* atau terminal di dalam folder proyek.

### Proses Semua Data dengan Auto-pilot
```bash
python bot_sigizi_v7.py --auto
```

### Resume/Retry Data yang Gagal Saja
```bash
python bot_sigizi_v7.py --retry --auto
```

### Simulasi/Test (Dry Run - Tanpa Buka Browser)
```bash
python bot_sigizi_v7.py --limit 10 --dry-run
```

### Filter Desa dan Bulan Tertentu
```bash
python bot_sigizi_v7.py --desa "Kasiguncu" --bulan "Januari" --auto
```

---

## 🛠️ Tools Manajemen Data (Excel)

SiGizi Automation Bot dilengkapi dengan skrip pengolah data agar nakes dapat memantau status secara *bird-eye view*.

### 1. Gabungkan Semua Report (`merge_reports.py`)
Mencari seluruh file `report_*.md` hasil eksekusi bot di direktori dan merangkumnya menjadi satu file super Excel **`report_gabungan_final.xlsx`**.
```bash
python merge_reports.py
```

### 2. Perbaiki Rekap Nama Laporan (`fix_nama_gabungan.py`)
Seringkali nakes memperbaiki salah ejaan nama di Excel sumber, menyebabkan duplikasi anak dengan status gagal vs berhasil. Skrip ini mendeteksi histori log *"Perubahan Nama"* dari Excel utama dan secara otomatis menghapus record nama yang gagal dari laporan final jika record nama yang sudah dibetulkan berstatus "BERHASIL".
```bash
python fix_nama_gabungan.py
```

### 3. Update Status Code Khusus (`update_code_sheet.py`)
Membangun sheet *"Code Khusus M-P"* di Excel laporan untuk melacak spesifik nasib anak dengan intervensi gizi (kode M/P).
```bash
python update_code_sheet.py
```

---

## 📜 Arsitektur Laporan Excel Final

Laporan akhir (`report_gabungan_final.xlsx`) dirancang sangat rapi dengan pembagian *sheet*:

1. 🔵 **Hasil Gabungan:** *Deduplicated master record* dari seluruh anak yang pernah diproses.
2. 🟢 **Berhasil:** Daftar anak yang *sukses* diinput ke dalam portal.
3. 🔴 **Tidak Ditemukan:** Daftar anak yang gagal diproses beserta alasannya (Nama salah / Bulan pengukuran tidak tersedia di SiGizi).
4. 🟡 **Code Khusus M-P:** Sorotan anak yang diproses dengan logika checklist khusus (M/P).
5. 📊 **Ringkasan:** Dashboard statistik persentase kesuksesan proses per wilayah posyandu.
6. 🟠 **Perubahan Nama:** Histori dokumentasi audit atas seluruh nama anak yang telah direvisi oleh nakes.

---

## ❓ FAQ & Solusi

**Q: Bot salah memilih Posyandu?**  
A: Sistem menggunakan seleksi dropdown *fuzzy-matching*. Pastikan nama Posyandu di Excel ditulis spesifik (contoh: *Melati 1 (Desa X)*).

**Q: Kenapa status anak "BULAN TIDAK ADA DI TABEL"?**  
A: Ini berarti nama anak berhasil ditemukan di portal, tetapi kader Posyandu belum meng-input data penimbangan untuk bulan yang di-request di form utama SiGizi.

**Q: Anak usia di atas 5 tahun (60+ bulan)?**  
A: Tenang. Logika bot v7 secara pintar akan membypass usia parsial dan langsung merutekan ke kelompok "> 59 Bulan".

---

<div align="center">
  <p>Dikembangkan untuk mendukung digitalisasi Kesehatan Ibu dan Anak.</p>
  <p><strong>v7.2</strong> | 2026</p>
</div>
