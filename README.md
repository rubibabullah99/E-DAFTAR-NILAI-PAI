# E-DAFTAR NILAI PAI SD (Google Apps Script)

Aplikasi Administrasi Pembelajaran & Penilaian **Pendidikan Agama Islam dan Budi Pekerti (PAI & BP) SD Kelas 1–6 (Fase A, B, dan C)** berbasis **Google Apps Script (GAS)** dan **Google Sheets Database**, terintegrasi dengan **Antigravity IDE** & **`clasp`**.

## Fitur Utama

- **8 Tab Terpisah & Responsif (`Auto`, `Versi HP`, `Versi Laptop`)**:
  1. **Tab 1 — Identitas**: Identitas Sekolah, Kepala Sekolah, Guru PAI, Tahun Ajaran, Semester Aktif, & KKTP.
  2. **Tab 2 — Data Kelas**: Manajemen Peserta Didik Kelas 1–6 (Fase A, B, C) + Download Template, Import & Export Excel/CSV.
  3. **Tab 3 — TP**: Tujuan Pembelajaran lengkap KKO, Level SOLO, IKTP, Alokasi JP & Pertemuan (4 JP/pertemuan).
  4. **Tab 4 — ATP**: Alur Tujuan Pembelajaran dengan indikator kuota ideal **18 Pertemuan = 72 JP/Semester** (36 Pertemuan = 144 JP/Tahun).
  5. **Tab 5 — Formatif**: Penilaian per TP di bawah 5 elemen ringkas (`AQH`, `AKD`, `AKL`, `FKH`, `SPI`) dan kode TP ringkas (`TP 1`, `TP 2`, dst.).
  6. **Tab 6 — Sumatif**: Kolom **SLM per Elemen** otomatis tersinkron dari Formatif + input `STS` & `SAS` → **`N.A Sumatif` (Bilangan Bulat)**.
  7. **Tab 7 — Nilai Akhir**: Perhitungan otomatis Rata-rata Formatif & Sumatif menjadi **Nilai Akhir Rapor (Bulat tanpa koma)** + status ketuntasan KKTP.
  8. **Tab 8 — Rekap, Backup, Upload Restore & Reset Aman**:
     - **Backup Semua Data (`.json`)** ke Google Drive + unduhan lokal mencakup **Seluruh Kelas (1–6), Seluruh Nilai, & Seluruh Semester (1–2)** (atau opsi per kelas).
     - **Upload / Restore Backup (`.json`)** lengkap dengan pratinjau cakupan kelas/semester, mode *Pulihkan Penuh (Replace)* atau *Gabungkan (Merge)*, serta *auto-backup* pengaman ke Google Drive.
     - **Export Excel Semua Kelas & Nilai (`.xlsx` Multi-Sheet)**.
     - **Reset Aman** dengan *auto-backup* wajib + konfirmasi ganda ketik `RESET`.
- **Seed Data Bawaan Lengkap (CP BKPDM No. 20 Tahun 2026)**:
  - **135 TP** & **135 ATP** siap pakai untuk Kelas 1–6 (Fase A, Fase B, dan Fase C).
- **2 Mode Tampilan Eksplisit + Responsif Otomatis**:
  - Sakelar langsung **`Auto`**, **`Versi HP`**, dan **`Versi Laptop`**, serta dukungan parameter URL `?mode=hp` atau `?mode=laptop`.

## Struktur Proyek

```text
├── .clasp.json.example
├── .gitignore
├── README.md
├── appsscript/
│   ├── appsscript.json
│   ├── Code.gs
│   ├── SeedData.gs
│   └── Index.html
├── database/
│   └── database_pai_sd_abc.json
├── docs/
│   └── PROMPT_ANTIGRAVITY_IDE.txt
└── referensi_template/
    └── (Dokumen referensi .docx, .xlsx, dan seed JSON)
```

## Cara Menjalankan & Deploy dengan `clasp`

1. Salin `.clasp.json.example` menjadi `.clasp.json`, lalu isi `scriptId` project Google Apps Script Anda:
   ```json
   {
     "scriptId": "ISI_DENGAN_SCRIPT_ID_ANDA_DI_APPS_SCRIPT",
     "rootDir": "./appsscript"
   }
   ```
2. Unggah seluruh kode ke Google Apps Script:
   ```bash
   clasp push
   ```
3. Buka editor Google Apps Script, jalankan `setupDatabase()` (atau langsung buka URL Web App karena `doGet` otomatis menginisialisasi seluruh sheet database), lalu deploy sebagai Web App:
   ```bash
   clasp deploy
   ```
