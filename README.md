# Portal SPMB SMK Mekanika (Vercel + Google Sheets & Apps Script)

Paket ini berisi frontend lengkap Portal SPMB SMK Mekanika (`index.html`), konfigurasi Vercel (`vercel.json`), dan backend Google Apps Script (`apps-script/Code.gs`) yang menggunakan Google Sheets sebagai database dan Google Drive untuk menyimpan berkas unggahan siswa.

## 1. Setup Database Google Sheets & Apps Script
1. Buka [Google Sheets](https://sheets.google.com) dan buat spreadsheet baru (misalnya: **Database SPMB SMK Mekanika 2025**).
2. Di menu atas, klik **Ekstensi (Extensions) → Apps Script**.
3. Hapus seluruh isi editor bawaan, lalu salin-tempel isi file `apps-script/Code.gs`.
4. Simpan proyek (`Ctrl+S`), pilih fungsi **`setupDatabase`** di toolbar atas, lalu klik **Run** dan berikan izin akses Google Sheets & Google Drive.
   - Ini otomatis membuat 4 sheet: `Pendaftar`, `Audit_Log`, `Ekspor_Log`, `Konfigurasi`, serta folder `SPMB_SMK_Mekanika_Berkas_2025` di Google Drive Anda.
5. Klik **Deploy → New deployment**:
   - Type: **Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
6. Klik **Deploy**, lalu salin **Web App URL** (format: `https://script.google.com/macros/s/.../exec`).

## 2. Menghubungkan Website ke Apps Script
Ada dua cara:
- **Cara Langsung (Disarankan untuk produksi):** Buka `index.html`, cari konstanta `DEFAULT_APPS_SCRIPT_URL = ''`, dan isi dengan URL Web App Anda sebelum deploy ke Vercel.
- **Cara Melalui UI:** Setelah website dibuka, masuk ke **Panel Admin → Konfigurasi API**, tempel URL Web App Anda, lalu klik **Simpan & Sinkronkan**.

## 3. Deploy ke Vercel
1. Ekstrak folder ini, lalu unggah ke repositori GitHub Anda (atau gunakan Vercel CLI):
   ```bash
   npx vercel --prod
   ```
2. Jika melalui dashboard [Vercel](https://vercel.com): pilih **Add New Project → Import Git Repository**, biarkan Framework Preset sebagai **Other** (Static), lalu klik **Deploy**.
