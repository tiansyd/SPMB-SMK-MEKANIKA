/**
 * ============================================================================
 * PORTAL SPMB SMK MEKANIKA — BACKEND GOOGLE APPS SCRIPT + GOOGLE SHEETS
 * ============================================================================
 * Cara Penggunaan:
 * 1. Buat Google Spreadsheet baru di Google Drive.
 * 2. Buka menu: Ekstensi (Extensions) > Apps Script.
 * 3. Hapus kode bawaan dan tempel seluruh kode ini.
 * 4. Jalankan fungsi `setupDatabase()` sekali (klik Run) dan berikan izin akses.
 * 5. Klik Deploy > New deployment > Web app:
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 6. Salin URL Web App yang muncul, lalu tempel di menu "Konfigurasi API"
 *    pada website atau langsung isi konstanta DEFAULT_APPS_SCRIPT_URL di index.html.
 * ============================================================================
 */

const DRIVE_FOLDER_NAME = 'SPMB_SMK_Mekanika_Berkas_2025';

const HEADERS_PENDAFTAR = [
  'no_registrasi', 'pin_verifikasi', 'tanggal_daftar', 'gelombang',
  'status_seleksi', 'status_va', 'nilai_cbt', 'ruang_cbt', 'jadwal_cbt',
  'nisn', 'nik', 'nama_lengkap', 'jenis_kelamin', 'tempat_lahir', 'tanggal_lahir',
  'status_keluarga', 'anak_ke', 'jumlah_saudara', 'tinggi_badan', 'hobi',
  'agama', 'pendidikan_sebelumnya', 'email', 'no_hp', 'no_kk', 'alamat',
  'nama_ayah', 'pendidikan_ayah', 'pekerjaan_ayah', 'penghasilan_ayah', 'hp_ayah', 'nik_ayah', 'ktp_ayah_url',
  'nama_ibu', 'pendidikan_ibu', 'pekerjaan_ibu', 'penghasilan_ibu', 'hp_ibu', 'nik_ibu', 'ktp_ibu_url',
  'nama_wali', 'pendidikan_wali', 'pekerjaan_wali', 'penghasilan_wali', 'hp_wali', 'nik_wali', 'ktp_wali_url',
  'npsn_sekolah', 'asal_sekolah', 'status_sekolah', 'tahun_lulus',
  'jurusan_1', 'jurusan_2', 'punya_prestasi', 'berkas_url', 'pas_foto_url',
  'catatan_verifikator', 'status_dokumen_json'
];

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ensureSheet(ss, 'Pendaftar', HEADERS_PENDAFTAR);
  ensureSheet(ss, 'Audit_Log', ['timestamp', 'no_registrasi', 'aktor', 'aksi', 'catatan']);
  ensureSheet(ss, 'Ekspor_Log', ['timestamp', 'nama_file', 'format', 'jumlah_baris', 'operator', 'checksum']);
  const cfgSheet = ensureSheet(ss, 'Konfigurasi', ['kunci', 'nilai']);

  if (cfgSheet.getLastRow() <= 1) {
    cfgSheet.getRange(2, 1, 6, 2).setValues([
      ['tahun_ajaran', '2025/2026'],
      ['gelombang_aktif', 'Gelombang 1 Reguler'],
      ['biaya_formulir', '200000'],
      ['kuota_TKR', '80'],
      ['kuota_TSM', '70'],
      ['kuota_DKV', '50']
    ]);
  }

  getOrCreateDriveFolder(DRIVE_FOLDER_NAME);
  return 'Database SPMB SMK Mekanika berhasil disiapkan!';
}

function ensureSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setFontWeight('bold')
      .setBackground('#1E40AF')
      .setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateDriveFolder(folderName) {
  const folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(folderName);
}

function saveBase64File(base64Data, fileName, subFolderPrefix) {
  if (!base64Data || typeof base64Data !== 'string' || !base64Data.startsWith('data:')) {
    return '';
  }
  try {
    const parts = base64Data.split(',');
    const mimeMatch = parts[0].match(/:(.*?);/);
    const mimeType = mimeMatch ? mimeMatch[1] : 'application/octet-stream';
    const bytes = Utilities.base64Decode(parts[1]);
    const blob = Utilities.newBlob(bytes, mimeType, (subFolderPrefix ? subFolderPrefix + '_' : '') + fileName);
    const folder = getOrCreateDriveFolder(DRIVE_FOLDER_NAME);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (err) {
    return '';
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function sheetToObjects(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  const headers = data[0];
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = row[i];
    });
    return obj;
  });
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || 'list';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const pendaftarSheet = ensureSheet(ss, 'Pendaftar', HEADERS_PENDAFTAR);
    const auditSheet = ensureSheet(ss, 'Audit_Log', ['timestamp', 'no_registrasi', 'aktor', 'aksi', 'catatan']);
    const eksporSheet = ensureSheet(ss, 'Ekspor_Log', ['timestamp', 'nama_file', 'format', 'jumlah_baris', 'operator', 'checksum']);

    const applicants = sheetToObjects(pendaftarSheet);

    if (action === 'check') {
      const q = String((e.parameter && e.parameter.query) || '').trim().toLowerCase();
      const found = applicants.find(a =>
        String(a.no_registrasi).toLowerCase() === q ||
        String(a.nisn).toLowerCase() === q ||
        String(a.nik).toLowerCase() === q
      );
      if (!found) {
        return jsonResponse({ ok: false, error: 'Data pendaftar tidak ditemukan.' });
      }
      return jsonResponse({ ok: true, data: found });
    }

    const auditLogs = sheetToObjects(auditSheet).reverse().slice(0, 100);
    const exportLogs = sheetToObjects(eksporSheet).reverse().slice(0, 50);

    return jsonResponse({
      ok: true,
      applicants: applicants,
      auditLogs: auditLogs,
      exportLogs: exportLogs,
      serverTime: new Date().toISOString()
    });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const raw = e.postData && e.postData.contents ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const action = payload.action || 'register';
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const pendaftarSheet = ensureSheet(ss, 'Pendaftar', HEADERS_PENDAFTAR);
    const auditSheet = ensureSheet(ss, 'Audit_Log', ['timestamp', 'no_registrasi', 'aktor', 'aksi', 'catatan']);
    const eksporSheet = ensureSheet(ss, 'Ekspor_Log', ['timestamp', 'nama_file', 'format', 'jumlah_baris', 'operator', 'checksum']);

    const nowIso = new Date().toISOString();

    if (action === 'register') {
      const d = payload.data || {};
      const seq = String(pendaftarSheet.getLastRow()).padStart(5, '0');
      const rand = Math.floor(100 + Math.random() * 900);
      const noReg = d.no_registrasi || ('REG-2025-MEK-' + seq + rand).slice(0, 18);
      const pin = String(Math.floor(100000 + Math.random() * 900000));

      const ktpAyahUrl = saveBase64File(d.ktp_ayah_base64, 'KTP_Ayah.jpg', noReg);
      const ktpIbuUrl = saveBase64File(d.ktp_ibu_base64, 'KTP_Ibu.jpg', noReg);
      const ktpWaliUrl = saveBase64File(d.ktp_wali_base64, 'KTP_Wali.jpg', noReg);
      const berkasUrl = saveBase64File(d.berkas_base64, d.berkas_name || 'Berkas_Pendukung.pdf', noReg);
      const pasFotoUrl = saveBase64File(d.pas_foto_base64, 'Pas_Foto_3x4.jpg', noReg);

      const defaultDocs = JSON.stringify({ kk: true, ktp: Boolean(ktpAyahUrl || ktpIbuUrl), rapor: true, foto: true, medis: true });

      const record = {
        no_registrasi: noReg,
        pin_verifikasi: pin,
        tanggal_daftar: nowIso,
        gelombang: d.gelombang || 'Gelombang 1 Reguler',
        status_seleksi: 'Menunggu Verifikasi',
        status_va: 'Menunggu Pembayaran VA',
        nilai_cbt: '-',
        ruang_cbt: 'Lab CBT Komputer 02',
        jadwal_cbt: 'Sabtu, 19 Juli 2025 • 08:00 - 12:00 WIB',
        nisn: d.nisn || '',
        nik: d.nik || '',
        nama_lengkap: d.nama_lengkap || '',
        jenis_kelamin: d.jenis_kelamin || '',
        tempat_lahir: d.tempat_lahir || '',
        tanggal_lahir: d.tanggal_lahir || '',
        status_keluarga: d.status_keluarga || 'Anak Kandung',
        anak_ke: d.anak_ke || '1',
        jumlah_saudara: d.jumlah_saudara || '1',
        tinggi_badan: d.tinggi_badan || '',
        hobi: d.hobi || '',
        agama: d.agama || '',
        pendidikan_sebelumnya: d.pendidikan_sebelumnya || 'SMP',
        email: d.email || '',
        no_hp: d.no_hp || '',
        no_kk: d.no_kk || '',
        alamat: d.alamat || '',
        nama_ayah: d.nama_ayah || '',
        pendidikan_ayah: d.pendidikan_ayah || '',
        pekerjaan_ayah: d.pekerjaan_ayah || '',
        penghasilan_ayah: d.penghasilan_ayah || '',
        hp_ayah: d.hp_ayah || '',
        nik_ayah: d.nik_ayah || '',
        ktp_ayah_url: ktpAyahUrl,
        nama_ibu: d.nama_ibu || '',
        pendidikan_ibu: d.pendidikan_ibu || '',
        pekerjaan_ibu: d.pekerjaan_ibu || '',
        penghasilan_ibu: d.penghasilan_ibu || '',
        hp_ibu: d.hp_ibu || '',
        nik_ibu: d.nik_ibu || '',
        ktp_ibu_url: ktpIbuUrl,
        nama_wali: d.nama_wali || '',
        pendidikan_wali: d.pendidikan_wali || '',
        pekerjaan_wali: d.pekerjaan_wali || '',
        penghasilan_wali: d.penghasilan_wali || '',
        hp_wali: d.hp_wali || '',
        nik_wali: d.nik_wali || '',
        ktp_wali_url: ktpWaliUrl,
        npsn_sekolah: d.npsn_sekolah || '',
        asal_sekolah: d.asal_sekolah || '',
        status_sekolah: d.status_sekolah || 'Negeri',
        tahun_lulus: d.tahun_lulus || '2025',
        jurusan_1: d.jurusan_1 || '',
        jurusan_2: d.jurusan_2 || '',
        punya_prestasi: d.punya_prestasi || 'Tidak',
        berkas_url: berkasUrl,
        pas_foto_url: pasFotoUrl,
        catatan_verifikator: '',
        status_dokumen_json: defaultDocs
      };

      const row = HEADERS_PENDAFTAR.map(h => record[h] || '');
      pendaftarSheet.appendRow(row);
      auditSheet.appendRow([nowIso, noReg, 'Sistem SPMB', 'Pendaftaran Baru', 'Pendaftaran online & unggah berkas oleh ' + record.nama_lengkap]);

      return jsonResponse({ ok: true, data: record });
    }

    if (action === 'verify') {
      const noReg = payload.no_registrasi;
      const statusBaru = payload.status_seleksi;
      const catatan = payload.catatan_verifikator || '';
      const statusDok = payload.status_dokumen_json ? JSON.stringify(payload.status_dokumen_json) : null;
      const aktor = payload.aktor || 'Panitia Verifikasi';

      const values = pendaftarSheet.getDataRange().getValues();
      const headers = values[0];
      const idxReg = headers.indexOf('no_registrasi');
      const idxStatus = headers.indexOf('status_seleksi');
      const idxNote = headers.indexOf('catatan_verifikator');
      const idxDocs = headers.indexOf('status_dokumen_json');

      for (let r = 1; r < values.length; r++) {
        if (String(values[r][idxReg]) === String(noReg)) {
          if (statusBaru) pendaftarSheet.getRange(r + 1, idxStatus + 1).setValue(statusBaru);
          pendaftarSheet.getRange(r + 1, idxNote + 1).setValue(catatan);
          if (statusDok) pendaftarSheet.getRange(r + 1, idxDocs + 1).setValue(statusDok);
          auditSheet.appendRow([nowIso, noReg, aktor, statusBaru || 'Update Berkas', catatan || 'Keputusan verifikasi diperbarui']);
          return jsonResponse({ ok: true, no_registrasi: noReg, status_seleksi: statusBaru });
        }
      }
      return jsonResponse({ ok: false, error: 'Nomor registrasi tidak ditemukan.' });
    }

    if (action === 'batch_approve') {
      const ids = payload.no_registrasi_list || [];
      const values = pendaftarSheet.getDataRange().getValues();
      const headers = values[0];
      const idxReg = headers.indexOf('no_registrasi');
      const idxStatus = headers.indexOf('status_seleksi');
      let updated = 0;

      for (let r = 1; r < values.length; r++) {
        if (ids.indexOf(String(values[r][idxReg])) !== -1) {
          pendaftarSheet.getRange(r + 1, idxStatus + 1).setValue('Lolos Berkas & Siap Ujian');
          auditSheet.appendRow([nowIso, values[r][idxReg], 'Panitia Verifikasi', 'Batch Approve', 'Lolos verifikasi massal']);
          updated++;
        }
      }
      return jsonResponse({ ok: true, updated: updated });
    }

    if (action === 'log_export') {
      eksporSheet.appendRow([
        nowIso,
        payload.nama_file || 'SPMB_Ekspor.csv',
        payload.format || 'CSV',
        payload.jumlah_baris || 0,
        payload.operator || 'Tata Usaha',
        payload.checksum || ('SHA-' + Math.random().toString(36).substring(2, 10).toUpperCase())
      ]);
      return jsonResponse({ ok: true });
    }

    return jsonResponse({ ok: false, error: 'Aksi tidak dikenali.' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}
