/*************************************************************
 * E-RAPOR SMP KRISTEN 1 YPK — BACKEND
 * Versi: Gerbang Keamanan (wajib sesi login di setiap permintaan)
 *
 * CATATAN PENTING:
 * File ini TIDAK berisi doGet() / include().
 * Biarkan file Anda yang berisi doGet() apa adanya.
 * Ganti isi file .gs yang berisi verifikasiLogin_ / generateRapor_
 * dengan seluruh isi file ini.
 *************************************************************/

const SPREADSHEET_ID = '1mbZa2YC7sbXaNvAN5XpYQMQrSfPMU-YVCWEXOqUyEk0';

const mapSheet = { 'Guru': 'DB_Guru', 'Siswa': 'DB_Siswa', 'Mapel': 'DB_Mapel', 'Ekskul': 'DB_Ekskul', 'TP': 'DB_TP', 'NilaiIntra': 'DB_Nilai_Intra', 'NilaiEkstra': 'DB_Nilai_Ekstra', 'Presensi': 'DB_Presensi', 'Catatan': 'DB_Catatan_Wali', 'Pengguna': 'DB_Users', 'NilaiSTS': 'DB_Nilai_STS', 'NilaiK9': 'DB_Nilai_K9', 'Maping': 'DB_Maping', 'Agenda': 'DB_Agenda' };

const urutanBulan = { 'Juli': 1, 'Agustus': 2, 'September': 3, 'Oktober': 4, 'November': 5, 'Desember': 6, 'Januari': 7, 'Februari': 8, 'Maret': 9, 'April': 10, 'Mei': 11, 'Juni': 12 };

/**
 * Kolom pembentuk identitas sebuah baris.
 * TP memakai kunci gabungan (ID TP + Mapel + Kelas) karena satu kode TP seperti
 * "8.1" wajar dipakai oleh banyak mata pelajaran.
 * Pengguna memakai (Email + Peran) supaya satu orang bisa punya beberapa peran
 * sekaligus, misalnya Wali Kelas yang juga Guru Mapel.
 */
const kunciGanda = { 'TP': [0, 1, 2], 'Pengguna': [0, 1], 'Maping': [1, 2] };

/**
 * Nama resmi dua kolom asesmen. Dulu bernama STS (Sumatif Tengah Semester) dan
 * SAS (Sumatif Akhir Semester); sekarang keduanya adalah asesmen akhir semester,
 * dipisah menurut semester ganjil dan genap.
 */
const LABEL_ASESMEN = {
  ganjil: { panjang: 'Asesmen Akhir Semester Ganjil', pendek: 'AAS Ganjil' },
  genap: { panjang: 'Asesmen Akhir Semester Genap', pendek: 'AAS Genap' }
};

const BOBOT_BAWAAN = { F: 30, S: 40, A: 30 };
const KKM_BAWAAN = 75;

/**
 * Menyamakan penulisan sebuah nilai sebelum dibandingkan.
 * Spasi ganda dirapikan, huruf besar/kecil diabaikan, dan angka berkoma
 * ("8,1") disamakan dengan angka bertitik ("8.1") — Google Sheets menampilkan
 * angka memakai koma pada locale Indonesia, padahal nilai aslinya bertitik,
 * sehingga baris yang sama bisa terlihat berbeda dan tombol Edit gagal.
 */
function _rapikan_(v) {
  if (v === null || v === undefined) return '';
  let s = v.toString().replace(/\s+/g, ' ').trim();
  if (/^-?\d+,\d+$/.test(s)) s = s.replace(',', '.');
  return s.toLowerCase();
}

function _identitas_(tipeForm, baris) {
  const kolom = kunciGanda[tipeForm] || [0];
  return kolom.map(i => _rapikan_(baris[i])).join('||');
}

/** Menyamakan identitas kiriman dari aplikasi dengan aturan yang sama. */
function _identitasKiriman_(nilai) {
  return nilai.toString().split('||').map(_rapikan_).join('||');
}

/**
 * Mencari nomor baris (indeks array, 0 = header) berdasarkan identitas.
 * Dicocokkan ke nilai tampilan DAN nilai asli, karena keduanya bisa berbeda
 * untuk sel berisi angka atau tanggal. kecuali = indeks yang dilewati,
 * dipakai saat memeriksa data kembar agar baris yang sedang diedit tidak
 * dianggap bentrok dengan dirinya sendiri.
 */
function _cariBaris_(tipeForm, sheet, identitas, kecuali) {
  const rg = sheet.getDataRange();
  const tampil = rg.getDisplayValues();
  const asli = rg.getValues();
  for (let i = 1; i < tampil.length; i++) {
    if (i === kecuali) continue;
    if (_identitas_(tipeForm, tampil[i]) === identitas) return i;
    if (_identitas_(tipeForm, asli[i]) === identitas) return i;
  }
  return -1;
}

/** Identitas dalam bentuk yang enak dibaca manusia untuk pesan di layar. */
function _labelIdentitas_(identitas) {
  return identitas.toString().split('||').filter(v => v !== '').join(' / ');
}

// ==========================================
// HELPER INTI (BARU) — kunci penulisan & commit data
// ==========================================
// ---- Spreadsheet di-cache per eksekusi: openById cukup sekali ----
let _ssMemo = null;
function _ss_() {
  if (!_ssMemo) _ssMemo = SpreadsheetApp.openById(SPREADSHEET_ID);
  return _ssMemo;
}

// ---- Cache lintas-eksekusi untuk data yang sering dibaca ----
const _CACHE_DETIK = 600;
const _BATAS_CACHE = 95000;   // batas aman 100 KB per kunci

function _cacheAmbil_(kunci) {
  try { const s = CacheService.getScriptCache().get(kunci); return s ? JSON.parse(s) : null; }
  catch (e) { return null; }
}
function _cacheSimpan_(kunci, obj) {
  try {
    const s = JSON.stringify(obj);
    if (s.length < _BATAS_CACHE) CacheService.getScriptCache().put(kunci, s, _CACHE_DETIK);
  } catch (e) { }
}
function _cacheBersih_() {
  try { CacheService.getScriptCache().removeAll(['versi_akses', 'drop', 'dash', 'hitung', 'tp', 'katrol', 'deskai', 'cfgai', 'siswa_VII', 'siswa_VIII', 'siswa_IX']); } catch (e) { }
}

/** Membaca hanya kolom yang dipakai, mulai baris 2. Jauh lebih ringan dari getDataRange(). */
function _baca_(namaSheet, jumlahKolom) {
  const sh = _ss_().getSheetByName(namaSheet);
  if (!sh) return [];
  const baris = sh.getLastRow();
  if (baris < 2) return [];
  return sh.getRange(2, 1, baris - 1, jumlahKolom).getValues();
}

/** Kunci gabungan yang konsisten untuk pencocokan baris. */
function _k_() {
  return Array.prototype.slice.call(arguments)
    .map(v => (v === null || v === undefined) ? '' : v.toString().trim()).join('_');
}

/** Daftar siswa per kelas, di-cache karena dipakai hampir semua form nilai. */
function _siswaKelas_(kelas) {
  const kunci = 'siswa_' + kelas;
  const dari = _cacheAmbil_(kunci);
  if (dari) return dari;
  const data = _baca_('DB_Siswa', 4);
  let hasil = [];
  for (let i = 0; i < data.length; i++) { if (data[i][3] === kelas) hasil.push({ nis: data[i][0], nama: data[i][2] }); }
  _cacheSimpan_(kunci, hasil);
  return hasil;
}

/** Mengubah nilai pengaturan menjadi angka; memakai nilai bawaan bila kosong/tidak valid. */
function _num_(v, bawaan) {
  if (v === '' || v === null || v === undefined) return bawaan;
  const n = Number(v);
  return isNaN(n) ? bawaan : n;
}

/**
 * Bungkus SEMUA proses tulis ke spreadsheet.
 * 1. LockService  -> mencegah dua guru menyimpan bersamaan lalu saling menimpa.
 * 2. SpreadsheetApp.flush() -> memaksa perubahan benar-benar tersimpan
 *    SEBELUM fungsi mengembalikan hasil, sehingga pembacaan berikutnya
 *    (refresh tabel/dropdown) pasti sudah dapat data terbaru.
 */
function _tulis_(fn) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (e) {
    throw new Error('Server sedang sibuk menyimpan data lain. Silakan coba lagi beberapa detik.');
  }
  try {
    const hasil = fn();
    SpreadsheetApp.flush();
    _cacheBersih_();          // data berubah -> cache dibuang supaya pembacaan berikutnya akurat
    return hasil;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Paket balasan standar setelah menyimpan / menghapus.
 * Dropdown & dashboard hanya ikut dikirim bila perubahannya memang mempengaruhi
 * keduanya — menyimpan data Pengguna tidak perlu menghitung ulang semuanya.
 */
function _paket_(tipeForm, pesan, emailInput) {
  const ubahDropdown = ['Guru', 'Siswa', 'Mapel', 'Ekskul', 'TP'].indexOf(tipeForm) !== -1;
  const ubahDashboard = ['Guru', 'Siswa', 'Mapel', 'Ekskul'].indexOf(tipeForm) !== -1;
  return {
    ok: true,
    pesan: pesan,
    tipe: tipeForm || null,
    tabel: tipeForm ? getModulData_(tipeForm, emailInput) : null,
    dropdown: ubahDropdown ? getAllDropdownData_() : null,
    dashboard: ubahDashboard ? getDashboardData_() : null
  };
}

/** Dipakai tombol Refresh manual, saat ganti halaman, dan auto-refresh. */
function getRefreshBundle_() {
  return { dashboard: getDashboardData_(), dropdown: getAllDropdownData_() };
}

// ==========================================
// HELPER GAMBAR (LOGO / TTD / STEMPEL)
// Konverter HTML -> PDF milik Apps Script TIDAK bisa mengambil gambar
// dari URL biasa (termasuk link Google Drive). Gambar harus disisipkan
// sebagai data:base64 supaya benar-benar ikut tercetak di PDF.
// ==========================================

/** Mengambil ID file dari berbagai bentuk link Google Drive. */
function _idDariUrlDrive_(url) {
  if (!url) return '';
  const s = url.toString().trim();
  let m = s.match(/\/file\/d\/([a-zA-Z0-9_-]{10,})/);      // .../file/d/ID/view
  if (m) return m[1];
  m = s.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);              // .../open?id=ID atau /uc?export=view&id=ID
  if (m) return m[1];
  m = s.match(/\/d\/([a-zA-Z0-9_-]{10,})/);                // .../d/ID/...
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{20,}$/.test(s)) return s;            // user hanya menempel ID-nya
  return '';
}

/** Mengubah link gambar menjadi data URI base64. Mengembalikan '' bila gagal. */
function _gambarBase64_(url) {
  if (!url || url.toString().trim() === '') return '';
  try {
    const id = _idDariUrlDrive_(url);
    let blob;
    if (id) blob = DriveApp.getFileById(id).getBlob();
    else blob = UrlFetchApp.fetch(url.toString().trim(), { muteHttpExceptions: true }).getBlob();

    const tipe = blob.getContentType() || '';
    if (tipe.indexOf('image/') !== 0) return '';
    return 'data:' + tipe + ';base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) {
    Logger.log('Gambar gagal dimuat (' + url + '): ' + e.message);
    return '';
  }
}

/** Dipakai tombol "Tes" di halaman Pengaturan untuk mengecek link gambar. */
function cekGambar_(url) {
  if (!url || url.toString().trim() === '') return { ok: false, pesan: 'Link masih kosong.' };
  const dataUri = _gambarBase64_(url);
  if (!dataUri) {
    return { ok: false, pesan: 'Gambar tidak terbaca. Pastikan: (1) link berasal dari Google Drive, (2) filenya gambar JPG/PNG (bukan PDF/Docs), (3) file dimiliki akun ini atau sudah dibagikan ke "Siapa saja yang memiliki link".' };
  }
  return { ok: true, pesan: 'Gambar berhasil dibaca.', dataUri: dataUri };
}

// ==========================================
// PENYIMPANAN ASET HASIL UPLOAD (LOGO / TTD / STEMPEL)
// Gambar disimpan langsung DI DALAM spreadsheet (sheet DB_Aset) sebagai
// base64 yang dipecah per bagian, karena satu sel Google Sheets maksimal
// 50.000 karakter. Cara ini tidak bergantung pada link/izin Google Drive,
// sehingga gambar dijamin terbaca saat rapor dicetak.
// ==========================================

const _UKURAN_BAGIAN = 40000;   // karakter per sel
const _KUNCI_ASET = ['LOGO', 'TTD_KEPSEK', 'STEMPEL', 'LATAR_LOGIN'];

const _SHEET_LATAR = 'DB_Latar';    // latar bisa sampai 5 MB, dipisah supaya logo dan cetak rapor tetap cepat
const _BARIS_PER_TULIS = 40;        // sekitar 1,6 MB sekali tulis

function _sheetAset_(nama) {
  const ss = _ss_();
  const n = nama || 'DB_Aset';
  let sh = ss.getSheetByName(n);
  if (!sh) {
    sh = ss.insertSheet(n);
    sh.appendRow(['Kunci', 'Urutan', 'Tipe', 'Nama File', 'Data']);
    sh.getRange('A:E').setNumberFormat('@');
    try { sh.hideSheet(); } catch (e) { }
  }
  return sh;
}

function _tulisUlangAset_(sh, semuaBaris) {
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 5).clearContent();
  for (let i = 0; i < semuaBaris.length; i += _BARIS_PER_TULIS) {
    const blok = semuaBaris.slice(i, i + _BARIS_PER_TULIS);
    sh.getRange(2 + i, 1, blok.length, 5).setNumberFormat('@').setValues(blok);
  }
}

/** Membuang satu jenis gambar dari DB_Aset tanpa menyentuh gambar lainnya. */
function _buangDariAset_(kunci) {
  const sh = _ss_().getSheetByName('DB_Aset');
  if (!sh || sh.getLastRow() < 2) return;
  const isi = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  const sisa = isi.filter(r => r[0].toString() !== kunci && r[0].toString() !== '');
  if (sisa.length !== isi.length) _tulisUlangAset_(sh, sisa);
}

/**
 * Menyimpan gambar hasil upload.
 * kunci   : 'LOGO' | 'TTD_KEPSEK' | 'STEMPEL'
 * dataUri : hasil FileReader di browser, contoh 'data:image/png;base64,iVBOR...'
 */
function simpanAset_(kunci, dataUri, namaFile) {
  if (_KUNCI_ASET.indexOf(kunci) === -1) throw new Error('Jenis gambar tidak dikenal.');
  if (!dataUri || dataUri.toString().indexOf('data:image/') !== 0) throw new Error('File yang diunggah harus berupa gambar (JPG atau PNG).');

  const tipe = dataUri.substring(5, dataUri.indexOf(';'));
  const b64 = dataUri.substring(dataUri.indexOf(',') + 1);
  // GIF latar dikirim utuh supaya tetap bergerak, jadi batasnya lebih longgar (5 MB)
  const gifLatar = kunci === 'LATAR_LOGIN' && tipe === 'image/gif';
  if (b64.length > (gifLatar ? 7000000 : 1500000)) {
    throw new Error('Ukuran gambar terlalu besar. Gunakan gambar yang lebih kecil (di bawah ' + (gifLatar ? '5' : '1') + ' MB).');
  }

  return _tulis_(function () {
    const latar = kunci === 'LATAR_LOGIN';
    const sh = _sheetAset_(latar ? _SHEET_LATAR : 'DB_Aset');
    const isi = !latar && sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues() : [];
    const lain = isi.filter(r => r[0].toString() !== kunci && r[0].toString() !== '');

    let baru = []; let urut = 1;
    for (let i = 0; i < b64.length; i += _UKURAN_BAGIAN) {
      // Awalan 'B' mencegah Google Sheets menganggap potongan base64 yang
      // diawali tanda '+' atau '=' sebagai rumus.
      baru.push([kunci, urut++, tipe, namaFile || '', 'B' + b64.substr(i, _UKURAN_BAGIAN)]);
    }
    _tulisUlangAset_(sh, lain.concat(baru));
    if (latar) _buangDariAset_(kunci);          // sisa simpanan versi lama
    return { ok: true, pesan: 'Gambar berhasil diunggah dan tersimpan.', kunci: kunci };
  });
}

function hapusAset_(kunci) {
  if (_KUNCI_ASET.indexOf(kunci) === -1) throw new Error('Jenis gambar tidak dikenal.');
  return _tulis_(function () {
    _buangDariAset_(kunci);
    const latar = kunci === 'LATAR_LOGIN' ? _ss_().getSheetByName(_SHEET_LATAR) : null;
    if (latar) _tulisUlangAset_(latar, []);
    return { ok: true, pesan: 'Gambar berhasil dihapus.', kunci: kunci };
  });
}

/** Menggabungkan kembali potongan base64 menjadi satu data URI siap pakai. */
function ambilAsetDataUri_(kunci, namaSheet) {
  try {
    const sh = _ss_().getSheetByName(namaSheet || 'DB_Aset');
    if (!sh || sh.getLastRow() < 2) return '';
    const isi = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
    const bagian = isi.filter(r => r[0].toString() === kunci).sort((a, b) => Number(a[1]) - Number(b[1]));
    if (bagian.length === 0) return '';
    const tipe = bagian[0][2] || 'image/png';
    return 'data:' + tipe + ';base64,' + bagian.map(r => r[4].toString().substring(1)).join('');
  } catch (e) {
    Logger.log('Aset ' + kunci + ' gagal dibaca: ' + e.message);
    return '';
  }
}

/** Dipakai halaman Pengaturan untuk menampilkan pratinjau gambar tersimpan. */
function getAsetSemua_() {
  return { LOGO: ambilAsetDataUri_('LOGO'), TTD_KEPSEK: ambilAsetDataUri_('TTD_KEPSEK'),
           STEMPEL: ambilAsetDataUri_('STEMPEL') };
}

/** Gambar latar halaman masuk, diminta terpisah supaya formulir masuk tampil lebih dulu. */
function getLatarLogin() {
  return ambilAsetDataUri_('LATAR_LOGIN', _SHEET_LATAR) || ambilAsetDataUri_('LATAR_LOGIN') || '';
}

// ==========================================
// LOGIN & DROPDOWN
// ==========================================
/** Memecah isi kolom relasi menjadi daftar. Pemisah: koma, titik koma, atau baris baru. */
function _pisahRelasi_(v) {
  if (v === null || v === undefined) return [];
  return v.toString().split(/[,;\n]/).map(s => s.trim()).filter(s => s !== '');
}

/**
 * Satu email boleh muncul di beberapa baris DB_Users (beberapa peran), dan satu
 * baris boleh berisi beberapa relasi sekaligus, contoh: "Informatika, Prakarya".
 * Semuanya digabung jadi satu profil akses.
 */
function verifikasiLogin_(emailInput) {
  const email = emailInput.toString().toLowerCase().trim();
  const data = _baca_('DB_Users', 4);

  let akses = []; let nama = '';
  for (let i = 0; i < data.length; i++) {
    if (data[i][0].toString().toLowerCase().trim() !== email) continue;
    if (!nama) nama = data[i][2];
    const peran = data[i][1].toString().trim();
    const relasi = _pisahRelasi_(data[i][3]);
    const sudahAda = akses.filter(a => a.role === peran)[0];
    if (sudahAda) relasi.forEach(r => { if (sudahAda.relasi.indexOf(r) === -1) sudahAda.relasi.push(r); });
    else akses.push({ role: peran, relasi: relasi });
  }
  if (akses.length === 0) return null;

  let relasiPerPeran = {};
  akses.forEach(a => relasiPerPeran[a.role] = a.relasi);

  // Orang tua bisa punya lebih dari satu anak
  let anak = [];
  const daftarNis = relasiPerPeran['Orang Tua'] || [];
  if (daftarNis.length > 0) {
    const siswa = _baca_('DB_Siswa', 4);
    daftarNis.forEach(nis => {
      for (let i = 0; i < siswa.length; i++) {
        if (siswa[i][0].toString().trim() === nis.toString().trim()) {
          anak.push({ nis: siswa[i][0], nama: siswa[i][2], kelas: siswa[i][3] });
          break;
        }
      }
    });
  }

  return {
    nama: nama || emailInput,
    email: emailInput,
    roles: akses.map(a => a.role),
    relasi: relasiPerPeran,
    anak: anak,
    role: akses[0].role,                                                  // kompatibilitas versi lama
    relasiUtama: akses[0].relasi.length > 0 ? akses[0].relasi[0] : 'ALL'
  };
}

function getAllDropdownData_() {
  const dari = _cacheAmbil_('drop');
  if (dari) return dari;

  const mapelData = _baca_('DB_Mapel', 2);
  const ekskulData = _baca_('DB_Ekskul', 2);
  const guruData = _baca_('DB_Guru', 2);
  const siswaData = _baca_('DB_Siswa', 4);
  const tpData = _baca_('DB_TP', 4);

  const mapels = mapelData.map(r => r[1]).filter(v => v !== '');
  const ekskuls = ekskulData.map(r => r[1]).filter(v => v !== '');
  const gurus = guruData.map(r => r[1]).filter(v => v !== '');
  const tps = tpData.filter(r => r[0] !== '').map(r => ({ id: r[0], mapel: r[1], kelas: r[2], deskripsi: r[3] }));
  const siswas = siswaData.filter(r => r[0] !== '').map(r => ({ nis: r[0], nama: r[2], kelas: r[3] }));
  const unikKelas = [...new Set(siswas.map(s => s.kelas).filter(k => k))];

  const hasil = { mapels: mapels, ekskuls: ekskuls, gurus: gurus, siswas: siswas, kelas: unikKelas, tps: tps, waktu: new Date().getTime() };
  _cacheSimpan_('drop', hasil);
  return hasil;
}

// ==========================================
// CRUD UNIVERSAL
// ==========================================
/**
 * tipeForm 'TP' disaring menurut hak akses: Guru Mapel hanya menerima TP
 * milik mata pelajarannya sendiri, Admin menerima seluruhnya.
 */
function getModulData_(tipeForm, emailInput) {
  if (HEADER_TAMBAHAN[mapSheet[tipeForm]]) _sheetTambahan_(mapSheet[tipeForm]);
  const sheet = _ss_().getSheetByName(mapSheet[tipeForm]);
  if (!sheet) return [];
  const data = sheet.getDataRange().getDisplayValues();
  if (tipeForm !== 'TP' || !emailInput || data.length < 2) return data;
  const milik = _mapelMilik_(emailInput);
  if (milik === 'SEMUA' || !milik || milik.length === 0) return data;
  const boleh = milik.map(_rapikan_);
  return [data[0]].concat(data.slice(1).filter(r => boleh.indexOf(_rapikan_(r[1])) !== -1));
}

function deleteModulData_(tipeForm, idValue, emailInput) {
  if (tipeForm === 'TP' && emailInput) {
    const mapelBaris = idValue.toString().split('||')[1];
    if (mapelBaris) _wajibBolehMapel_(emailInput, mapelBaris);
  }
  const pesan = _tulis_(function () {
    const sheet = _ss_().getSheetByName(mapSheet[tipeForm]);
    if (!sheet) throw new Error('Sheet tidak ditemukan.');
    const target = _identitasKiriman_(idValue);
    const baris = _cariBaris_(tipeForm, sheet, target);
    if (baris === -1) throw new Error('Data "' + _labelIdentitas_(idValue) + '" tidak ditemukan. Tekan "Muat ulang" lalu coba lagi.');
    sheet.deleteRow(baris + 1);
    return 'Data berhasil dihapus.';
  });
  return _paket_(tipeForm, pesan, emailInput);
}

function handleUpdateOrAppend_(tipeForm, idColIndex, oldId, newRowArray) {
  const sheet = _ss_().getSheetByName(mapSheet[tipeForm]);
  if (!sheet) throw new Error('Sheet ' + mapSheet[tipeForm] + ' tidak ditemukan.');
  const idBaru = _identitas_(tipeForm, newRowArray);

  // Baris yang sedang diedit dicari lebih dulu. Kalau tombol Edit ditekan tapi
  // barisnya tidak ketemu, JANGAN diam-diam menambah baris baru atau mengeluh
  // "sudah terdaftar" — itu yang dulu membuat Edit TP seperti menolak sendiri.
  let barisEdit = -1;
  if (oldId) {
    barisEdit = _cariBaris_(tipeForm, sheet, _identitasKiriman_(oldId));
    if (barisEdit === -1) {
      throw new Error('Data yang Anda edit sudah tidak ada (mungkin diubah atau dihapus pengguna lain). Tekan "Muat ulang" lalu ulangi.');
    }
  }

  // Cegah data kembar — baris yang sedang diedit dikecualikan, supaya
  // mengubah deskripsi saja (ID, mapel, kelas tetap) tidak dianggap bentrok.
  const bentrok = _cariBaris_(tipeForm, sheet, idBaru, barisEdit);
  if (bentrok !== -1) {
    if (tipeForm === 'TP') {
      throw new Error('TP "' + newRowArray[0] + '" untuk mapel ' + newRowArray[1] + ' kelas ' + newRowArray[2] + ' sudah terdaftar. Gunakan tombol Edit pada baris tersebut.');
    }
    throw new Error('ID "' + newRowArray[idColIndex] + '" sudah terdaftar. Gunakan tombol Edit untuk mengubah data tersebut.');
  }

  if (barisEdit !== -1) {
    sheet.getRange(barisEdit + 1, 1, 1, newRowArray.length).setValues([newRowArray]);
    return 'Data berhasil diperbarui.';
  }
  sheet.appendRow(newRowArray);
  return 'Data baru berhasil disimpan.';
}

function simpanDataGuru_(data) {
  const pesan = _tulis_(() => handleUpdateOrAppend_('Guru', 0, data._old_id, [data.id_guru, data.nama_guru, data.tipe_guru, data.nip, data.no_hp, data.url_ttd]));
  return _paket_('Guru', pesan);
}
function simpanDataSiswa_(data) {
  const pesan = _tulis_(() => handleUpdateOrAppend_('Siswa', 0, data._old_id, [data.nis, data.nisn, data.nama_siswa, data.kelas, data.wali_kelas, data.email_ortu]));
  return _paket_('Siswa', pesan);
}
function simpanDataMapel_(data) {
  const pesan = _tulis_(() => handleUpdateOrAppend_('Mapel', 0, data._old_id, [data.id_mapel, data.nama_mapel, data.kelompok, data.kkm]));
  return _paket_('Mapel', pesan);
}
function simpanDataEkskul_(data) {
  const pesan = _tulis_(() => handleUpdateOrAppend_('Ekskul', 0, data._old_id, [data.id_ekskul, data.nama_ekskul, data.id_pembina]));
  return _paket_('Ekskul', pesan);
}
function simpanDataTP_(data) {
  // Guru mapel hanya boleh menyentuh TP mata pelajarannya sendiri
  if (data._email) {
    _wajibBolehMapel_(data._email, data.nama_mapel);
    if (data._old_id) {
      const mapelLama = data._old_id.toString().split('||')[1];
      if (mapelLama) _wajibBolehMapel_(data._email, mapelLama);
    }
  }
  const pesan = _tulis_(() => handleUpdateOrAppend_('TP', 0, data._old_id, [data.id_tp, data.nama_mapel, data.kelas, data.deskripsi_tp]));
  return _paket_('TP', pesan, data._email);
}
function simpanDataPengguna_(data) {
  const pesan = _tulis_(() => handleUpdateOrAppend_('Pengguna', 0, data._old_id, [data.email, data.role, data.nama_lengkap, data.id_relasi]));
  return _paket_('Pengguna', pesan);
}

/**
 * Mengambil seluruh peran milik satu email, untuk mengisi form saat tombol Edit ditekan.
 * Satu orang bisa punya beberapa baris di DB_Users — semuanya dikembalikan sekaligus.
 */
function getPenggunaDetail_(email) {
  const cari = email.toString().toLowerCase().trim();
  const data = _baca_('DB_Users', 4);
  let nama = ''; let peran = [];
  for (let i = 0; i < data.length; i++) {
    if (data[i][0].toString().toLowerCase().trim() !== cari) continue;
    if (!nama) nama = data[i][2];
    const p = data[i][1].toString().trim();
    const sudah = peran.filter(x => x.role === p)[0];
    const relasi = _pisahRelasi_(data[i][3]);
    if (sudah) relasi.forEach(r => { if (sudah.relasi.indexOf(r) === -1) sudah.relasi.push(r); });
    else peran.push({ role: p, relasi: relasi });
  }
  return { email: email, nama_lengkap: nama, peran: peran };
}

/**
 * Menyimpan SATU orang dengan SEMUA perannya sekaligus.
 * Baris lama milik email tersebut dibuang lalu ditulis ulang, sehingga peran yang
 * tidak lagi dicentang ikut terhapus dalam satu langkah.
 * payload: { email, nama_lengkap, peran: [{ role, relasi }] }
 */
function simpanPenggunaPeran_(payload) {
  const email = (payload.email || '').toString().trim();
  const nama = (payload.nama_lengkap || '').toString().trim();
  const daftar = payload.peran || [];
  if (!email) throw new Error('Email wajib diisi.');
  if (!nama) throw new Error('Nama lengkap wajib diisi.');
  if (daftar.length === 0) throw new Error('Pilih minimal satu peran.');

  // Tolak peran kembar dalam satu pengiriman
  let terlihat = {};
  for (let i = 0; i < daftar.length; i++) {
    const r = (daftar[i].role || '').toString().trim();
    if (!r) throw new Error('Ada peran yang kosong.');
    if (terlihat[r]) throw new Error('Peran "' + r + '" terpilih lebih dari sekali.');
    terlihat[r] = true;
  }

  const pesan = _tulis_(function () {
    const sheet = _ss_().getSheetByName('DB_Users');
    const barisAkhir = sheet.getLastRow();
    const values = barisAkhir > 1 ? sheet.getRange(2, 1, barisAkhir - 1, 4).getValues() : [];
    const cari = email.toLowerCase();

    // Simpan baris milik orang lain apa adanya, buang semua baris milik email ini
    const lain = values.filter(r => r[0].toString().toLowerCase().trim() !== cari && r[0].toString().trim() !== '');
    const jumlahLama = values.length - lain.length;

    const baru = daftar.map(x => [email, x.role.toString().trim(), nama,
      (x.role.toString().trim() === 'Admin') ? 'ALL' : (x.relasi || []).join(', ')]);

    // Diurutkan per email supaya peran milik satu orang selalu berkelompok di tabel
    const gabung = lain.concat(baru).sort(function (a, b) {
      const ea = a[0].toString().toLowerCase(), eb = b[0].toString().toLowerCase();
      if (ea !== eb) return ea < eb ? -1 : 1;
      return a[1].toString() < b[1].toString() ? -1 : 1;
    });
    if (barisAkhir > 1) sheet.getRange(2, 1, barisAkhir - 1, 4).clearContent();
    if (gabung.length > 0) sheet.getRange(2, 1, gabung.length, 4).setValues(gabung);

    return jumlahLama > 0
      ? 'Pengguna diperbarui: ' + daftar.length + ' peran tersimpan (sebelumnya ' + jumlahLama + ').'
      : 'Pengguna baru disimpan dengan ' + daftar.length + ' peran.';
  });
  return _paket_('Pengguna', pesan);
}

/** Menghapus seluruh peran milik satu email sekaligus. */
function hapusPenggunaSemuaPeran_(email) {
  const cari = email.toString().toLowerCase().trim();
  const pesan = _tulis_(function () {
    const sheet = _ss_().getSheetByName('DB_Users');
    const barisAkhir = sheet.getLastRow();
    if (barisAkhir < 2) throw new Error('Belum ada data pengguna.');
    const values = sheet.getRange(2, 1, barisAkhir - 1, 4).getValues();
    const lain = values.filter(r => r[0].toString().toLowerCase().trim() !== cari && r[0].toString().trim() !== '');
    const dibuang = values.filter(r => r[0].toString().trim() !== '').length - lain.length;
    if (dibuang === 0) throw new Error('Pengguna "' + email + '" tidak ditemukan.');
    sheet.getRange(2, 1, barisAkhir - 1, 4).clearContent();
    if (lain.length > 0) sheet.getRange(2, 1, lain.length, 4).setValues(lain);
    return dibuang + ' peran milik ' + email + ' dihapus.';
  });
  return _paket_('Pengguna', pesan);
}

/**
 * Menyimpan banyak pengguna sekaligus (tempel dari Excel).
 * Baris dicocokkan dengan Email + Peran; yang sudah ada diperbarui, sisanya ditambahkan.
 */
function simpanPenggunaMassal_(dataArray) {
  if (!dataArray || dataArray.length === 0) throw new Error('Tidak ada baris yang bisa disimpan.');

  const pesan = _tulis_(function () {
    const sheet = _ss_().getSheetByName('DB_Users');
    const barisAkhir = sheet.getLastRow();
    const values = barisAkhir > 1 ? sheet.getRange(2, 1, barisAkhir - 1, 4).getValues() : [];

    let peta = {};
    for (let i = 0; i < values.length; i++) peta[_k_(values[i][0], values[i][1]).toLowerCase()] = i;

    let barisBaru = []; let ubah = 0; let idxMin = -1, idxMaks = -1;
    dataArray.forEach(r => {
      const email = (r.email || '').toString().trim();
      const peran = (r.role || '').toString().trim();
      if (!email || !peran) return;
      const key = _k_(email, peran).toLowerCase();
      const idx = peta[key];
      if (idx !== undefined) {
        values[idx][2] = r.nama_lengkap; values[idx][3] = r.id_relasi;
        if (idxMin === -1 || idx < idxMin) idxMin = idx;
        if (idx > idxMaks) idxMaks = idx;
        ubah++;
      } else {
        barisBaru.push([email, peran, r.nama_lengkap, r.id_relasi]);
        peta[key] = -1;   // cegah baris kembar di dalam satu tempelan
      }
    });

    if (idxMin !== -1) {
      const blok = values.slice(idxMin, idxMaks + 1).map(x => [x[2], x[3]]);
      sheet.getRange(2 + idxMin, 3, blok.length, 2).setValues(blok);
    }
    if (barisBaru.length > 0) sheet.getRange(barisAkhir + 1, 1, barisBaru.length, 4).setValues(barisBaru);
    return ubah + ' pengguna diperbarui, ' + barisBaru.length + ' ditambahkan.';
  });
  return _paket_('Pengguna', pesan);
}

// ==========================================
// LOG AKTIVITAS (siapa mengubah apa, kapan)
// ==========================================
function _sheetLog_() {
  const ss = _ss_();
  let sh = ss.getSheetByName('DB_Log');
  if (!sh) { sh = ss.insertSheet('DB_Log'); sh.appendRow(['Waktu', 'Email', 'Peran', 'Aksi', 'Keterangan']); }
  return sh;
}

/** Dipanggil aplikasi setelah penyimpanan berhasil. Sengaja tanpa kunci supaya ringan. */
function catatAktivitas_(email, peran, aksi, keterangan) {
  try {
    const sh = _sheetLog_();
    sh.appendRow([new Date(), email || '-', peran || '-', aksi || '-', keterangan || '']);
    const n = sh.getLastRow();
    if (n > 5000) sh.deleteRows(2, n - 3000);   // pangkas riwayat lama
  } catch (e) { Logger.log('Log gagal: ' + e.message); }
  return true;
}

function getLogAktivitas_(batas) {
  const sh = _ss_().getSheetByName('DB_Log');
  if (!sh || sh.getLastRow() < 2) return [];
  const total = sh.getLastRow() - 1;
  const ambil = Math.min(total, batas || 200);
  return sh.getRange(total - ambil + 2, 1, ambil, 5).getDisplayValues().reverse();
}


// =====================================================================
// MESIN HITUNG NILAI
// ---------------------------------------------------------------------
// Satu-satunya tempat nilai diolah, dipakai bersama oleh halaman Rekap
// dan mesin cetak PDF supaya angkanya tidak pernah berbeda di dua tempat.
//
// Katrol bersifat TIDAK MERUSAK: nilai asli di spreadsheet tidak diubah.
// Batas bawah diterapkan saat menghitung, jadi mematikan katrol langsung
// mengembalikan nilai apa adanya.
// =====================================================================

function _angka_(v) {
  if (v === '' || v === null || v === undefined) return null;
  const n = Number(v);
  return isNaN(n) ? null : n;
}

function _bulat_(n) { return n === null ? null : Math.round(n * 100) / 100; }

/** Peta KKM tiap mata pelajaran, dipakai katrol mode KKM. */
function _petaKkm_() {
  const d = _baca_('DB_Mapel', 4);
  let peta = {};
  for (let i = 0; i < d.length; i++) {
    const nama = d[i][1];
    if (nama !== '') peta[_rapikan_(nama)] = _angka_(d[i][3]);
  }
  return peta;
}

/** Peta deskripsi TP, untuk menyusun deskripsi rapor otomatis. */
function _petaTP_() {
  const dari = _cacheAmbil_('tp');
  if (dari) return dari;
  const d = _baca_('DB_TP', 4);
  let peta = {};
  for (let i = 0; i < d.length; i++) {
    if (d[i][0] === '') continue;
    const id = _rapikan_(d[i][0]), mapel = _rapikan_(d[i][1]), kelas = _rapikan_(d[i][2]);
    peta[id + '||' + mapel + '||' + kelas] = d[i][3];
    if (!peta[id + '||' + mapel]) peta[id + '||' + mapel] = d[i][3];
  }
  _cacheSimpan_('tp', peta);
  return peta;
}

/**
 * Menaikkan nilai yang berada di bawah batas bawah.
 * mode MATI  : nilai apa adanya
 * mode KKM   : batas bawah = KKM mata pelajaran tersebut
 * mode ANGKA : batas bawah = angka tetap yang diatur admin
 */
function _katrol_(nilai, aturan, kkm) {
  const n = _angka_(nilai);
  if (n === null) return null;
  if (!aturan || aturan.mode === 'MATI') return n;
  let batas;
  if (aturan.mode === 'KKM') { batas = _angka_(kkm); if (batas === null) batas = KKM_BAWAAN; }
  else { batas = _angka_(aturan.nilai); if (batas === null) batas = 0; }
  return n < batas ? batas : n;
}

function _rata_(arr) {
  const v = arr.filter(x => x !== null && x !== undefined);
  if (v.length === 0) return null;
  return v.reduce((a, b) => a + b, 0) / v.length;
}

/**
 * Nilai akhir berbobot. Komponen yang kosong dilewati dan bobotnya dibagi
 * ulang ke komponen yang terisi, sehingga siswa yang belum ikut asesmen
 * tidak otomatis jatuh nilainya.
 */
function _nilaiAkhir_(rataF, rataS, asesmen, bobot) {
  let pakai = [];
  if (rataF !== null) pakai.push([rataF, bobot.F]);
  if (rataS !== null) pakai.push([rataS, bobot.S]);
  if (asesmen !== null) pakai.push([asesmen, bobot.A]);
  const totalBobot = pakai.reduce((a, x) => a + x[1], 0);
  if (pakai.length === 0 || totalBobot <= 0) return null;
  return pakai.reduce((a, x) => a + x[0] * x[1], 0) / totalBobot;
}

/** Predikat dihitung relatif terhadap KKM mata pelajaran, bukan angka mati. */
function _predikat_(na, kkm) {
  if (na === null) return { kode: '-', label: '-' };
  let k = _angka_(kkm); if (k === null) k = KKM_BAWAAN;
  if (na >= k + 15) return { kode: 'A', label: 'Sangat Baik' };
  if (na >= k + 5) return { kode: 'B', label: 'Baik' };
  if (na >= k) return { kode: 'C', label: 'Cukup' };
  return { kode: 'D', label: 'Perlu Bimbingan' };
}

/** Merapikan kalimat TP agar enak disambung ke dalam deskripsi rapor. */
function _kalimatTP_(teks) {
  let x = (teks || '').toString().replace(/\s+/g, ' ').trim().replace(/\.+$/, '');
  x = x.replace(/^peserta\s+didik\s+(mampu\s+|dapat\s+)?/i, '');
  // Teks TP ditampilkan utuh, tidak dipotong, supaya deskripsi rapor lengkap.
  return x ? x.charAt(0).toLowerCase() + x.slice(1) : '';
}

/**
 * Mencari deskripsi sebuah TP di DB_TP.
 * Dicoba berurutan: id persis (dengan kelas, lalu tanpa kelas), id setelah
 * titik di ujung dibuang, lalu sub-TP di bawahnya (7.1 -> 7.1.1), lalu TP
 * induknya (7.1.2 -> 7.1). Dengan begitu nomor TP yang belum didaftarkan di
 * menu Tujuan Pembelajaran tetap menghasilkan kalimat yang berarti.
 */
function _teksTP_(petaTP, id, mapel, kelas) {
  const m = _rapikan_(mapel), k = _rapikan_(kelas);
  const pokok = _rapikan_(id).replace(/\.+$/, '');
  const ambil = x => petaTP[x + '||' + m + '||' + k] || petaTP[x + '||' + m] || '';

  let t = ambil(_rapikan_(id)) || ambil(pokok);
  if (t) return t;

  // Sub-TP di bawahnya, diambil yang nomornya paling kecil
  let anak = [];
  for (const kunci in petaTP) {
    const bagian = kunci.split('||');
    if (bagian[1] !== m) continue;
    if (bagian[0].indexOf(pokok + '.') !== 0) continue;
    anak.push(bagian[0]);
  }
  if (anak.length) { anak.sort(); t = ambil(anak[0]); if (t) return t; }

  // TP induknya
  let induk = pokok;
  while (induk.lastIndexOf('.') > 0) {
    induk = induk.substring(0, induk.lastIndexOf('.'));
    t = ambil(induk);
    if (t) return t;
  }
  return '';
}

/**
 * Deskripsi rapor otomatis: menyebut TP dengan capaian tertinggi dan terendah.
 * Kalau hanya ada satu TP, cukup kalimat penguasaan saja.
 */
function _deskripsiOtomatis_(tpsTerhitung, namaMapel, kelas, petaTP) {
  let daftar = [];
  for (const id in tpsTerhitung) {
    const t = tpsTerhitung[id];
    const nilai = t.sum !== null ? t.sum : _rata_([t.f1, t.f2, t.f3]);
    if (nilai === null) continue;
    const teks = _teksTP_(petaTP, id, namaMapel, kelas);
    daftar.push({ id: id, nilai: nilai, teks: _kalimatTP_(teks) || ('tujuan pembelajaran ' + id) });
  }
  if (daftar.length === 0) return '';
  daftar.sort((a, b) => b.nilai - a.nilai);
  const atas = daftar[0], bawah = daftar[daftar.length - 1];
  let s = 'Menunjukkan penguasaan yang baik pada ' + atas.teks + '.';
  if (daftar.length > 1 && bawah.id !== atas.id) s += ' Perlu peningkatan pada ' + bawah.teks + '.';
  return s;
}

/**
 * Mengolah satu mata pelajaran untuk satu siswa.
 * mentah: { tps: { idTp: {f1,f2,f3,sum} }, ag, an }
 * Mengembalikan nilai mentah dan nilai setelah katrol berdampingan, supaya
 * guru bisa melihat keduanya di halaman Rekap.
 */
function _hitungMapel_(mentah, namaMapel, kelas, semester, cfgGlobal, petaKkm, petaTP, petaKatrol, nis) {
  // Aturan mapel (dibuat guru) menimpa pengaturan umum Admin, hanya untuk mapel ini
  const cfg = _cfgUntuk_(cfgGlobal, petaKatrol || {}, namaMapel, kelas, nis);
  const kkm = petaKkm[_rapikan_(namaMapel)] !== undefined && petaKkm[_rapikan_(namaMapel)] !== null
    ? petaKkm[_rapikan_(namaMapel)] : cfg.kkmDefault;

  let tps = {}, semuaF = [], semuaS = [], adaKatrol = false, asal = { dariAI: false };
  for (const id in mentah.tps) {
    const t = mentah.tps[id];
    const f = [_katrol_(t.f1, cfg.katrol.F, kkm), _katrol_(t.f2, cfg.katrol.F, kkm), _katrol_(t.f3, cfg.katrol.F, kkm)];
    const sum = _katrol_(t.sum, cfg.katrol.S, kkm);
    if (!adaKatrol) {
      adaKatrol = [t.f1, t.f2, t.f3].some((v, i) => _angka_(v) !== null && _angka_(v) !== f[i]) ||
        (_angka_(t.sum) !== null && _angka_(t.sum) !== sum);
    }
    tps[id] = { f1: f[0], f2: f[1], f3: f[2], sum: sum, mentah: { f1: _angka_(t.f1), f2: _angka_(t.f2), f3: _angka_(t.f3), sum: _angka_(t.sum) } };
    f.forEach(x => { if (x !== null) semuaF.push(x); });
    if (sum !== null) semuaS.push(sum);
  }

  const ag = _katrol_(mentah.ag, cfg.katrol.AG, kkm);
  const an = _katrol_(mentah.an, cfg.katrol.AN, kkm);
  const asesmen = (semester === 'Genap') ? an : ag;
  if (!adaKatrol) {
    adaKatrol = (_angka_(mentah.ag) !== null && _angka_(mentah.ag) !== ag) || (_angka_(mentah.an) !== null && _angka_(mentah.an) !== an);
  }

  const rataF = _rata_(semuaF), rataS = _rata_(semuaS);
  const na = _nilaiAkhir_(rataF, rataS, asesmen, cfg.bobot);
  const p = _predikat_(na, kkm);

  const hasil = {
    mapel: namaMapel, kkm: kkm, tps: tps,
    rataF: _bulat_(rataF), rataS: _bulat_(rataS),
    ag: ag, an: an, asesmen: asesmen,
    agMentah: _angka_(mentah.ag), anMentah: _angka_(mentah.an),
    na: _bulat_(na), naBulat: na === null ? null : Math.round(na),
    bobot: cfg.bobot, aturanMapel: !!cfg.dariMapel,
    predikat: p.kode, predikatLabel: p.label,
    tuntas: na === null ? null : na >= kkm,
    adaKatrol: adaKatrol,
    deskripsi: cfg.deskripsiOtomatis ? _deskripsiUntuk_((asal.tps = tps, asal.kkm = kkm, asal), namaMapel, kelas, petaTP) : ''
  };
  hasil.deskripsiDariAI = !!asal.dariAI;      // supaya layar bisa menandai asal deskripsi
  return hasil;
}


// =====================================================================
// KATROL & RUMUS PER MATA PELAJARAN (DIATUR GURU)
// ---------------------------------------------------------------------
// Admin menetapkan aturan umum sekolah di halaman Pengaturan. Guru mapel
// boleh membuat aturan sendiri untuk mata pelajarannya: bobot rumus dan
// katrol, serta memilih berlaku untuk semua siswa atau siswa tertentu saja.
//
// Aturan mapel hanya mengikat mapel itu. Mapel lain dan pengaturan Admin
// tidak ikut berubah.
// =====================================================================

function _sheetKatrol_() {
  const ss = _ss_();
  let sh = ss.getSheetByName('DB_Katrol');
  if (!sh) {
    sh = ss.insertSheet('DB_Katrol');
    sh.appendRow(['Mapel', 'Kelas', 'Bobot F', 'Bobot S', 'Bobot A',
      'Katrol F Mode', 'Katrol F Nilai', 'Katrol S Mode', 'Katrol S Nilai',
      'Katrol AG Mode', 'Katrol AG Nilai', 'Katrol AN Mode', 'Katrol AN Nilai',
      'Lingkup', 'Daftar NIS', 'Diatur Oleh', 'Waktu']);
    sh.getRange(1, 1, 1, 17).setFontWeight('bold');
  }
  return sh;
}

function _kunciKatrol_(mapel, kelas) {
  const k = _rapikan_(kelas);
  return _rapikan_(mapel) + '||' + (k === '' || k === 'semua' ? 'semua' : k);
}

/** Semua aturan mapel, dibaca sekali lalu di-cache. */
function _petaKatrol_() {
  const dari = _cacheAmbil_('katrol');
  if (dari) return dari;
  const sh = _ss_().getSheetByName('DB_Katrol');
  let peta = {};
  if (sh && sh.getLastRow() > 1) {
    const d = sh.getRange(2, 1, sh.getLastRow() - 1, 17).getValues();
    for (let i = 0; i < d.length; i++) {
      if (d[i][0] === '') continue;
      peta[_kunciKatrol_(d[i][0], d[i][1])] = {
        mapel: d[i][0], kelas: d[i][1] || 'SEMUA',
        bobot: { F: _num_(d[i][2], BOBOT_BAWAAN.F), S: _num_(d[i][3], BOBOT_BAWAAN.S), A: _num_(d[i][4], BOBOT_BAWAAN.A) },
        katrol: {
          F: { mode: _mode_(d[i][5]), nilai: _num_(d[i][6], KKM_BAWAAN) },
          S: { mode: _mode_(d[i][7]), nilai: _num_(d[i][8], KKM_BAWAAN) },
          AG: { mode: _mode_(d[i][9]), nilai: _num_(d[i][10], KKM_BAWAAN) },
          AN: { mode: _mode_(d[i][11]), nilai: _num_(d[i][12], KKM_BAWAAN) }
        },
        lingkup: (d[i][13] || 'SEMUA').toString().toUpperCase() === 'PILIH' ? 'PILIH' : 'SEMUA',
        daftarNis: _pisahRelasi_(d[i][14]).map(_rapikan_),
        olehSiapa: d[i][15] || ''
      };
    }
  }
  _cacheSimpan_('katrol', peta);
  return peta;
}

const _KATROL_MATI = { F: { mode: 'MATI' }, S: { mode: 'MATI' }, AG: { mode: 'MATI' }, AN: { mode: 'MATI' } };

/**
 * Menentukan aturan yang dipakai untuk satu siswa pada satu mapel.
 * Urutan: aturan mapel+kelas, lalu aturan mapel untuk semua kelas,
 * terakhir pengaturan umum Admin.
 * Bobot berlaku untuk seluruh siswa pada mapel itu; katrol hanya untuk
 * siswa yang masuk lingkup yang dipilih guru.
 */
function _cfgUntuk_(cfgGlobal, petaKatrol, mapel, kelas, nis) {
  const aturan = petaKatrol[_kunciKatrol_(mapel, kelas)] || petaKatrol[_kunciKatrol_(mapel, 'SEMUA')];
  if (!aturan) return cfgGlobal;
  const kena = aturan.lingkup === 'SEMUA' || aturan.daftarNis.indexOf(_rapikan_(nis)) !== -1;
  return {
    bobot: aturan.bobot,
    katrol: kena ? aturan.katrol : _KATROL_MATI,
    kkmDefault: cfgGlobal.kkmDefault,
    deskripsiOtomatis: cfgGlobal.deskripsiOtomatis,
    dariMapel: true,
    kenaKatrol: kena
  };
}

// ---------- Hak akses guru mapel ----------
/** 'SEMUA' untuk Admin, daftar nama mapel untuk Guru Mapel, [] bila bukan keduanya. */
function _mapelMilik_(emailInput) {
  const p = _profil_(_email_(emailInput));
  if (!p) return [];
  const peran = p.roles || [];
  if (peran.indexOf('Admin') !== -1 || peran.indexOf('Co Admin') !== -1) return 'SEMUA';
  return (p.relasi && p.relasi['Guru Mapel']) ? p.relasi['Guru Mapel'] : [];
}

function _bolehMapel_(emailInput, mapel) {
  const milik = _mapelMilik_(emailInput);
  if (milik === 'SEMUA') return true;
  const rapi = milik.map(_rapikan_);
  return rapi.indexOf('all') !== -1 || rapi.indexOf(_rapikan_(mapel)) !== -1;
}

function _wajibBolehMapel_(emailInput, mapel) {
  if (!_bolehMapel_(emailInput, mapel)) {
    throw new Error('Anda tidak berhak mengubah data mata pelajaran "' + mapel + '".');
  }
}

// ---------- Dipanggil aplikasi ----------
/** Aturan yang sedang berlaku untuk satu mapel+kelas, lengkap dengan daftar siswa. */
function getKatrolMapel_(emailInput, mapel, kelas) {
  if (!mapel) throw new Error('Mata pelajaran belum dipilih.');
  _wajibBolehMapel_(emailInput, mapel);
  const peta = _petaKatrol_();
  const kunci = _kunciKatrol_(mapel, kelas);
  const ada = peta[kunci];
  const umum = getPengaturanHitung_();

  let siswa = [];
  const kelasRapi = _rapikan_(kelas);
  if (kelasRapi !== '' && kelasRapi !== 'semua') siswa = _siswaKelas_(kelas);

  return {
    mapel: mapel, kelas: kelas || 'SEMUA',
    adaAturan: !!ada,
    bobot: ada ? ada.bobot : umum.bobot,
    katrol: ada ? ada.katrol : umum.katrol,
    lingkup: ada ? ada.lingkup : 'SEMUA',
    daftarNis: ada ? ada.daftarNis : [],
    olehSiapa: ada ? ada.olehSiapa : '',
    bobotUmum: umum.bobot,
    siswa: siswa,
    labelAsesmen: LABEL_ASESMEN
  };
}

function simpanKatrolMapel_(data) {
  const mapel = (data.mapel || '').toString().trim();
  if (!mapel) throw new Error('Mata pelajaran belum dipilih.');
  _wajibBolehMapel_(data.email, mapel);

  const bF = _num_(data.bobot_f, BOBOT_BAWAAN.F), bS = _num_(data.bobot_s, BOBOT_BAWAAN.S), bA = _num_(data.bobot_a, BOBOT_BAWAAN.A);
  if ([bF, bS, bA].some(x => x < 0 || x > 100)) throw new Error('Bobot tiap komponen harus antara 0 dan 100.');
  if (bF + bS + bA !== 100) throw new Error('Total bobot harus tepat 100%. Saat ini ' + (bF + bS + bA) + '%.');

  const lingkup = (data.lingkup || 'SEMUA').toString().toUpperCase() === 'PILIH' ? 'PILIH' : 'SEMUA';
  const daftar = Array.isArray(data.daftar_nis) ? data.daftar_nis : _pisahRelasi_(data.daftar_nis);
  if (lingkup === 'PILIH' && daftar.length === 0) throw new Error('Pilih minimal satu siswa, atau ubah lingkup menjadi semua siswa.');

  const kelas = (data.kelas || 'SEMUA').toString().trim() || 'SEMUA';
  const baris = [mapel, kelas, bF, bS, bA,
    _mode_(data.katrol_f_mode), _num_(data.katrol_f_nilai, KKM_BAWAAN),
    _mode_(data.katrol_s_mode), _num_(data.katrol_s_nilai, KKM_BAWAAN),
    _mode_(data.katrol_ag_mode), _num_(data.katrol_ag_nilai, KKM_BAWAAN),
    _mode_(data.katrol_an_mode), _num_(data.katrol_an_nilai, KKM_BAWAAN),
    lingkup, daftar.join(', '), _email_(data.email), new Date()];

  const pesan = _tulis_(function () {
    const sh = _sheetKatrol_();
    const akhir = sh.getLastRow();
    const kunci = _kunciKatrol_(mapel, kelas);
    if (akhir > 1) {
      const d = sh.getRange(2, 1, akhir - 1, 2).getValues();
      for (let i = 0; i < d.length; i++) {
        if (d[i][0] !== '' && _kunciKatrol_(d[i][0], d[i][1]) === kunci) {
          sh.getRange(i + 2, 1, 1, 17).setValues([baris]);
          return 'Aturan ' + mapel + ' (' + kelas + ') diperbarui.';
        }
      }
    }
    sh.appendRow(baris);
    return 'Aturan ' + mapel + ' (' + kelas + ') disimpan.';
  });
  return { ok: true, pesan: pesan, aturan: getKatrolMapel_(data.email, mapel, kelas) };
}

function hapusKatrolMapel_(emailInput, mapel, kelas) {
  _wajibBolehMapel_(emailInput, mapel);
  const pesan = _tulis_(function () {
    const sh = _ss_().getSheetByName('DB_Katrol');
    if (!sh || sh.getLastRow() < 2) throw new Error('Belum ada aturan tersimpan.');
    const kunci = _kunciKatrol_(mapel, kelas);
    const d = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (let i = 0; i < d.length; i++) {
      if (d[i][0] !== '' && _kunciKatrol_(d[i][0], d[i][1]) === kunci) {
        sh.deleteRow(i + 2);
        return 'Aturan ' + mapel + ' (' + kelas + ') dihapus. Mapel ini kembali mengikuti pengaturan Admin.';
      }
    }
    throw new Error('Aturan untuk mapel dan kelas ini tidak ditemukan.');
  });
  return { ok: true, pesan: pesan, aturan: getKatrolMapel_(emailInput, mapel, kelas) };
}

/** Daftar aturan yang boleh dilihat: Admin melihat semua, guru hanya mapelnya. */
function getDaftarKatrol_(emailInput) {
  const milik = _mapelMilik_(emailInput);
  const peta = _petaKatrol_();
  let hasil = [];
  for (const k in peta) {
    const a = peta[k];
    if (milik !== 'SEMUA' && milik.map(_rapikan_).indexOf(_rapikan_(a.mapel)) === -1) continue;
    hasil.push({
      mapel: a.mapel, kelas: a.kelas, bobot: a.bobot,
      lingkup: a.lingkup, jumlahSiswa: a.daftarNis.length,
      aktif: ['F', 'S', 'AG', 'AN'].filter(x => a.katrol[x].mode !== 'MATI').length,
      olehSiapa: a.olehSiapa
    });
  }
  return hasil.sort((x, y) => (x.mapel + x.kelas).localeCompare(y.mapel + y.kelas));
}

// =====================================================================
// REKAP NILAI
// Dipakai halaman Rekap. Memakai mesin hitung yang sama dengan cetak PDF.
// =====================================================================

/** Benar bila bulan sebuah baris nilai masuk rentang yang diminta. */
function _bulanMasuk_(bulanBaris, tipe, idxMulai, idxAkhir) {
  if (tipe === 'Semester') return true;
  const idx = urutanBulan[(bulanBaris || '').toString().trim()];
  if (!idx) return false;
  return idx >= idxMulai && idx <= idxAkhir;
}

/**
 * opsi: { kelas, mapel ('' atau 'SEMUA' = seluruh mapel), semester,
 *         tipe ('Bulanan'|'Semester'), bulan_mulai, bulan_akhir }
 */
function getRekapNilai_(opsi) {
  const kelas = (opsi.kelas || '').toString().trim();
  if (!kelas) throw new Error('Kelas belum dipilih.');
  const mapelFilter = (opsi.mapel || '').toString().trim();
  const semua = (mapelFilter === '' || mapelFilter.toUpperCase() === 'SEMUA');
  const semester = opsi.semester === 'Genap' ? 'Genap' : 'Ganjil';
  const tipe = opsi.tipe === 'Semester' ? 'Semester' : 'Bulanan';
  const idxMulai = urutanBulan[opsi.bulan_mulai] || 1;
  const idxAkhir = urutanBulan[opsi.bulan_akhir] || 12;

  const cfg = getPengaturanHitung_();
  const cfgAI = _pengaturanAI_();
  const petaKkm = _petaKkm_();
  const petaTP = _petaTP_();
  const petaKatrol = _petaKatrol_();
  const siswaList = _siswaKelas_(kelas);
  if (siswaList.length === 0) return { siswa: [], mapel: [], kolomTP: [], mode: semua ? 'SEMUA' : 'SATU' };

  let indeksSiswa = {};
  siswaList.forEach((s, i) => indeksSiswa[_rapikan_(s.nis)] = i);

  // Kumpulkan nilai mentah per siswa per mapel
  let mentah = siswaList.map(() => ({}));
  const intra = _baca_('DB_Nilai_Intra', 9);
  for (let i = 0; i < intra.length; i++) {
    const r = intra[i];
    const idx = indeksSiswa[_rapikan_(r[1])];
    if (idx === undefined) continue;
    const namaMapel = r[2].toString().trim();
    if (!semua && _rapikan_(namaMapel) !== _rapikan_(mapelFilter)) continue;
    if (!_bulanMasuk_(r[8], tipe, idxMulai, idxAkhir)) continue;
    const idTp = r[3].toString().trim();
    if (!mentah[idx][namaMapel]) mentah[idx][namaMapel] = { tps: {}, ag: '', an: '' };
    mentah[idx][namaMapel].tps[idTp] = { f1: r[4], f2: r[5], f3: r[6], sum: r[7] };
  }

  const sts = _baca_('DB_Nilai_STS', 5);
  for (let i = 0; i < sts.length; i++) {
    const r = sts[i];
    const idx = indeksSiswa[_rapikan_(r[1])];
    if (idx === undefined) continue;
    const namaMapel = r[2].toString().trim();
    if (!semua && _rapikan_(namaMapel) !== _rapikan_(mapelFilter)) continue;
    if (!mentah[idx][namaMapel]) mentah[idx][namaMapel] = { tps: {}, ag: '', an: '' };
    mentah[idx][namaMapel].ag = r[3];
    mentah[idx][namaMapel].an = r[4];
  }

  // Hitung
  let daftarMapel = {}, kolomTP = {};
  const hasil = siswaList.map((s, i) => {
    let perMapel = {};
    for (const nm in mentah[i]) {
      const h = _hitungMapel_(mentah[i][nm], nm, kelas, semester, cfg, petaKkm, petaTP, petaKatrol, s.nis);
      perMapel[nm] = h;
      daftarMapel[nm] = true;
      if (!semua) for (const id in h.tps) kolomTP[id] = true;
    }
    const semuaNa = Object.keys(perMapel).map(k => perMapel[k].na).filter(x => x !== null);
    return {
      nis: s.nis, nama: s.nama,
      mapel: perMapel,
      rataRapor: semuaNa.length ? _bulat_(_rata_(semuaNa)) : null,
      jumlahTuntas: Object.keys(perMapel).filter(k => perMapel[k].tuntas === true).length,
      jumlahMapel: Object.keys(perMapel).length
    };
  });

  return {
    mode: semua ? 'SEMUA' : 'SATU',
    kelas: kelas, semester: semester, tipe: tipe,
    labelAsesmen: semester === 'Genap' ? LABEL_ASESMEN.genap : LABEL_ASESMEN.ganjil,
    bobot: cfg.bobot,
    katrolAktif: ['F', 'S', 'AG', 'AN'].some(k => cfg.katrol[k].mode !== 'MATI')
      || hasil.some(sw => Object.keys(sw.mapel).some(m => sw.mapel[m].aturanMapel)),
    adaAturanMapel: hasil.some(sw => Object.keys(sw.mapel).some(m => sw.mapel[m].aturanMapel)),
    mapel: Object.keys(daftarMapel).sort(),
    kolomTP: Object.keys(kolomTP).sort(),
    deskripsiAI: cfgAI.aktif,
    deskripsiMaks: cfgAI.maks,
    siswa: hasil
  };
}

// =====================================================================
// KOREKSI NILAI: HAPUS PER TP / PER KOLOM, DAN PINDAH NILAI SALAH INPUT
// ---------------------------------------------------------------------
// Semua tindakan di sini mengubah data asli, jadi selalu dibatasi pada
// kelas + mapel + periode yang sedang dibuka, dijaga hak akses mapel,
// dan jumlah barisnya dilaporkan balik untuk dikonfirmasi pengguna.
// =====================================================================

const _KOLOM_INTRA = { F1: 4, F2: 5, F3: 6, SUM: 7 };

/** Kumpulan NIS satu kelas, untuk menyaring baris nilai. */
function _nisKelas_(kelas) {
  let set = {};
  _siswaKelas_(kelas).forEach(s => set[_rapikan_(s.nis)] = true);
  return set;
}

/**
 * Mencari baris DB_Nilai_Intra yang cocok.
 * Mengembalikan nomor baris sheet (1 = header) beserta isinya.
 */
function _cariBarisIntra_(kelas, mapel, idTp, tipe, bulanMulai, bulanAkhir) {
  const nis = _nisKelas_(kelas);
  const d = _baca_('DB_Nilai_Intra', 9);
  const idxMulai = urutanBulan[bulanMulai] || 1, idxAkhir = urutanBulan[bulanAkhir] || 12;
  let hasil = [];
  for (let i = 0; i < d.length; i++) {
    const r = d[i];
    if (!nis[_rapikan_(r[1])]) continue;
    if (_rapikan_(r[2]) !== _rapikan_(mapel)) continue;
    if (idTp && _rapikan_(r[3]) !== _rapikan_(idTp)) continue;
    if (!_bulanMasuk_(r[8], tipe || 'Semester', idxMulai, idxAkhir)) continue;
    hasil.push({ baris: i + 2, isi: r });
  }
  return hasil;
}

function _adaIsi_(r) { return [4, 5, 6, 7].some(k => r[k] !== '' && r[k] !== null && r[k] !== undefined); }

// =====================================================================
// DESKRIPSI RAPOR DENGAN AI (GEMINI)
// ---------------------------------------------------------------------
// Deskripsi disusun dari Tujuan Pembelajaran yang sudah dikuasai dan yang
// masih perlu ditingkatkan, lalu diringkas AI menjadi satu kalimat pendek.
// Hasilnya disimpan di sheet DB_Deskripsi_AI dengan kunci kombinasi TP,
// jadi siswa yang pola capaiannya sama memakai kalimat yang sama dan
// pemanggilan ke Gemini tidak diulang-ulang.
// =====================================================================

/** Mengubah satu baris di DB_Pengaturan tanpa menyentuh yang lain. */
function _setPengaturan_(kunci, nilai) {
  _tulis_(function () {
    const ss = _ss_();
    let sh = ss.getSheetByName('DB_Pengaturan');
    if (!sh) { sh = ss.insertSheet('DB_Pengaturan'); sh.appendRow(['Kunci', 'Nilai']); }
    const akhir = sh.getLastRow();
    if (akhir > 1) {
      const d = sh.getRange(2, 1, akhir - 1, 1).getValues();
      for (let i = 0; i < d.length; i++) {
        if (d[i][0] === kunci) { sh.getRange(i + 2, 2).setValue(nilai); return ''; }
      }
    }
    sh.appendRow([kunci, nilai]);
    return '';
  });
}

/** Pengaturan AI dari halaman Pengaturan. */
function _pengaturanAI_() {
  const dari = _cacheAmbil_('cfgai');
  if (dari) return dari;
  const sh = _ss_().getSheetByName('DB_Pengaturan');
  let p = {};
  if (sh && sh.getLastRow() > 1) {
    const d = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    d.forEach(r => p[r[0]] = r[1]);
  }
  // Tiga kunci dipakai bergantian supaya batas pemakaian harian tidak cepat
  // tersentuh. Kunci yang dinonaktifkan dilewati tanpa dihapus.
  let kunci = [];
  for (let i = 1; i <= _AI_JUMLAH_KUNCI; i++) {
    let isi = (p['Gemini_Key_' + i] || '').toString().trim();
    if (i === 1 && !isi) isi = (p['Gemini_Key'] || '').toString().trim();   // isian lama
    if (!isi) continue;
    if (p['Gemini_Key_' + i + '_Aktif'] === 'TIDAK') continue;
    kunci.push({ no: i, isi: isi });
  }
  const cfg = {
    aktif: p['Deskripsi_AI'] === 'YA',
    kunci: kunci,
    model: (p['Gemini_Model'] || '').toString().trim() || _AI_MODEL_BAWAAN,
    maks: Math.max(40, Math.min(400, _num_(p['Deskripsi_Maks'], _AI_MAKS_BAWAAN)))
  };
  _cacheSimpan_('cfgai', cfg);
  return cfg;
}

/** Deskripsi AI untuk sebuah mapel bila sudah pernah dibuat; '' bila belum. */
function _ambilDeskripsiAI_(h, namaMapel, kelas) {
  const cfg = _pengaturanAI_();
  if (!cfg.aktif) return '';
  const peta = _petaDeskripsiAI_();
  const kunci = _kunciDeskripsiAI_(namaMapel, kelas, _pilahTP_(h));
  return peta[kunci] || '';
}

/** Deskripsi AI bila ada, kalau tidak kembali ke susunan otomatis dari TP. */
function _deskripsiUntuk_(h, namaMapel, kelas, petaTP) {
  const ai = _ambilDeskripsiAI_(h, namaMapel, kelas);
  h.dariAI = !!ai;
  return ai || _deskripsiOtomatis_(h.tps, namaMapel, kelas, petaTP);
}

const _AI_JUMLAH_KUNCI = 3;
const _AI_MAKS_BAWAAN = 100;
const _AI_MODEL_BAWAAN = 'gemini-2.0-flash';
const _AI_PER_PANGGILAN = 12;      // kombinasi yang dikirim sekali jalan

/** Giliran kunci disimpan supaya pemakaian tetap merata antarsesi. */
function _giliranKunci_(jumlah) {
  if (jumlah < 2) return 0;
  try {
    const n = Number(PropertiesService.getScriptProperties().getProperty('giliran_gemini'));
    return isNaN(n) ? 0 : (n % jumlah);
  } catch (e) { return 0; }
}
function _simpanGiliranKunci_(n) {
  try { PropertiesService.getScriptProperties().setProperty('giliran_gemini', n.toString()); } catch (e) { }
}

function _sheetDeskripsiAI_() {
  const ss = _ss_();
  let sh = ss.getSheetByName('DB_Deskripsi_AI');
  if (!sh) {
    const h = ['Kunci', 'Mapel', 'Kelas', 'TP Dikuasai', 'TP Perlu Ditingkatkan', 'Deskripsi', 'Dibuat'];
    sh = ss.insertSheet('DB_Deskripsi_AI');
    sh.appendRow(h);
    sh.getRange(1, 1, 1, h.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Memisahkan TP sebuah mapel menjadi yang sudah dikuasai dan yang perlu ditingkatkan. */
function _pilahTP_(h) {
  const batas = _num_(h.kkm, KKM_BAWAAN) + 15;      // sama dengan ambang predikat A
  let kuat = [], lemah = [];
  for (const id in h.tps) {
    const t = h.tps[id];
    const nilai = (t.sum !== null && t.sum !== undefined && t.sum !== '') ? t.sum : _rata_([t.f1, t.f2, t.f3]);
    if (nilai === null || nilai === undefined || nilai === '') continue;
    (nilai >= batas ? kuat : lemah).push(id.toString());
  }
  kuat.sort(); lemah.sort();
  return { kuat: kuat, lemah: lemah };
}

function _kunciDeskripsiAI_(mapel, kelas, pilah) {
  return [_rapikan_(mapel), _rapikan_(kelas), pilah.kuat.join(','), pilah.lemah.join(',')].join('||');
}

/** Peta deskripsi AI yang sudah pernah dibuat. */
function _petaDeskripsiAI_() {
  const dari = _cacheAmbil_('deskai');
  if (dari) return dari;
  const sh = _ss_().getSheetByName('DB_Deskripsi_AI');
  if (!sh || sh.getLastRow() < 2) return {};
  const d = sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues();
  let peta = {};
  d.forEach(r => { if (r[0] && r[5]) peta[r[0].toString()] = r[5].toString(); });
  _cacheSimpan_('deskai', peta);
  return peta;
}

/** Memotong di batas kata bila kepanjangan, lalu memastikan diakhiri titik. */
function _potongKalimat_(teks, maks) {
  let t = (teks || '').toString().replace(/\s+/g, ' ').replace(/^["'\s]+|["'\s]+$/g, '').trim();
  if (!t) return '';
  if (t.length > maks) {
    t = t.substring(0, maks);
    const spasi = t.lastIndexOf(' ');
    if (spasi > maks * 0.6) t = t.substring(0, spasi);
    t = t.replace(/[\s,;:-]+$/, '');
  }
  if (!/[.!?]$/.test(t)) t += '.';
  return t;
}

/**
 * Mencoba daftar kunci secara bergiliran. Kunci berikutnya dipakai bila kunci
 * sekarang ditolak atau kuotanya habis; galat tiap kunci dikumpulkan supaya
 * pesannya jelas bila semuanya gagal.
 */
function _geminiBergiliran_(daftarKunci, model, maks, daftar, mulaiDari) {
  let galat = [];
  for (let n = 0; n < daftarKunci.length; n++) {
    const idx = (mulaiDari + n) % daftarKunci.length;
    const k = daftarKunci[idx];
    try {
      return { hasil: _panggilGemini_(k.isi, model, maks, daftar), indeks: idx, no: k.no };
    } catch (e) {
      if (!e.bisaGantiKunci) throw e;              // bukan soal kunci, ganti kunci tidak menolong
      galat.push('API Key ' + k.no + ': ' + e.message);
    }
  }
  throw new Error('Semua API Key Gemini gagal dipakai.\n' + galat.join('\n'));
}

/**
 * Membaca jawaban AI dengan toleransi: pagar ```json dibuang, array dicari di
 * tengah teks bila ada kalimat pengantar, dan jawaban berbentuk objek tunggal
 * atau objek berisi array ikut diterima.
 */
function _bacaJsonAI_(teks) {
  let t = (teks || '').toString().trim();
  if (!t) return null;
  t = t.replace(/```+\s*json/ig, ' ').replace(/```+/g, ' ').trim();

  const coba = x => { try { return JSON.parse(x); } catch (e) { return null; } };
  let j = coba(t);

  if (j === null) {                      // ambil bagian array atau objeknya saja
    const a = t.indexOf('['), b = t.lastIndexOf(']');
    if (a !== -1 && b > a) j = coba(t.substring(a, b + 1));
  }
  if (j === null) {
    const a = t.indexOf('{'), b = t.lastIndexOf('}');
    if (a !== -1 && b > a) j = coba(t.substring(a, b + 1));
  }
  if (j === null) return null;

  if (Array.isArray(j)) return j;
  if (typeof j === 'object') {
    for (const k in j) if (Array.isArray(j[k])) return j[k];   // {"hasil":[...]}
    if (j.teks !== undefined) return [j];                      // satu objek saja
  }
  return null;
}

/** Satu panggilan ke Gemini untuk sekumpulan kombinasi sekaligus. */
function _panggilGemini_(kunciApi, model, maks, daftar, tanpaSkema) {
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/'
    + encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(kunciApi);

  const isi = daftar.map((x, i) => ({
    i: i,
    mata_pelajaran: x.mapel,
    sudah_dikuasai: x.kuat,
    perlu_ditingkatkan: x.lemah
  }));

  const perintah = 'Anda guru SMP yang menulis deskripsi capaian kompetensi pada rapor.\n'
    + 'Untuk setiap item, tulis SATU kalimat bahasa Indonesia formal, maksimal ' + maks + ' karakter.\n'
    + 'Aturan:\n'
    + '- Ringkas inti tujuan pembelajaran, jangan menyalin kalimatnya apa adanya.\n'
    + '- Bila ada "sudah_dikuasai", mulai dengan "Menguasai " lalu intinya.\n'
    + '- Bila ada "perlu_ditingkatkan", tambahkan "Perlu penguatan pada " lalu intinya.\n'
    + '- Bila salah satu daftar kosong, tulis bagian yang ada saja.\n'
    + '- Tanpa nama siswa, tanpa angka nilai, tanpa tanda kutip, tanpa awalan nomor.\n'
    + 'Balas HANYA JSON array, tanpa penjelasan apa pun: [{"i":0,"teks":"..."}]\n'
    + 'Jumlah item jawaban harus sama dengan jumlah item data (' + daftar.length + ').\n\n'
    + 'Data:\n' + JSON.stringify(isi);

  let aturan = {
    temperature: 0.4,
    maxOutputTokens: 8192,
    responseMimeType: 'application/json'
  };
  if (!tanpaSkema) {
    aturan.responseSchema = {
      type: 'ARRAY',
      items: { type: 'OBJECT', properties: { i: { type: 'INTEGER' }, teks: { type: 'STRING' } }, required: ['i', 'teks'] }
    };
  }

  const jawaban = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: JSON.stringify({ contents: [{ parts: [{ text: perintah }] }], generationConfig: aturan })
  });

  const kode = jawaban.getResponseCode();
  const badan = jawaban.getContentText();

  if (kode !== 200) {
    let keterangan = '';
    try { const e = JSON.parse(badan); if (e.error && e.error.message) keterangan = e.error.message; } catch (x) { }
    // Model lama belum mengenal responseSchema: ulangi sekali tanpa skema
    if (kode === 400 && !tanpaSkema && /schema|json_?schema|response_?schema|not supported/i.test(keterangan)) {
      return _panggilGemini_(kunciApi, model, maks, daftar, true);
    }
    let pesan = 'Gemini menolak permintaan (kode ' + kode + ').' + (keterangan ? ' ' + keterangan : '');
    if (kode === 400 || kode === 403) pesan += ' Periksa API Key dan nama model di Pengaturan.';
    if (kode === 404) pesan += ' Nama model tidak dikenal. Coba "gemini-2.0-flash".';
    if (kode === 429) pesan += ' Kuota kunci ini sudah habis.';
    const galat = new Error(pesan);
    galat.bisaGantiKunci = true;
    throw galat;
  }

  let j, teks = '', alasanSelesai = '';
  try { j = JSON.parse(badan); } catch (e) { throw new Error('Jawaban Gemini tidak bisa dibaca sebagai JSON.'); }

  if (j.promptFeedback && j.promptFeedback.blockReason) {
    throw new Error('Permintaan ditolak Gemini (' + j.promptFeedback.blockReason + '). Coba kurangi jumlah TP atau ubah teksnya.');
  }
  const c = (j.candidates || [])[0];
  if (c) {
    alasanSelesai = c.finishReason || '';
    teks = ((c.content && c.content.parts) || []).map(p => p.text || '').join('');
  }

  if (alasanSelesai === 'MAX_TOKENS' && !teks) {
    const g = new Error('Jawaban Gemini terpotong karena terlalu panjang.');
    g.pecahLagi = true; throw g;
  }

  const hasil = _bacaJsonAI_(teks);
  if (!hasil || !hasil.length) {
    const cuplikan = teks.replace(/\s+/g, ' ').substring(0, 180);
    const g = new Error('Jawaban Gemini bukan JSON yang sah'
      + (alasanSelesai && alasanSelesai !== 'STOP' ? ' (berhenti karena ' + alasanSelesai + ')' : '')
      + '. Jawaban yang diterima: ' + (cuplikan || '(kosong)'));
    g.pecahLagi = true;            // dicoba lagi dengan potongan yang lebih kecil
    throw g;
  }

  let keluar = [];
  hasil.forEach(r => {
    const i = Number(r.i);
    const t = _potongKalimat_(r.teks !== undefined ? r.teks : r.deskripsi, maks);
    if (isNaN(i) || i < 0 || i >= daftar.length || !t) return;
    keluar.push({ indeks: i, teks: t });
  });
  if (!keluar.length) {
    const g = new Error('Gemini menjawab, tetapi tidak ada deskripsi yang bisa dipakai.');
    g.pecahLagi = true; throw g;
  }
  return keluar;
}

/**
 * Membuat deskripsi AI untuk satu kelas (satu mapel atau seluruh mapel).
 * opsi: { email, kelas, mapel, semester, tipe, bulan_mulai, bulan_akhir, ulang }
 * ulang = true memaksa pembuatan ulang walaupun sudah ada di simpanan.
 */
function buatDeskripsiAI_(opsi) {
  const kelas = (opsi.kelas || '').toString().trim();
  if (!kelas) throw new Error('Kelas belum dipilih.');
  const cfgAI = _pengaturanAI_();
  if (!cfgAI.kunci.length) throw new Error('Belum ada API Key Gemini yang aktif di menu Pengaturan.');
  // Membuat deskripsi AI tanpa memakainya tidak ada gunanya, jadi saklarnya
  // dinyalakan sekalian dan dikabarkan pada pesan hasil.
  let baruDinyalakan = false;
  if (!cfgAI.aktif) { _setPengaturan_('Deskripsi_AI', 'YA'); baruDinyalakan = true; }
  const mapelFilter = (opsi.mapel || '').toString().trim();
  if (mapelFilter) _wajibBolehMapel_(opsi.email, mapelFilter);

  _sheetDeskripsiAI_();
  const rekap = getRekapNilai_({
    kelas: kelas, mapel: mapelFilter, semester: opsi.semester, tipe: opsi.tipe,
    bulan_mulai: opsi.bulan_mulai, bulan_akhir: opsi.bulan_akhir
  });
  if (!rekap.siswa || rekap.siswa.length === 0) throw new Error('Tidak ada siswa di kelas ini.');

  const petaTP = _petaTP_();
  const sudahAda = opsi.ulang ? {} : _petaDeskripsiAI_();
  let perlu = {}, urut = [];
  rekap.siswa.forEach(sw => {
    for (const nm in sw.mapel) {
      if (mapelFilter && _rapikan_(nm) !== _rapikan_(mapelFilter)) continue;
      const pilah = _pilahTP_(sw.mapel[nm]);
      if (!pilah.kuat.length && !pilah.lemah.length) continue;
      const kunci = _kunciDeskripsiAI_(nm, kelas, pilah);
      if (sudahAda[kunci] || perlu[kunci]) continue;
      const teksDari = ids => ids.map(id => {
        const t = _teksTP_(petaTP, id, nm, kelas).toString().replace(/\s+/g, ' ').trim();
        return t || ('tujuan pembelajaran ' + id);
      });
      perlu[kunci] = { kunci: kunci, mapel: nm, kelas: kelas, pilah: pilah,
        kuat: teksDari(pilah.kuat), lemah: teksDari(pilah.lemah) };
      urut.push(perlu[kunci]);
    }
  });

  const catatanSaklar = baruDinyalakan
    ? ' Pemakaian deskripsi AI ikut dinyalakan di Pengaturan.' : '';

  if (urut.length === 0) {
    return { ok: true, dibuat: 0,
      pesan: 'Semua deskripsi sudah tersedia, tidak ada yang perlu dibuat.' + catatanSaklar };
  }

  let baris = [], stamp = new Date(), giliran = _giliranKunci_(cfgAI.kunci.length), dipakai = {};
  let gagalItem = 0, galatTerakhir = '';

  // Bila jawaban AI tidak terbaca, potongannya dibelah dua lalu dicoba lagi.
  // Item yang tetap gagal dilewati supaya sisanya tetap jadi.
  const proses = function (sepotong) {
    let hasil;
    try {
      hasil = _geminiBergiliran_(cfgAI.kunci, cfgAI.model, cfgAI.maks, sepotong, giliran);
    } catch (e) {
      if (e.pecahLagi && sepotong.length > 1) {
        const tengah = Math.ceil(sepotong.length / 2);
        proses(sepotong.slice(0, tengah));
        proses(sepotong.slice(tengah));
        return;
      }
      if (e.pecahLagi) { gagalItem += sepotong.length; galatTerakhir = e.message; return; }
      throw e;                       // soal kunci atau kuota: tidak ada gunanya diteruskan
    }
    dipakai['Key ' + hasil.no] = (dipakai['Key ' + hasil.no] || 0) + 1;
    giliran = (hasil.indeks + 1) % cfgAI.kunci.length;   // sebar beban ke kunci berikutnya
    hasil.hasil.forEach(j => {
      const x = sepotong[j.indeks];
      if (!x || !j.teks) return;
      baris.push([x.kunci, x.mapel, x.kelas, x.pilah.kuat.join(', '), x.pilah.lemah.join(', '), j.teks, stamp]);
    });
  };

  for (let i = 0; i < urut.length; i += _AI_PER_PANGGILAN) proses(urut.slice(i, i + _AI_PER_PANGGILAN));

  if (baris.length === 0) {
    throw new Error('Gemini tidak mengembalikan deskripsi yang bisa dipakai.'
      + (galatTerakhir ? '\n' + galatTerakhir : ''));
  }

  _tulis_(function () {
    const sh = _ss_().getSheetByName('DB_Deskripsi_AI');
    // baris lama dengan kunci yang sama dibuang dulu supaya tidak menumpuk
    const kunciBaru = {};
    baris.forEach(b => kunciBaru[b[0]] = true);
    if (sh.getLastRow() > 1) {
      const lama = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
      for (let i = lama.length - 1; i >= 0; i--) if (kunciBaru[lama[i][0]]) sh.deleteRow(i + 2);
    }
    sh.getRange(sh.getLastRow() + 1, 1, baris.length, 7).setValues(baris);
    return '';
  });

  _simpanGiliranKunci_(giliran);
  const rincianKunci = Object.keys(dipakai).map(k => k + ' (' + dipakai[k] + 'x)').join(', ');
  return { ok: true, dibuat: baris.length, gagal: gagalItem,
    pesan: baris.length + ' deskripsi dibuat oleh AI dan tersimpan. Dipakai: ' + rincianKunci + '.'
      + (gagalItem ? ' ' + gagalItem + ' gagal dibuat dan tetap memakai susunan otomatis dari TP.' : '')
      + catatanSaklar };
}

/**
 * Menguji tiap API Key dengan satu permintaan kecil, supaya ketahuan kunci
 * mana yang jalan dan apa persisnya pesan galat bila ada yang bermasalah.
 */
function ujiKoneksiAI_() {
  const cfg = _pengaturanAI_();
  if (!cfg.kunci.length) throw new Error('Belum ada API Key Gemini yang aktif di menu Pengaturan.');
  const contoh = [{
    mapel: 'Uji Coba',
    kuat: ['Peserta didik mampu memahami bilangan bulat dan operasi hitungnya'],
    lemah: ['Peserta didik mampu menyelesaikan soal cerita pecahan']
  }];
  let hasil = [];
  cfg.kunci.forEach(k => {
    try {
      const r = _panggilGemini_(k.isi, cfg.model, cfg.maks, contoh);
      hasil.push({ no: k.no, ok: true, pesan: r[0] ? r[0].teks : '(jawaban kosong)' });
    } catch (e) {
      hasil.push({ no: k.no, ok: false, pesan: e.message });
    }
  });
  return { ok: hasil.some(h => h.ok), model: cfg.model, maks: cfg.maks, hasil: hasil };
}

/** Membuang deskripsi AI sebuah kelas (atau satu mapel di kelas itu). */
function hapusDeskripsiAI_(opsi) {
  const kelas = (opsi.kelas || '').toString().trim();
  if (!kelas) throw new Error('Kelas belum dipilih.');
  const mapel = (opsi.mapel || '').toString().trim();
  if (mapel) _wajibBolehMapel_(opsi.email, mapel);
  _sheetDeskripsiAI_();
  const pesan = _tulis_(function () {
    const sh = _ss_().getSheetByName('DB_Deskripsi_AI');
    if (sh.getLastRow() < 2) return 'Belum ada deskripsi AI yang tersimpan.';
    const d = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
    let hapus = 0;
    for (let i = d.length - 1; i >= 0; i--) {
      if (_rapikan_(d[i][2]) !== _rapikan_(kelas)) continue;
      if (mapel && _rapikan_(d[i][1]) !== _rapikan_(mapel)) continue;
      sh.deleteRow(i + 2); hapus++;
    }
    return hapus + ' deskripsi AI dihapus. Deskripsi kembali disusun otomatis dari TP.';
  });
  return { ok: true, pesan: pesan };
}

// =====================================================================
// TAMPILAN HALAMAN MASUK
// ---------------------------------------------------------------------
// Judul, foto latar, dan daftar agenda sekolah yang tampil sebelum masuk.
// Dipanggil tanpa login, jadi isinya sengaja dibatasi pada hal yang memang
// boleh dilihat siapa saja: nama sekolah dan jadwal kegiatan.
// =====================================================================

/** Agenda yang tampil di halaman masuk, lengkap dengan hitung mundurnya. */
function getTampilanLogin() {
  let p = {};
  try {
    const sh = _ss_().getSheetByName('DB_Pengaturan');
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => { p[r[0]] = r[1]; });
    }
  } catch (e) { }

  let agenda = [];
  if (p['Login_Agenda'] !== 'TIDAK') {
    try {
      _sheetTambahan_('DB_Agenda');
      _baca_('DB_Agenda', 6).forEach(r => {
        if ((r[5] || '').toString().toUpperCase() === 'TIDAK') return;
        const judul = (r[1] || '').toString().trim();
        if (!judul) return;
        const mulai = _tanggalIso_(r[2]), akhir = _tanggalIso_(r[3]) || _tanggalIso_(r[2]);
        if (!mulai) return;
        agenda.push({ judul: judul, mulai: mulai, akhir: akhir, keterangan: (r[4] || '').toString() });
      });
      agenda.sort((a, b) => a.mulai.localeCompare(b.mulai));
    } catch (e) { }
  }

  return {
    judul: (p['Login_Judul'] || '').toString().trim() || 'E-Rapor',
    subjudul: (p['Login_Subjudul'] || '').toString().trim()
      || (p['Nama_Sekolah_Singkat'] || p['Nama_Sekolah'] || 'SMP Kristen 1 YPK').toString(),
    gelap: Math.max(0, Math.min(90, _num_(p['Login_Gelap'], 45))),
    agenda: agenda,
    waktuServer: new Date().toISOString()
  };
}

/** Tanggal dari sel Sheets menjadi "YYYY-MM-DD" tanpa tergantung zona waktu. */
function _tanggalIso_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    const b = (v.getMonth() + 1).toString(), h = v.getDate().toString();
    return v.getFullYear() + '-' + (b.length < 2 ? '0' + b : b) + '-' + (h.length < 2 ? '0' + h : h);
  }
  const t = v.toString().trim();
  let m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = t.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/);       // 31/12/2026
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return '';
}

function simpanDataAgenda_(data) {
  _sheetTambahan_('DB_Agenda');
  const pesan = _tulis_(() => handleUpdateOrAppend_('Agenda', 0, data._old_id,
    [data.id_agenda, data.judul, _tanggalIso_(data.tanggal_mulai), _tanggalIso_(data.tanggal_selesai),
     data.keterangan || '', data.aktif === 'TIDAK' ? 'TIDAK' : 'YA']));
  return _paket_('Agenda', pesan);
}

// =====================================================================
// PEMETAAN MAPEL  (sheet DB_Maping)
// ---------------------------------------------------------------------
// Satu baris menjawab: mata pelajaran apa, di kelas berapa, diampu siapa,
// dan nomor urut berapa saat dicetak di rapor. Dari sinilah rapor tahu
// mapel mana saja yang muncul untuk sebuah kelas dan dalam urutan apa.
// =====================================================================

const HEADER_TAMBAHAN = {
  'DB_Maping': ['ID_Maping', 'Nama_Mapel', 'Kelas', 'Guru_Pengampu', 'Urutan'],
  'DB_Kokurikuler': ['ID', 'NIS', 'Kelas', 'Semester', 'Kegiatan', 'Dimensi', 'Predikat', 'Subdimensi'],
  'DB_Agenda': ['ID_Agenda', 'Judul', 'Tanggal_Mulai', 'Tanggal_Selesai', 'Keterangan', 'Aktif']
};

/** Membuat sheet tambahan bila belum ada. Tidak disembunyikan, supaya mudah diperiksa. */
function _sheetTambahan_(nama) {
  const ss = _ss_();
  let sh = ss.getSheetByName(nama);
  if (!sh && HEADER_TAMBAHAN[nama]) {
    sh = ss.insertSheet(nama);
    sh.appendRow(HEADER_TAMBAHAN[nama]);
    sh.getRange(1, 1, 1, HEADER_TAMBAHAN[nama].length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function simpanDataMaping_(data) {
  _sheetTambahan_('DB_Maping');
  const pesan = _tulis_(() => handleUpdateOrAppend_('Maping', 0, data._old_id,
    [data.id_maping, data.nama_mapel, data.kelas, data.guru_pengampu, _num_(data.urutan, 99)]));
  return _paket_('Maping', pesan);
}

/**
 * Mengisi pemetaan sebuah kelas dari Data Mapel sekali jalan.
 * Mapel yang sudah dipetakan di kelas itu dilewati, jadi aman diulang.
 */
function isiMapingOtomatis_(kelas) {
  const tingkat = (kelas || '').toString().trim();
  if (!tingkat) throw new Error('Kelas belum dipilih.');
  _sheetTambahan_('DB_Maping');
  const pesan = _tulis_(function () {
    const sh = _ss_().getSheetByName('DB_Maping');
    const ada = _baca_('DB_Maping', 5);
    let sudah = {};
    ada.forEach(r => { sudah[_rapikan_(r[1]) + '||' + _rapikan_(r[2])] = true; });

    const mapel = _baca_('DB_Mapel', 4);
    let baris = [], stamp = Date.now(), urut = ada.filter(r => _rapikan_(r[2]) === _rapikan_(tingkat)).length;
    for (let i = 0; i < mapel.length; i++) {
      const nama = (mapel[i][1] || '').toString().trim();
      if (!nama) continue;
      if (sudah[_rapikan_(nama) + '||' + _rapikan_(tingkat)]) continue;
      urut++;
      baris.push(['MAP-' + (stamp++), nama, tingkat, '', urut]);
    }
    if (baris.length === 0) return 'Semua mata pelajaran sudah dipetakan untuk kelas ' + tingkat + '.';
    sh.getRange(sh.getLastRow() + 1, 1, baris.length, 5).setValues(baris);
    return baris.length + ' mata pelajaran ditambahkan ke pemetaan kelas ' + tingkat + '. Guru pengampunya tinggal dilengkapi.';
  });
  return _paket_('Maping', pesan);
}

/**
 * Daftar mapel sebuah kelas menurut pemetaan, sudah urut dan lengkap dengan
 * kelompok serta KKM dari Data Mapel. Dipakai rapor cetak.
 * Bila kelas itu belum dipetakan sama sekali, seluruh Data Mapel dipakai
 * supaya rapor tetap bisa dicetak.
 */
function _mapelKelas_(kelas) {
  const tingkat = _rapikan_((kelas || '').toString().split('-')[0]);
  let info = {};
  const mapel = _baca_('DB_Mapel', 4);
  mapel.forEach(r => {
    const nama = (r[1] || '').toString().trim();
    if (nama) info[_rapikan_(nama)] = { nama: nama, kelompok: (r[2] || '').toString(), kkm: r[3], urutan: _num_(r[0], 99) };
  });

  const peta = _baca_('DB_Maping', 5).filter(r => _rapikan_(r[2]) === tingkat && (r[1] || '').toString().trim() !== '');
  let hasil;
  if (peta.length) {
    hasil = peta.map(r => {
      const nama = r[1].toString().trim();
      const d = info[_rapikan_(nama)] || { kelompok: '', kkm: '' };
      return { nama: nama, kelompok: d.kelompok, kkm: d.kkm, guru: (r[3] || '').toString(), urutan: _num_(r[4], 99) };
    });
  } else {
    hasil = Object.keys(info).map(k => ({ nama: info[k].nama, kelompok: info[k].kelompok, kkm: info[k].kkm, guru: '', urutan: info[k].urutan }));
  }
  hasil.sort((a, b) => (a.urutan - b.urutan) || a.nama.localeCompare(b.nama));
  return hasil;
}

// =====================================================================
// KOKURIKULER  (sheet DB_Kokurikuler)
// ---------------------------------------------------------------------
// Satu baris untuk satu siswa pada satu semester: kalimat kegiatan, lalu
// predikat dan subdimensi untuk tiap dimensi profil lulusan. Bentuk lebar
// seperti ini dipilih supaya berkas template, impor, dan isian di layar
// memakai susunan kolom yang sama persis.
// =====================================================================

const DIMENSI_KOKURIKULER = [
  { kunci: 'Keimanan', judul: 'Keimanan dan Ketakwaan', kalimat: 'keimanan dan ketakwaan terhadap Tuhan Yang Maha Esa' },
  { kunci: 'Kewargaan', judul: 'Kewargaan', kalimat: 'kewargaan' },
  { kunci: 'PenalaranKritis', judul: 'Penalaran Kritis', kalimat: 'penalaran kritis' },
  { kunci: 'Kreativitas', judul: 'Kreativitas', kalimat: 'kreativitas' },
  { kunci: 'Kolaborasi', judul: 'Kolaborasi', kalimat: 'kolaborasi' },
  { kunci: 'Kemandirian', judul: 'Kemandirian', kalimat: 'kemandirian' },
  { kunci: 'Kesehatan', judul: 'Kesehatan', kalimat: 'kesehatan' },
  { kunci: 'Komunikasi', judul: 'Komunikasi', kalimat: 'komunikasi' }
];
const PREDIKAT_KOKURIKULER = ['belum berkembang', 'berkembang', 'cakap', 'mahir', 'sangat mahir'];
const _KOKU_TETAP = 6;   // ID, NIS, Nama, Kelas, Semester, Kegiatan

function _headerKokurikuler_() {
  let h = ['ID', 'NIS', 'Nama', 'Kelas', 'Semester', 'Kegiatan'];
  DIMENSI_KOKURIKULER.forEach(d => h.push(d.kunci + '_Predikat', d.kunci + '_Subdimensi'));
  return h;
}

function _sheetKokurikuler_() {
  const ss = _ss_();
  let sh = ss.getSheetByName('DB_Kokurikuler');
  if (!sh) {
    const h = _headerKokurikuler_();
    sh = ss.insertSheet('DB_Kokurikuler');
    sh.appendRow(h);
    sh.getRange(1, 1, 1, h.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Mengubah satu baris sheet menjadi objek yang enak dipakai. */
function _bacaBarisKoku_(r) {
  let nilai = {};
  DIMENSI_KOKURIKULER.forEach((d, i) => {
    nilai[d.kunci] = {
      predikat: (r[_KOKU_TETAP + i * 2] || '').toString().trim(),
      subdimensi: (r[_KOKU_TETAP + i * 2 + 1] || '').toString().trim()
    };
  });
  return { nis: (r[1] || '').toString().trim(), nama: (r[2] || '').toString(), kelas: (r[3] || '').toString(),
    semester: (r[4] || '').toString(), kegiatan: (r[5] || '').toString(), nilai: nilai };
}

function _barisDariKoku_(id, o) {
  let r = [id, o.nis, o.nama || '', o.kelas || '', o.semester || '', o.kegiatan || ''];
  DIMENSI_KOKURIKULER.forEach(d => {
    const n = (o.nilai && o.nilai[d.kunci]) ? o.nilai[d.kunci] : {};
    r.push((n.predikat || '').toString().trim(), (n.subdimensi || '').toString().trim());
  });
  return r;
}

/** Daftar siswa satu kelas beserta isian kokurikulernya. */
function getKokurikuler_(kelas, semester) {
  _sheetKokurikuler_();
  const sem = semester === 'Genap' ? 'Genap' : 'Ganjil';
  const siswa = _siswaKelas_(kelas);
  const lebar = _headerKokurikuler_().length;
  const d = _baca_('DB_Kokurikuler', lebar);
  let peta = {};
  d.forEach(r => {
    const o = _bacaBarisKoku_(r);
    if (o.semester !== sem) return;
    peta[_rapikan_(o.nis)] = o;
  });
  return {
    kelas: kelas, semester: sem,
    dimensi: DIMENSI_KOKURIKULER,
    predikat: PREDIKAT_KOKURIKULER,
    siswa: siswa.map(s => {
      const o = peta[_rapikan_(s.nis)];
      return { nis: s.nis, nama: s.nama, kegiatan: o ? o.kegiatan : '', nilai: o ? o.nilai : null, terisi: !!o };
    })
  };
}

/** Menyimpan (atau memperbarui) kokurikuler beberapa siswa sekaligus. */
function simpanKokurikuler_(opsi) {
  const sem = opsi.semester === 'Genap' ? 'Genap' : 'Ganjil';
  const kelas = (opsi.kelas || '').toString().trim();
  const daftar = opsi.baris || [];
  if (!daftar.length) throw new Error('Tidak ada data yang dikirim.');
  _sheetKokurikuler_();

  const pesan = _tulis_(function () {
    const sh = _ss_().getSheetByName('DB_Kokurikuler');
    const lebar = _headerKokurikuler_().length;
    const akhir = sh.getLastRow();
    let nilaiLama = akhir > 1 ? sh.getRange(2, 1, akhir - 1, lebar).getValues() : [];
    let peta = {};
    nilaiLama.forEach((r, i) => {
      const kunci = _rapikan_(r[1]) + '||' + _rapikan_(r[4]);
      peta[kunci] = i;
    });

    let baru = [], ubah = 0, stamp = Date.now();
    daftar.forEach(b => {
      const nis = (b.nis || '').toString().trim();
      if (!nis) return;
      const isi = { nis: nis, nama: b.nama || '', kelas: b.kelas || kelas, semester: sem, kegiatan: b.kegiatan || '', nilai: b.nilai || {} };
      const kunci = _rapikan_(nis) + '||' + _rapikan_(sem);
      const idx = peta[kunci];
      if (idx !== undefined) {
        const baris = _barisDariKoku_(nilaiLama[idx][0], isi);
        for (let c = 1; c < lebar; c++) nilaiLama[idx][c] = baris[c];
        ubah++;
      } else {
        baru.push(_barisDariKoku_('KOK-' + (stamp++), isi));
        peta[kunci] = nilaiLama.length + baru.length - 1;   // jangan dobel dalam satu kiriman
      }
    });

    if (nilaiLama.length) sh.getRange(2, 1, nilaiLama.length, lebar).setValues(nilaiLama);
    if (baru.length) sh.getRange(sh.getLastRow() + 1, 1, baru.length, lebar).setValues(baru);
    return ubah + ' siswa diperbarui, ' + baru.length + ' siswa ditambahkan.';
  });
  return { ok: true, pesan: pesan, data: getKokurikuler_(kelas, sem) };
}

/**
 * Isi template unduhan: seluruh siswa kelas itu, lengkap dengan data yang
 * sudah ada, supaya berkasnya bisa dipakai untuk mengisi maupun merevisi.
 */
function templateKokurikuler_(kelas, semester) {
  const d = getKokurikuler_(kelas, semester);
  const baris = d.siswa.map(s => {
    let r = [s.nis, s.nama, kelas, d.semester, s.kegiatan || ''];
    DIMENSI_KOKURIKULER.forEach(dim => {
      const n = (s.nilai && s.nilai[dim.kunci]) ? s.nilai[dim.kunci] : {};
      r.push(n.predikat || '', n.subdimensi || '');
    });
    return r;
  });
  return { header: _headerKokurikuler_().slice(1), baris: baris, kelas: kelas, semester: d.semester,
    predikat: PREDIKAT_KOKURIKULER, dimensi: DIMENSI_KOKURIKULER };
}

/** Kalimat kokurikuler untuk rapor, persis susunan pada contoh rapor. */
function _paragrafKokurikuler_(nis, semester) {
  const lebar = _headerKokurikuler_().length;
  const sem = semester === 'Genap' ? 'Genap' : 'Ganjil';
  const d = _baca_('DB_Kokurikuler', lebar);
  let isi = null;
  for (let i = 0; i < d.length; i++) {
    const o = _bacaBarisKoku_(d[i]);
    if (_rapikan_(o.nis) === _rapikan_(nis) && o.semester === sem) { isi = o; break; }
  }
  if (!isi) return '';
  let baris = [];
  if (isi.kegiatan) {
    baris.push('Pada semester ini, ananda menunjukkan capaian yang baik dalam penguatan profil lulusan, '
      + 'yang ditunjukkan melalui kegiatan kokurikuler ' + isi.kegiatan.toString().replace(/\.+$/, '') + '.');
  }
  DIMENSI_KOKURIKULER.forEach(dim => {
    const n = isi.nilai[dim.kunci];
    if (!n || (!n.predikat && !n.subdimensi)) return;
    let k = 'Pada dimensi ' + dim.kalimat + ', ananda ' + (n.predikat || 'cakap');
    if (n.subdimensi) k += ' dalam subdimensi ' + n.subdimensi.toString().replace(/\.+$/, '');
    baris.push(k + '.');
  });
  return baris.join('\n');
}

// =====================================================================
// SUNTING NILAI LANGSUNG DARI HALAMAN REKAP
// ---------------------------------------------------------------------
// Nilai ditulis ke sheet yang sama dengan menu Nilai Formatif & TP
// (DB_Nilai_Intra) dan menu Nilai Asesmen (DB_Nilai_STS), jadi perubahan
// di sini langsung terlihat di kedua menu itu, dan sebaliknya.
// Sesudah menulis, satu mata pelajaran milik siswa itu dihitung ulang dan
// dikirim balik, supaya rata-rata, nilai akhir, predikat, dan deskripsi di
// layar ikut berubah tanpa perlu memuat ulang seluruh rekap.
// =====================================================================

/** Memeriksa nilai dari layar. Kosong berarti menghapus isi sel. */
function _nilaiSah_(v) {
  if (v === null || v === undefined) return '';
  const s = v.toString().trim().replace(',', '.');
  if (s === '') return '';
  const n = Number(s);
  if (isNaN(n)) throw new Error('Nilai harus berupa angka.');
  if (n < 0 || n > 100) throw new Error('Nilai harus di antara 0 sampai 100.');
  return Math.round(n * 100) / 100;
}

/** Bulan untuk baris nilai yang baru dibuat dari halaman Rekap. */
function _bulanUntukBaris_(opsi, semester, tipe) {
  if (tipe === 'Bulanan') {
    const b = (opsi.bulan_akhir || '').toString().trim();
    if (urutanBulan[b]) return b;
  }
  return semester === 'Genap' ? 'Januari' : 'Juli';
}

/** Menghitung ulang satu mata pelajaran untuk satu siswa, persis seperti getRekapNilai_. */
function _hitungSatuSiswa_(kelas, mapel, nis, semester, tipe, bulanMulai, bulanAkhir) {
  const idxMulai = urutanBulan[bulanMulai] || 1, idxAkhir = urutanBulan[bulanAkhir] || 12;
  let mentah = { tps: {}, ag: '', an: '' };

  const intra = _baca_('DB_Nilai_Intra', 9);
  for (let i = 0; i < intra.length; i++) {
    const r = intra[i];
    if (_rapikan_(r[1]) !== _rapikan_(nis)) continue;
    if (_rapikan_(r[2]) !== _rapikan_(mapel)) continue;
    if (!_bulanMasuk_(r[8], tipe, idxMulai, idxAkhir)) continue;
    mentah.tps[r[3].toString().trim()] = { f1: r[4], f2: r[5], f3: r[6], sum: r[7] };
  }

  const sts = _baca_('DB_Nilai_STS', 5);
  for (let i = 0; i < sts.length; i++) {
    if (_rapikan_(sts[i][1]) !== _rapikan_(nis)) continue;
    if (_rapikan_(sts[i][2]) !== _rapikan_(mapel)) continue;
    mentah.ag = sts[i][3]; mentah.an = sts[i][4];
    break;
  }

  return _hitungMapel_(mentah, mapel, kelas, semester, getPengaturanHitung_(),
    _petaKkm_(), _petaTP_(), _petaKatrol_(), nis);
}

/**
 * Menyimpan satu nilai yang diubah langsung di tabel Rekap.
 * opsi: { email, kelas, mapel, nis, id_tp, sasaran, nilai,
 *         semester, tipe, bulan_mulai, bulan_akhir }
 * sasaran: 'F1' | 'F2' | 'F3' | 'SUM' | 'AG' | 'AN'
 */
function simpanNilaiRekap_(opsi) {
  const mapel = (opsi.mapel || '').toString().trim();
  if (!mapel) throw new Error('Mata pelajaran belum dipilih.');
  const kelas = (opsi.kelas || '').toString().trim();
  if (!kelas) throw new Error('Kelas belum dipilih.');
  const nis = (opsi.nis || '').toString().trim();
  if (!nis) throw new Error('Siswa tidak dikenal.');
  _wajibBolehMapel_(opsi.email, mapel);

  const sasaran = (opsi.sasaran || '').toString().toUpperCase();
  const nilai = _nilaiSah_(opsi.nilai);
  const semester = opsi.semester === 'Genap' ? 'Genap' : 'Ganjil';
  const tipe = opsi.tipe === 'Bulanan' ? 'Bulanan' : 'Semester';

  let kabar = '';
  if (sasaran === 'AG' || sasaran === 'AN') {
    const kolom = sasaran === 'AG' ? 4 : 5;
    kabar = _tulis_(function () {
      const sh = _ss_().getSheetByName('DB_Nilai_STS');
      if (!sh) throw new Error('Sheet DB_Nilai_STS tidak ditemukan.');
      const akhir = sh.getLastRow();
      const d = akhir > 1 ? sh.getRange(2, 1, akhir - 1, 5).getValues() : [];
      for (let i = 0; i < d.length; i++) {
        if (_rapikan_(d[i][1]) !== _rapikan_(nis)) continue;
        if (_rapikan_(d[i][2]) !== _rapikan_(mapel)) continue;
        sh.getRange(i + 2, kolom).setValue(nilai);
        return 'disimpan';
      }
      let baris = ['STS-' + Date.now(), nis, mapel, '', ''];
      baris[kolom - 1] = nilai;
      sh.appendRow(baris);
      return 'disimpan (baris baru)';
    });
  } else {
    const kolom = _KOLOM_INTRA[sasaran];
    if (kolom === undefined) throw new Error('Kolom yang diminta tidak dikenal.');
    const idTp = (opsi.id_tp || '').toString().trim();
    if (!idTp) throw new Error('Tujuan Pembelajaran belum dipilih.');
    const idxMulai = urutanBulan[opsi.bulan_mulai] || 1, idxAkhir = urutanBulan[opsi.bulan_akhir] || 12;
    const bulanBaru = _bulanUntukBaris_(opsi, semester, tipe);

    kabar = _tulis_(function () {
      const sh = _ss_().getSheetByName('DB_Nilai_Intra');
      if (!sh) throw new Error('Sheet DB_Nilai_Intra tidak ditemukan.');
      const d = _baca_('DB_Nilai_Intra', 9);
      let sasaranBaris = -1;
      for (let i = 0; i < d.length; i++) {
        const r = d[i];
        if (_rapikan_(r[1]) !== _rapikan_(nis)) continue;
        if (_rapikan_(r[2]) !== _rapikan_(mapel)) continue;
        if (_rapikan_(r[3]) !== _rapikan_(idTp)) continue;
        if (!_bulanMasuk_(r[8], tipe, idxMulai, idxAkhir)) continue;
        sasaranBaris = i + 2;       // baris terakhir yang cocok: itulah yang tampil di rekap
      }
      if (sasaranBaris > 0) {
        sh.getRange(sasaranBaris, kolom + 1).setValue(nilai);
        return 'disimpan';
      }
      if (nilai === '') return 'tidak ada yang perlu dihapus';
      let baris = ['NIL-' + Date.now(), nis, mapel, idTp, '', '', '', '', bulanBaru];
      baris[kolom] = nilai;
      sh.appendRow(baris);
      return 'disimpan pada bulan ' + bulanBaru;
    });
  }

  return {
    ok: true,
    pesan: 'Nilai ' + kabar + '.',
    nis: nis,
    hitung: _hitungSatuSiswa_(kelas, mapel, nis, semester, tipe, opsi.bulan_mulai, opsi.bulan_akhir)
  };
}

/**
 * Menghapus nilai dari menu Rekap.
 * sasaran 'TP'   : seluruh nilai TP tersebut (empat kolom sekaligus)
 * sasaran 'F1'..'SUM' : satu kolom saja pada TP tersebut
 * sasaran 'AG'/'AN'   : kolom asesmen mata pelajaran itu
 * hitungSaja = true -> hanya menghitung, tidak menghapus apa pun.
 */
function hapusNilaiRekap_(opsi) {
  const mapel = (opsi.mapel || '').toString().trim();
  if (!mapel) throw new Error('Mata pelajaran belum dipilih.');
  if (!opsi.kelas) throw new Error('Kelas belum dipilih.');
  _wajibBolehMapel_(opsi.email, mapel);
  const sasaran = (opsi.sasaran || '').toString().toUpperCase();

  if (sasaran === 'AG' || sasaran === 'AN') {
    const kolom = sasaran === 'AG' ? 4 : 5;     // kolom 4 = Ganjil, 5 = Genap
    const nis = _nisKelas_(opsi.kelas);
    const d = _baca_('DB_Nilai_STS', 5);
    let kena = [];
    for (let i = 0; i < d.length; i++) {
      if (!nis[_rapikan_(d[i][1])]) continue;
      if (_rapikan_(d[i][2]) !== _rapikan_(mapel)) continue;
      if (d[i][kolom - 1] === '' || d[i][kolom - 1] === null) continue;
      kena.push(i + 2);
    }
    if (opsi.hitungSaja) return { jumlah: kena.length };
    if (kena.length === 0) throw new Error('Tidak ada nilai yang cocok untuk dihapus.');
    const pesan = _tulis_(function () {
      const sh = _ss_().getSheetByName('DB_Nilai_STS');
      kena.forEach(b => sh.getRange(b, kolom).setValue(''));
      return kena.length + ' nilai ' + (sasaran === 'AG' ? LABEL_ASESMEN.ganjil.panjang : LABEL_ASESMEN.genap.panjang) + ' pada ' + mapel + ' dihapus.';
    });
    return { ok: true, pesan: pesan, jumlah: kena.length };
  }

  if (!opsi.id_tp) throw new Error('Tujuan Pembelajaran belum dipilih.');
  const cocok = _cariBarisIntra_(opsi.kelas, mapel, opsi.id_tp, opsi.tipe, opsi.bulan_mulai, opsi.bulan_akhir);

  if (sasaran === 'TP') {
    if (opsi.hitungSaja) return { jumlah: cocok.length };
    if (cocok.length === 0) throw new Error('Tidak ada nilai yang cocok untuk dihapus.');
    const pesan = _tulis_(function () {
      const sh = _ss_().getSheetByName('DB_Nilai_Intra');
      cocok.map(x => x.baris).sort((a, b) => b - a).forEach(b => sh.deleteRow(b));
      return 'Seluruh nilai TP ' + opsi.id_tp + ' pada ' + mapel + ' dihapus (' + cocok.length + ' baris).';
    });
    return { ok: true, pesan: pesan, jumlah: cocok.length };
  }

  const kolom = _KOLOM_INTRA[sasaran];
  if (!kolom) throw new Error('Kolom yang diminta tidak dikenal.');
  const kena = cocok.filter(x => x.isi[kolom] !== '' && x.isi[kolom] !== null);
  if (opsi.hitungSaja) return { jumlah: kena.length };
  if (kena.length === 0) throw new Error('Kolom ini memang sudah kosong.');

  const pesan = _tulis_(function () {
    const sh = _ss_().getSheetByName('DB_Nilai_Intra');
    kena.forEach(x => sh.getRange(x.baris, kolom + 1).setValue(''));
    // Baris yang jadi kosong seluruhnya ikut dibuang agar sheet tetap bersih
    let kosong = [];
    kena.forEach(x => {
      const salinan = x.isi.slice(); salinan[kolom] = '';
      if (!_adaIsi_(salinan)) kosong.push(x.baris);
    });
    kosong.sort((a, b) => b - a).forEach(b => sh.deleteRow(b));
    return kena.length + ' nilai pada kolom ' + sasaran + ' TP ' + opsi.id_tp + ' dihapus'
      + (kosong.length ? ', ' + kosong.length + ' baris kosong ikut dibersihkan' : '') + '.';
  });
  return { ok: true, pesan: pesan, jumlah: kena.length };
}

/**
 * Memindahkan nilai formatif/sumatif yang salah input ke TP dan/atau bulan lain.
 * Bulan menentukan semester, jadi memindah Juli ke Januari sekaligus
 * memindahkan nilai dari semester Ganjil ke Genap.
 */
function pindahNilaiFormatif_(opsi) {
  const mapel = (opsi.mapel || '').toString().trim();
  if (!mapel) throw new Error('Mata pelajaran belum dipilih.');
  if (!opsi.kelas) throw new Error('Kelas belum dipilih.');
  _wajibBolehMapel_(opsi.email, mapel);

  const tpAsal = (opsi.tp_asal || '').toString().trim();
  const bulanAsal = (opsi.bulan_asal || '').toString().trim();
  const tpTujuan = (opsi.tp_tujuan || '').toString().trim() || tpAsal;
  const bulanTujuan = (opsi.bulan_tujuan || '').toString().trim() || bulanAsal;
  if (!tpAsal || !bulanAsal) throw new Error('TP dan bulan asal harus diisi.');
  if (!urutanBulan[bulanAsal] || !urutanBulan[bulanTujuan]) throw new Error('Nama bulan tidak dikenal.');
  if (_rapikan_(tpAsal) === _rapikan_(tpTujuan) && _rapikan_(bulanAsal) === _rapikan_(bulanTujuan)) {
    throw new Error('Asal dan tujuan sama persis, tidak ada yang perlu dipindah.');
  }

  const sumber = _cariBarisIntra_(opsi.kelas, mapel, tpAsal, 'Bulanan', bulanAsal, bulanAsal);
  if (sumber.length === 0) throw new Error('Tidak ada nilai pada TP ' + tpAsal + ' bulan ' + bulanAsal + ' untuk kelas ini.');

  // Petakan baris tujuan yang sudah ada, untuk mendeteksi tabrakan
  const nis = _nisKelas_(opsi.kelas);
  const semua = _baca_('DB_Nilai_Intra', 9);
  let petaTujuan = {};
  for (let i = 0; i < semua.length; i++) {
    const r = semua[i];
    if (!nis[_rapikan_(r[1])]) continue;
    if (_rapikan_(r[2]) !== _rapikan_(mapel)) continue;
    if (_rapikan_(r[3]) !== _rapikan_(tpTujuan)) continue;
    if (_rapikan_(r[8]) !== _rapikan_(bulanTujuan)) continue;
    petaTujuan[_rapikan_(r[1])] = { baris: i + 2, isi: r };
  }

  let bentrok = sumber.filter(x => {
    const t = petaTujuan[_rapikan_(x.isi[1])];
    return t && t.baris !== x.baris && _adaIsi_(t.isi);
  });
  if (opsi.hitungSaja) return { jumlah: sumber.length, bentrok: bentrok.length };
  if (bentrok.length > 0 && !opsi.timpa) {
    throw new Error(bentrok.length + ' siswa sudah punya nilai di TP ' + tpTujuan + ' bulan ' + bulanTujuan
      + '. Centang "timpa nilai yang sudah ada" bila memang ingin diganti.');
  }

  const pesan = _tulis_(function () {
    const sh = _ss_().getSheetByName('DB_Nilai_Intra');
    let pindah = 0, ditimpa = 0, hapus = [];
    sumber.forEach(x => {
      const t = petaTujuan[_rapikan_(x.isi[1])];
      if (t && t.baris !== x.baris) {
        // Sudah ada baris tujuan: isinya diganti, baris asal dibuang
        sh.getRange(t.baris, 5, 1, 4).setValues([[x.isi[4], x.isi[5], x.isi[6], x.isi[7]]]);
        hapus.push(x.baris); ditimpa++;
      } else {
        sh.getRange(x.baris, 4).setValue(tpTujuan);
        sh.getRange(x.baris, 9).setValue(bulanTujuan);
        pindah++;
      }
    });
    hapus.sort((a, b) => b - a).forEach(b => sh.deleteRow(b));
    return (pindah + ditimpa) + ' nilai dipindah ke TP ' + tpTujuan + ' bulan ' + bulanTujuan
      + (ditimpa ? ' (' + ditimpa + ' menimpa nilai lama)' : '') + '.';
  });
  return { ok: true, pesan: pesan };
}

/** Memindahkan atau menukar nilai antara kolom asesmen Ganjil dan Genap. */
function pindahNilaiAsesmen_(opsi) {
  const mapel = (opsi.mapel || '').toString().trim();
  if (!mapel) throw new Error('Mata pelajaran belum dipilih.');
  if (!opsi.kelas) throw new Error('Kelas belum dipilih.');
  _wajibBolehMapel_(opsi.email, mapel);

  const dari = (opsi.dari || 'AG').toString().toUpperCase();
  const ke = (opsi.ke || 'AN').toString().toUpperCase();
  const tukar = opsi.mode === 'TUKAR';
  if (!tukar && dari === ke) throw new Error('Kolom asal dan tujuan sama.');

  const kolDari = dari === 'AG' ? 4 : 5;
  const kolKe = ke === 'AG' ? 4 : 5;
  const nis = _nisKelas_(opsi.kelas);
  const d = _baca_('DB_Nilai_STS', 5);

  let kena = [];
  for (let i = 0; i < d.length; i++) {
    if (!nis[_rapikan_(d[i][1])]) continue;
    if (_rapikan_(d[i][2]) !== _rapikan_(mapel)) continue;
    const a = d[i][kolDari - 1], b = d[i][kolKe - 1];
    const adaA = a !== '' && a !== null, adaB = b !== '' && b !== null;
    if (tukar ? (adaA || adaB) : adaA) kena.push({ baris: i + 2, a: a, b: b, bentrok: !tukar && adaB });
  }
  const bentrok = kena.filter(x => x.bentrok).length;
  if (opsi.hitungSaja) return { jumlah: kena.length, bentrok: bentrok };
  if (kena.length === 0) throw new Error('Tidak ada nilai yang bisa dipindah pada mapel dan kelas ini.');
  if (bentrok > 0 && !opsi.timpa) {
    throw new Error(bentrok + ' siswa sudah punya nilai di kolom tujuan. Centang "timpa nilai yang sudah ada" bila memang ingin diganti.');
  }

  const nama = k => k === 'AG' ? LABEL_ASESMEN.ganjil.panjang : LABEL_ASESMEN.genap.panjang;
  const pesan = _tulis_(function () {
    const sh = _ss_().getSheetByName('DB_Nilai_STS');
    kena.forEach(x => {
      if (tukar) {
        sh.getRange(x.baris, kolDari).setValue(x.b);
        sh.getRange(x.baris, kolKe).setValue(x.a);
      } else {
        sh.getRange(x.baris, kolKe).setValue(x.a);
        sh.getRange(x.baris, kolDari).setValue('');
      }
    });
    return tukar
      ? kena.length + ' nilai ditukar antara ' + nama(dari) + ' dan ' + nama(ke) + ' pada ' + mapel + '.'
      : kena.length + ' nilai dipindah dari ' + nama(dari) + ' ke ' + nama(ke) + ' pada ' + mapel + '.';
  });
  return { ok: true, pesan: pesan };
}

// ==========================================
// MASSAL PRESENSI & CATATAN
// ==========================================
function getDataPresensiKelas_(kelasFilter, bulanFilter) {
  const siswaList = _siswaKelas_(kelasFilter);
  const bulan = bulanFilter.toString().trim();
  const dataPresensi = _baca_('DB_Presensi', 6);
  let existingData = {};
  for (let i = 0; i < dataPresensi.length; i++) {
    const r = dataPresensi[i];
    if (r[2].toString().trim() !== bulan) continue;
    existingData[r[1].toString().trim()] = { sakit: r[3], izin: r[4], alpa: r[5] };
  }
  return { siswa: siswaList, presensi: existingData };
}

function simpanPresensiMassal_(dataArray) {
  const pesan = _tulis_(function () {
    const sheet = _ss_().getSheetByName('DB_Presensi');
    const barisAkhir = sheet.getLastRow();
    const values = barisAkhir > 1 ? sheet.getRange(2, 1, barisAkhir - 1, 6).getValues() : [];
    let peta = {};
    for (let i = 0; i < values.length; i++) peta[_k_(values[i][1], values[i][2])] = i;

    let barisBaru = []; let stamp = Date.now(); let updateCount = 0; let idxMin = -1, idxMaks = -1;
    dataArray.forEach(row => {
      const key = _k_(row.nis, row.bulan);
      const idx = peta[key];
      if (idx !== undefined) {
        values[idx][3] = row.sakit; values[idx][4] = row.izin; values[idx][5] = row.alpa;
        if (idxMin === -1 || idx < idxMin) idxMin = idx;
        if (idx > idxMaks) idxMaks = idx;
        updateCount++;
      } else {
        barisBaru.push(['PRE-' + (stamp++), row.nis, row.bulan, row.sakit, row.izin, row.alpa]);
      }
    });

    if (idxMin !== -1) {
      const blok = values.slice(idxMin, idxMaks + 1).map(r => [r[3], r[4], r[5]]);
      sheet.getRange(2 + idxMin, 4, blok.length, 3).setValues(blok);
    }
    if (barisBaru.length > 0) sheet.getRange(barisAkhir + 1, 1, barisBaru.length, 6).setValues(barisBaru);
    return updateCount + ' diperbarui, ' + barisBaru.length + ' ditambahkan.';
  });
  return { ok: true, pesan: pesan };
}

function getDataCatatanKelas_(kelasFilter, bulanFilter) {
  const siswaList = _siswaKelas_(kelasFilter);
  const bulan = bulanFilter.toString().trim();
  const dataCatatan = _baca_('DB_Catatan_Wali', 4);
  let existingData = {};
  for (let i = 0; i < dataCatatan.length; i++) {
    const r = dataCatatan[i];
    if (r[2].toString().trim() !== bulan) continue;
    existingData[r[1].toString().trim()] = r[3];
  }
  return { siswa: siswaList, catatan: existingData };
}

function simpanCatatanMassal_(dataArray) {
  const pesan = _tulis_(function () {
    const sheet = _ss_().getSheetByName('DB_Catatan_Wali');
    const barisAkhir = sheet.getLastRow();
    const values = barisAkhir > 1 ? sheet.getRange(2, 1, barisAkhir - 1, 4).getValues() : [];
    let peta = {};
    for (let i = 0; i < values.length; i++) peta[_k_(values[i][1], values[i][2])] = i;

    let barisBaru = []; let stamp = Date.now(); let updateCount = 0; let idxMin = -1, idxMaks = -1;
    dataArray.forEach(row => {
      const key = _k_(row.nis, row.bulan);
      const idx = peta[key];
      if (idx !== undefined) {
        values[idx][3] = row.catatan;
        if (idxMin === -1 || idx < idxMin) idxMin = idx;
        if (idx > idxMaks) idxMaks = idx;
        updateCount++;
      } else {
        barisBaru.push(['CAT-' + (stamp++), row.nis, row.bulan, row.catatan]);
      }
    });

    if (idxMin !== -1) {
      const blok = values.slice(idxMin, idxMaks + 1).map(r => [r[3]]);
      sheet.getRange(2 + idxMin, 4, blok.length, 1).setValues(blok);
    }
    if (barisBaru.length > 0) sheet.getRange(barisAkhir + 1, 1, barisBaru.length, 4).setValues(barisBaru);
    return updateCount + ' diperbarui, ' + barisBaru.length + ' ditambahkan.';
  });
  return { ok: true, pesan: pesan };
}

// ==========================================
// NILAI INTRA
// ==========================================
function getDataUntukFormNilai_(kelasFilter, namaMapelFilter, tpFilter, bulanFilter) {
  const hasilSiswa = _siswaKelas_(kelasFilter);
  const mapel = namaMapelFilter.toString().trim();
  const tp = tpFilter.toString().trim();
  const bulan = bulanFilter.toString().trim();

  const dataNilai = _baca_('DB_Nilai_Intra', 9);
  let existingGrades = {};
  for (let i = 0; i < dataNilai.length; i++) {
    const r = dataNilai[i];
    // Cek kolom termurah lebih dulu supaya sebagian besar baris langsung dilewati
    if (r[3].toString().trim() !== tp) continue;
    if (r[8].toString().trim() !== bulan) continue;
    if (r[2].toString().trim() !== mapel) continue;
    existingGrades[r[1].toString().trim()] = { f1: r[4], f2: r[5], f3: r[6], sum: r[7] };
  }
  return { siswa: hasilSiswa, tp: [{ id_tp: tpFilter }], grades: existingGrades };
}

function simpanNilaiIntraMasal_(dataArray) {
  const pesan = _tulis_(function () {
    const sheet = _ss_().getSheetByName('DB_Nilai_Intra');
    const barisAkhir = sheet.getLastRow();
    const values = barisAkhir > 1 ? sheet.getRange(2, 1, barisAkhir - 1, 9).getValues() : [];

    let peta = {};
    for (let i = 0; i < values.length; i++) peta[_k_(values[i][1], values[i][2], values[i][3], values[i][8])] = i;

    let groupedData = {};
    dataArray.forEach(item => {
      const key = _k_(item.nis, item.id_mapel, item.id_tp, item.bulan);
      if (!groupedData[key]) groupedData[key] = { nis: item.nis, nama_mapel: item.id_mapel, id_tp: item.id_tp, bulan: item.bulan, f1: '', f2: '', f3: '', sum: '' };
      groupedData[key][item.jenis] = item.nilai;
    });

    let barisBaru = []; let stamp = Date.now(); let updateCount = 0;
    let idxMin = -1, idxMaks = -1;
    for (let key in groupedData) {
      const row = groupedData[key];
      const idx = peta[key];
      if (idx !== undefined) {
        values[idx][4] = row.f1; values[idx][5] = row.f2; values[idx][6] = row.f3; values[idx][7] = row.sum;
        if (idxMin === -1 || idx < idxMin) idxMin = idx;
        if (idx > idxMaks) idxMaks = idx;
        updateCount++;
      } else {
        barisBaru.push(['NIL-' + (stamp++), row.nis, row.nama_mapel, row.id_tp, row.f1, row.f2, row.f3, row.sum, row.bulan]);
      }
    }

    // SATU kali tulis untuk semua pembaruan (dulu: satu panggilan API per siswa)
    if (idxMin !== -1) {
      const blok = values.slice(idxMin, idxMaks + 1).map(r => [r[4], r[5], r[6], r[7]]);
      sheet.getRange(2 + idxMin, 5, blok.length, 4).setValues(blok);
    }
    if (barisBaru.length > 0) sheet.getRange(barisAkhir + 1, 1, barisBaru.length, 9).setValues(barisBaru);
    return updateCount + ' data diperbarui, ' + barisBaru.length + ' ditambahkan.';
  });
  return { ok: true, pesan: pesan };
}

// ==========================================
// NILAI STS & SAS
// ==========================================
function getDataUntukFormSts_(kelasFilter, namaMapelFilter) {
  const ss = _ss_();
  let sheet = ss.getSheetByName('DB_Nilai_STS');
  if (!sheet) { sheet = ss.insertSheet('DB_Nilai_STS'); sheet.appendRow(['ID', 'NIS', 'Mapel', LABEL_ASESMEN.ganjil.panjang, LABEL_ASESMEN.genap.panjang]); SpreadsheetApp.flush(); }
  else {
    // Sheet lama masih berjudul STS / SAS. Judulnya saja yang diperbarui;
    // isinya tidak dipindah, karena posisi kolomnya memang sudah benar.
    const judul = sheet.getRange(1, 4, 1, 2).getValues()[0];
    if (judul[0].toString().trim().toUpperCase() === 'STS') {
      sheet.getRange(1, 4, 1, 2).setValues([[LABEL_ASESMEN.ganjil.panjang, LABEL_ASESMEN.genap.panjang]]);
    }
  }
  const hasilSiswa = _siswaKelas_(kelasFilter);
  const mapel = namaMapelFilter.toString().trim();
  const dataNilai = _baca_('DB_Nilai_STS', 5);
  let existingGrades = {};
  for (let i = 0; i < dataNilai.length; i++) {
    const r = dataNilai[i];
    if (r[2].toString().trim() !== mapel) continue;
    existingGrades[r[1].toString().trim()] = { sts: r[3], sas: r[4] };
  }
  return { siswa: hasilSiswa, grades: existingGrades };
}

function simpanNilaiStsMasal_(dataArray) {
  const pesan = _tulis_(function () {
    const sheet = _ss_().getSheetByName('DB_Nilai_STS');
    const barisAkhir = sheet.getLastRow();
    const values = barisAkhir > 1 ? sheet.getRange(2, 1, barisAkhir - 1, 5).getValues() : [];
    let peta = {};
    for (let i = 0; i < values.length; i++) peta[_k_(values[i][1], values[i][2])] = i;

    let groupedData = {};
    dataArray.forEach(item => {
      const key = _k_(item.nis, item.id_mapel);
      if (!groupedData[key]) groupedData[key] = { nis: item.nis, nama_mapel: item.id_mapel, sts: '', sas: '' };
      groupedData[key][item.jenis] = item.nilai;
    });

    let barisBaru = []; let stamp = Date.now(); let updateCount = 0; let idxMin = -1, idxMaks = -1;
    for (let key in groupedData) {
      const row = groupedData[key];
      const idx = peta[key];
      if (idx !== undefined) {
        values[idx][3] = row.sts; values[idx][4] = row.sas;
        if (idxMin === -1 || idx < idxMin) idxMin = idx;
        if (idx > idxMaks) idxMaks = idx;
        updateCount++;
      } else {
        barisBaru.push(['STS-' + (stamp++), row.nis, row.nama_mapel, row.sts, row.sas]);
      }
    }

    if (idxMin !== -1) {
      const blok = values.slice(idxMin, idxMaks + 1).map(r => [r[3], r[4]]);
      sheet.getRange(2 + idxMin, 4, blok.length, 2).setValues(blok);
    }
    if (barisBaru.length > 0) sheet.getRange(barisAkhir + 1, 1, barisBaru.length, 5).setValues(barisBaru);
    return updateCount + ' diperbarui, ' + barisBaru.length + ' ditambahkan.';
  });
  return { ok: true, pesan: pesan };
}

// ==========================================
// KELAS 9 (PRAKTEK & US)
// ==========================================
function getDataUntukFormK9_(kelasFilter, namaMapelFilter, tipe) {
  const ss = _ss_();
  let sheet = ss.getSheetByName('DB_Nilai_K9');
  if (!sheet) { sheet = ss.insertSheet('DB_Nilai_K9'); sheet.appendRow(['ID', 'NIS', 'Mapel', 'Tipe', 'Nilai']); SpreadsheetApp.flush(); }
  const hasilSiswa = _siswaKelas_(kelasFilter);
  const mapel = namaMapelFilter.toString().trim();
  const dataNilai = _baca_('DB_Nilai_K9', 5);
  let existingGrades = {};
  for (let i = 0; i < dataNilai.length; i++) {
    const r = dataNilai[i];
    if (r[3] !== tipe) continue;
    if (r[2].toString().trim() !== mapel) continue;
    existingGrades[r[1].toString().trim()] = r[4];
  }
  return { siswa: hasilSiswa, grades: existingGrades };
}

function simpanK9Masal_(dataArray) {
  const pesan = _tulis_(function () {
    const sheet = _ss_().getSheetByName('DB_Nilai_K9');
    const barisAkhir = sheet.getLastRow();
    const values = barisAkhir > 1 ? sheet.getRange(2, 1, barisAkhir - 1, 5).getValues() : [];
    let peta = {};
    for (let i = 0; i < values.length; i++) peta[_k_(values[i][1], values[i][2], values[i][3])] = i;

    let barisBaru = []; let stamp = Date.now(); let updateCount = 0; let idxMin = -1, idxMaks = -1;
    dataArray.forEach(item => {
      const key = _k_(item.nis, item.id_mapel, item.tipe);
      const idx = peta[key];
      if (idx !== undefined) {
        values[idx][4] = item.nilai;
        if (idxMin === -1 || idx < idxMin) idxMin = idx;
        if (idx > idxMaks) idxMaks = idx;
        updateCount++;
      } else {
        barisBaru.push(['K9-' + (stamp++), item.nis, item.id_mapel, item.tipe, item.nilai]);
      }
    });

    if (idxMin !== -1) {
      const blok = values.slice(idxMin, idxMaks + 1).map(r => [r[4]]);
      sheet.getRange(2 + idxMin, 5, blok.length, 1).setValues(blok);
    }
    if (barisBaru.length > 0) sheet.getRange(barisAkhir + 1, 1, barisBaru.length, 5).setValues(barisBaru);
    return updateCount + ' diperbarui, ' + barisBaru.length + ' ditambahkan.';
  });
  return { ok: true, pesan: pesan };
}

// ==========================================
// NILAI EKSKUL (GRID KELAS)
// ==========================================
function getDataUntukFormEkstra_(kelasFilter, namaEkskulFilter, bulanFilter) {
  const hasilSiswa = _siswaKelas_(kelasFilter);
  const ekskul = namaEkskulFilter.toString().trim();
  const bulan = bulanFilter.toString().trim();
  const dataNilai = _baca_('DB_Nilai_Ekstra', 6);
  let existingGrades = {};
  for (let i = 0; i < dataNilai.length; i++) {
    const r = dataNilai[i];
    if (r[5].toString().trim() !== bulan) continue;
    if (r[2].toString().trim() !== ekskul) continue;
    existingGrades[r[1].toString().trim()] = { predikat: r[3], ket: r[4] };
  }
  return { siswa: hasilSiswa, grades: existingGrades };
}

function simpanNilaiEkstraGrid_(dataArray) {
  const pesan = _tulis_(function () {
    const sheet = _ss_().getSheetByName('DB_Nilai_Ekstra');
    const barisAkhir = sheet.getLastRow();
    const values = barisAkhir > 1 ? sheet.getRange(2, 1, barisAkhir - 1, 6).getValues() : [];
    let peta = {};
    for (let i = 0; i < values.length; i++) peta[_k_(values[i][1], values[i][2], values[i][5])] = i;

    let barisBaru = []; let stamp = Date.now(); let updateCount = 0; let idxMin = -1, idxMaks = -1;
    dataArray.forEach(row => {
      const key = _k_(row.nis, row.nama_ekskul, row.bulan);
      const idx = peta[key];
      if (idx !== undefined) {
        values[idx][3] = row.predikat; values[idx][4] = row.keterangan;
        if (idxMin === -1 || idx < idxMin) idxMin = idx;
        if (idx > idxMaks) idxMaks = idx;
        updateCount++;
      } else {
        barisBaru.push(['NEKS-' + (stamp++), row.nis, row.nama_ekskul, row.predikat, row.keterangan, row.bulan]);
      }
    });

    if (idxMin !== -1) {
      const blok = values.slice(idxMin, idxMaks + 1).map(r => [r[3], r[4]]);
      sheet.getRange(2 + idxMin, 4, blok.length, 2).setValues(blok);
    }
    if (barisBaru.length > 0) sheet.getRange(barisAkhir + 1, 1, barisBaru.length, 6).setValues(barisBaru);
    return updateCount + ' diperbarui, ' + barisBaru.length + ' ditambahkan.';
  });
  return { ok: true, pesan: pesan };
}

// ==========================================
// DASHBOARD, PENGATURAN & BACKUP
// ==========================================
function getDashboardData_() {
  const dari = _cacheAmbil_('dash');
  if (dari) return dari;

  const ss = _ss_();
  let sheetSiswa = ss.getSheetByName('DB_Siswa'); let totalSiswa = sheetSiswa ? Math.max(0, sheetSiswa.getLastRow() - 1) : 0;
  let jumlahRombel = 0; if (sheetSiswa && totalSiswa > 0) { jumlahRombel = [...new Set(sheetSiswa.getRange(2, 4, totalSiswa, 1).getValues().map(r => r[0]).filter(k => k))].length; }
  let sheetGuru = ss.getSheetByName('DB_Guru'); let guruIntra = 0; let guruEkstra = 0;
  if (sheetGuru && sheetGuru.getLastRow() > 1) { let tipeGuruData = sheetGuru.getRange(2, 3, sheetGuru.getLastRow() - 1, 1).getValues(); guruIntra = tipeGuruData.filter(r => r[0] === 'Intrakurikuler').length; guruEkstra = tipeGuruData.filter(r => r[0] === 'Ekstrakurikuler').length; }
  let totalMapelIntra = ss.getSheetByName('DB_Mapel') ? Math.max(0, ss.getSheetByName('DB_Mapel').getLastRow() - 1) : 0;
  let totalMapelEkstra = ss.getSheetByName('DB_Ekskul') ? Math.max(0, ss.getSheetByName('DB_Ekskul').getLastRow() - 1) : 0;

  const hasil = { siswa: totalSiswa, guruIntra: guruIntra, guruEkstra: guruEkstra, rombel: jumlahRombel, mapelIntra: totalMapelIntra, mapelEkstra: totalMapelEkstra };
  _cacheSimpan_('dash', hasil);
  return hasil;
}

/** BARU: dibaca saat halaman Pengaturan dibuka, supaya isian lama muncul kembali. */
/** Tahun ajaran berjalan, dipakai bila belum diisi di Pengaturan. Tahun ajaran dimulai Juli. */
function _tahunAjaranBerjalan_() {
  const d = new Date(), t = d.getFullYear();
  return d.getMonth() >= 6 ? (t + '/' + (t + 1)) : ((t - 1) + '/' + t);
}

function getPengaturanRapor_() {
  const sheet = _ss_().getSheetByName('DB_Pengaturan');
  if (!sheet) return {};
  const data = sheet.getDataRange().getValues(); let p = {};
  for (let i = 1; i < data.length; i++) p[data[i][0]] = data[i][1];

  let tgl = '';
  if (p['Tanggal_Cetak']) {
    try { tgl = Utilities.formatDate(new Date(p['Tanggal_Cetak']), 'Asia/Jakarta', 'yyyy-MM-dd'); }
    catch (e) { tgl = p['Tanggal_Cetak'].toString(); }
  }
  return {
    nama_sekolah: p['Nama_Sekolah'] || 'SMP Kristen 1 YPK',
    alamat_sekolah: p['Alamat_Sekolah'] || '',
    tahun_ajaran: p['Tahun_Ajaran'] || _tahunAjaranBerjalan_(),
    fase: p['Fase'] || 'D',
    kop_rapor: p['Kop_Rapor'] === 'YA' ? 'YA' : 'TIDAK',
    login_judul: p['Login_Judul'] || '',
    login_subjudul: p['Login_Subjudul'] || '',
    login_agenda: p['Login_Agenda'] === 'TIDAK' ? 'TIDAK' : 'YA',
    login_gelap: _num_(p['Login_Gelap'], 45),
    deskripsi_ai: p['Deskripsi_AI'] === 'YA' ? 'YA' : 'TIDAK',
    gemini_key_1: '', gemini_key_2: '', gemini_key_3: '',
    gemini_key_1_aktif: p['Gemini_Key_1_Aktif'] === 'TIDAK' ? 'TIDAK' : 'YA',
    gemini_key_2_aktif: p['Gemini_Key_2_Aktif'] === 'TIDAK' ? 'TIDAK' : 'YA',
    gemini_key_3_aktif: p['Gemini_Key_3_Aktif'] === 'TIDAK' ? 'TIDAK' : 'YA',
    gemini_key_terisi: [1, 2, 3].map(i =>
      ((p['Gemini_Key_' + i] || '').toString().trim() || (i === 1 ? (p['Gemini_Key'] || '').toString().trim() : '')) !== ''),
    gemini_model: p['Gemini_Model'] || _AI_MODEL_BAWAAN,
    deskripsi_maks: _num_(p['Deskripsi_Maks'], _AI_MAKS_BAWAAN),
    sekolah_rapor: p['Sekolah_Rapor'] || '',
    alamat_rapor: p['Alamat_Rapor'] || '',
    nama_yayasan: p['Nama_Yayasan'] || '',
    nama_sekolah_singkat: p['Nama_Sekolah_Singkat'] || '',
    akreditasi: p['Akreditasi'] || '',
    nss: p['NSS'] || '',
    npsn: p['NPSN'] || '',
    telepon: p['Telepon'] || '',
    email_sekolah: p['Email_Sekolah'] || '',
    tempat_cetak: p['Tempat_Cetak'] || '',
    tanggal_cetak: tgl,
    nama_kepsek: p['Nama_Kepsek'] || '',
    nip_kepsek: p['NIP_Kepsek'] || '',
    url_logo: p['URL_Logo'] || '',
    url_ttd_kepsek: p['URL_TTD_Kepsek'] || '',
    url_stempel: p['URL_Stempel'] || '',
    status_akses_ortu: p['Status_Akses_Ortu'] || 'TUTUP',

    // Ukuran & posisi gambar (px). Geser X/Y boleh bernilai negatif.
    logo_tinggi: _num_(p['Logo_Tinggi'], 85), logo_x: _num_(p['Logo_X'], 0), logo_y: _num_(p['Logo_Y'], 0),
    ttd_tinggi: _num_(p['TTD_Tinggi'], 70), ttd_x: _num_(p['TTD_X'], -60), ttd_y: _num_(p['TTD_Y'], 10),
    stempel_tinggi: _num_(p['Stempel_Tinggi'], 80), stempel_x: _num_(p['Stempel_X'], 0), stempel_y: _num_(p['Stempel_Y'], 0),
    ttdwali_tinggi: _num_(p['TTDWali_Tinggi'], 70), ttdwali_x: _num_(p['TTDWali_X'], 0), ttdwali_y: _num_(p['TTDWali_Y'], 0),

    // Rumus nilai akhir: bobot persen tiap komponen, totalnya harus 100.
    bobot_f: _num_(p['Bobot_F'], BOBOT_BAWAAN.F),
    bobot_s: _num_(p['Bobot_S'], BOBOT_BAWAAN.S),
    bobot_a: _num_(p['Bobot_A'], BOBOT_BAWAAN.A),

    // Katrol = batas bawah nilai. Mode: MATI, KKM (ikut KKM mapel), ANGKA.
    katrol_f_mode: p['Katrol_F_Mode'] || 'MATI', katrol_f_nilai: _num_(p['Katrol_F_Nilai'], KKM_BAWAAN),
    katrol_s_mode: p['Katrol_S_Mode'] || 'MATI', katrol_s_nilai: _num_(p['Katrol_S_Nilai'], KKM_BAWAAN),
    katrol_ag_mode: p['Katrol_AG_Mode'] || 'MATI', katrol_ag_nilai: _num_(p['Katrol_AG_Nilai'], KKM_BAWAAN),
    katrol_an_mode: p['Katrol_AN_Mode'] || 'MATI', katrol_an_nilai: _num_(p['Katrol_AN_Nilai'], KKM_BAWAAN),

    kkm_default: _num_(p['KKM_Default'], KKM_BAWAAN),
    deskripsi_otomatis: p['Deskripsi_Otomatis'] || 'YA'
  };
}

/** Pengaturan hitung saja, dipakai mesin nilai. Di-cache karena sering dibaca. */
function getPengaturanHitung_() {
  const dari = _cacheAmbil_('hitung');
  if (dari) return dari;
  const p = getPengaturanRapor_();
  const hasil = {
    bobot: { F: p.bobot_f, S: p.bobot_s, A: p.bobot_a },
    katrol: {
      F: { mode: p.katrol_f_mode, nilai: p.katrol_f_nilai },
      S: { mode: p.katrol_s_mode, nilai: p.katrol_s_nilai },
      AG: { mode: p.katrol_ag_mode, nilai: p.katrol_ag_nilai },
      AN: { mode: p.katrol_an_mode, nilai: p.katrol_an_nilai }
    },
    kkmDefault: p.kkm_default,
    deskripsiOtomatis: p.deskripsi_otomatis === 'YA'
  };
  _cacheSimpan_('hitung', hasil);
  return hasil;
}

/** Hanya menerima tiga mode katrol yang dikenal. */
function _mode_(v) {
  const m = (v || 'MATI').toString().toUpperCase();
  return ['MATI', 'KKM', 'ANGKA'].indexOf(m) === -1 ? 'MATI' : m;
}

function simpanPengaturanRapor_(data) {
  // Bobot diperiksa lebih dulu supaya pengaturan tidak tersimpan separuh jalan.
  const bF = _num_(data.bobot_f, BOBOT_BAWAAN.F);
  const bS = _num_(data.bobot_s, BOBOT_BAWAAN.S);
  const bA = _num_(data.bobot_a, BOBOT_BAWAAN.A);
  if ([bF, bS, bA].some(x => x < 0 || x > 100)) throw new Error('Bobot tiap komponen harus antara 0 dan 100.');
  if (bF + bS + bA !== 100) throw new Error('Total bobot rumus harus tepat 100%. Saat ini ' + (bF + bS + bA) + '%.');

  const pesan = _tulis_(function () {
    const ss = _ss_(); let sheet = ss.getSheetByName('DB_Pengaturan');
    if (!sheet) { sheet = ss.insertSheet('DB_Pengaturan'); sheet.appendRow(['Kunci', 'Nilai']); }
    // Nilai lama disimpan dulu: API Key yang dibiarkan kosong di layar jangan sampai terhapus
    let lama = {};
    if (sheet.getLastRow() > 1) {
      sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues().forEach(r => { lama[r[0]] = r[1]; });
      sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).clearContent();
    }
    const pengaturanKeys = [['Nama_Sekolah', data.nama_sekolah], ['Alamat_Sekolah', data.alamat_sekolah], ['Tahun_Ajaran', data.tahun_ajaran || _tahunAjaranBerjalan_()], ['Fase', data.fase || 'D'],
    ['Kop_Rapor', data.kop_rapor === 'YA' ? 'YA' : 'TIDAK'],
    ['Login_Judul', (data.login_judul || '').toString().trim()],
    ['Login_Subjudul', (data.login_subjudul || '').toString().trim()],
    ['Login_Agenda', data.login_agenda === 'TIDAK' ? 'TIDAK' : 'YA'],
    ['Login_Gelap', Math.max(0, Math.min(90, _num_(data.login_gelap, 45)))],
    ['Deskripsi_AI', data.deskripsi_ai === 'YA' ? 'YA' : 'TIDAK'],
    ['Gemini_Key_1', (data.gemini_key_1 || '').toString().trim() || (lama['Gemini_Key_1'] || lama['Gemini_Key'] || '')],
    ['Gemini_Key_2', (data.gemini_key_2 || '').toString().trim() || (lama['Gemini_Key_2'] || '')],
    ['Gemini_Key_3', (data.gemini_key_3 || '').toString().trim() || (lama['Gemini_Key_3'] || '')],
    ['Gemini_Key_1_Aktif', data.gemini_key_1_aktif === 'TIDAK' ? 'TIDAK' : 'YA'],
    ['Gemini_Key_2_Aktif', data.gemini_key_2_aktif === 'TIDAK' ? 'TIDAK' : 'YA'],
    ['Gemini_Key_3_Aktif', data.gemini_key_3_aktif === 'TIDAK' ? 'TIDAK' : 'YA'],
    ['Gemini_Model', (data.gemini_model || '').toString().trim() || _AI_MODEL_BAWAAN],
    ['Deskripsi_Maks', Math.max(40, Math.min(400, _num_(data.deskripsi_maks, _AI_MAKS_BAWAAN)))],
    ['Sekolah_Rapor', data.sekolah_rapor || ''], ['Alamat_Rapor', data.alamat_rapor || ''], ['Nama_Yayasan', data.nama_yayasan || ''], ['Nama_Sekolah_Singkat', data.nama_sekolah_singkat || ''],
    ['Akreditasi', data.akreditasi || ''], ['NSS', data.nss || ''], ['NPSN', data.npsn || ''],
    ['Telepon', data.telepon || ''], ['Email_Sekolah', data.email_sekolah || ''], ['Tempat_Cetak', data.tempat_cetak], ['Tanggal_Cetak', data.tanggal_cetak], ['Nama_Kepsek', data.nama_kepsek], ['NIP_Kepsek', data.nip_kepsek], ['URL_Logo', data.url_logo], ['URL_TTD_Kepsek', data.url_ttd_kepsek], ['URL_Stempel', data.url_stempel], ['Status_Akses_Ortu', data.status_akses_ortu],
    ['Logo_Tinggi', _num_(data.logo_tinggi, 85)], ['Logo_X', _num_(data.logo_x, 0)], ['Logo_Y', _num_(data.logo_y, 0)],
    ['TTD_Tinggi', _num_(data.ttd_tinggi, 70)], ['TTD_X', _num_(data.ttd_x, -60)], ['TTD_Y', _num_(data.ttd_y, 10)],
    ['Stempel_Tinggi', _num_(data.stempel_tinggi, 80)], ['Stempel_X', _num_(data.stempel_x, 0)], ['Stempel_Y', _num_(data.stempel_y, 0)],
    ['TTDWali_Tinggi', _num_(data.ttdwali_tinggi, 70)], ['TTDWali_X', _num_(data.ttdwali_x, 0)], ['TTDWali_Y', _num_(data.ttdwali_y, 0)],
    ['Bobot_F', bF], ['Bobot_S', bS], ['Bobot_A', bA],
    ['Katrol_F_Mode', _mode_(data.katrol_f_mode)], ['Katrol_F_Nilai', _num_(data.katrol_f_nilai, KKM_BAWAAN)],
    ['Katrol_S_Mode', _mode_(data.katrol_s_mode)], ['Katrol_S_Nilai', _num_(data.katrol_s_nilai, KKM_BAWAAN)],
    ['Katrol_AG_Mode', _mode_(data.katrol_ag_mode)], ['Katrol_AG_Nilai', _num_(data.katrol_ag_nilai, KKM_BAWAAN)],
    ['Katrol_AN_Mode', _mode_(data.katrol_an_mode)], ['Katrol_AN_Nilai', _num_(data.katrol_an_nilai, KKM_BAWAAN)],
    ['KKM_Default', _num_(data.kkm_default, KKM_BAWAAN)],
    ['Deskripsi_Otomatis', data.deskripsi_otomatis === 'TIDAK' ? 'TIDAK' : 'YA']];
    sheet.getRange(2, 1, pengaturanKeys.length, 2).setValues(pengaturanKeys);
    return 'Pengaturan berhasil disimpan!';
  });
  return { ok: true, pesan: pesan, pengaturan: getPengaturanRapor_() };
}

/** BARU: fungsi ini sebelumnya dipanggil dari HTML tetapi belum pernah dibuat. */
function prosesBackup_(data) {
  const nama = (data && data.nama_backup) ? data.nama_backup : 'Backup E-Rapor';
  const stamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH.mm');
  const salinan = DriveApp.getFileById(SPREADSHEET_ID).makeCopy(nama + ' - ' + stamp);
  return { ok: true, pesan: 'Backup berhasil dibuat: ' + salinan.getName(), url: salinan.getUrl() };
}

// ==========================================
// AKSES ORANG TUA
// ==========================================
function getRaporAnak_(data) {
  // Keamanan: pastikan NIS yang diminta memang anak dari email yang login,
  // supaya orang tua tidak bisa mengunduh rapor siswa lain.
  {
    const profil = verifikasiLogin_(data.email_ortu);
    const milik = (profil && profil.anak) ? profil.anak.map(a => a.nis.toString().trim()) : [];
    if (milik.indexOf((data.nis || '').toString().trim()) === -1) {
      return { error: true, pesan: 'Data siswa ini tidak terhubung dengan akun Anda.' };
    }
  }

  const ss = _ss_();
  const sheetP = ss.getSheetByName('DB_Pengaturan');
  const dataPengaturan = sheetP ? sheetP.getDataRange().getValues() : [];
  let statusAkses = 'TUTUP';
  for (let i = 1; i < dataPengaturan.length; i++) { if (dataPengaturan[i][0] === 'Status_Akses_Ortu') statusAkses = dataPengaturan[i][1]; }

  if (statusAkses === 'TUTUP') return { error: true, pesan: 'Mohon maaf, akses cetak nilai rapor saat ini ditutup oleh pihak sekolah.' };
  return generateRapor_(data);
}

// ==========================================
// MESIN CETAK RAPOR PDF
// ==========================================
// =====================================================================
// RAPOR SEMESTER FORMAT SEKOLAH  (pilihan kedua di menu Cetak Rapor)
// ---------------------------------------------------------------------
// Susunannya mengikuti rapor cetak yang dipakai sekolah: identitas murid,
// tabel Mata Pelajaran Wajib dan Muatan Lokal berisi Nilai Akhir dan
// Capaian Kompetensi, lalu Kokurikuler, Ekstrakurikuler, Ketidakhadiran,
// Catatan Wali Kelas, Tanggapan Orang Tua, dan tanda tangan.
// Urutan serta daftar mapel diambil dari Pemetaan Mapel (DB_Maping).
// =====================================================================

/**
 * Mengambil nama sekolahnya saja dari isian yang biasanya ditulis sekaligus
 * dengan nama yayasan dan keterangan akreditasi.
 * "YAYASAN ... SEKOLAH MENENGAH PERTAMA KRISTEN 1 YPK TERAKREDITASI B"
 *   -> "SEKOLAH MENENGAH PERTAMA KRISTEN 1 YPK"
 * Nama yang memang sudah ringkas dibiarkan apa adanya.
 */
function _namaSekolahSaja_(nama) {
  let t = (nama || '').toString().replace(/\s+/g, ' ').trim();
  if (!t) return '';
  t = t.replace(/[\s,;–-]*TERAKREDITASI\b.*$/i, '').trim();
  const jenis = /\b(SMPK|SMAK|SMP|SMA|SMK|SDK|SD|MIN|MI|MTSN|MTS|MAN|MA|SLB|SEKOLAH\s+MENENGAH\s+PERTAMA|SEKOLAH\s+MENENGAH\s+ATAS|SEKOLAH\s+MENENGAH\s+KEJURUAN|SEKOLAH\s+DASAR|MADRASAH\s+\S+)\b/i;
  const ketemu = t.match(jenis);
  if (ketemu && ketemu.index > 0) t = t.substring(ketemu.index).trim();
  return t;
}

/**
 * Membuang NSS, NPSN, telepon, dan email yang sering ikut tertulis di kolom
 * alamat, sehingga di rapor tinggal alamat jalannya saja.
 */
function _alamatSaja_(alamat) {
  let t = (alamat || '').toString().replace(/\s+/g, ' ').trim();
  if (!t) return '';
  t = t.replace(/\bNSS\s*[:.]?\s*[\w./-]+/ig, ' ')
       .replace(/\bNPSN\s*[:.]?\s*[\w./-]+/ig, ' ')
       .replace(/\b(telp|telepon|tlp|hp|fax)\s*[.:]?\s*[\d()+. -]{6,}/ig, ' ')
       .replace(/\be-?mail\s*[:.]?\s*/ig, ' ')
       .replace(/\S+@\S+\.\S+/g, ' ')
       .replace(/\s*([,;|])\s*(?=[,;|])/g, ' ')
       .replace(/^[\s,;:|.-]+/, '')
       .replace(/[\s,;:|-]+$/, '')
       .replace(/\s{2,}/g, ' ')
       .trim();
  return t;
}

/** "VIII" atau "VIII-A" menjadi "KELAS 8" / "KELAS 8 A", seperti pada rapor contoh. */
function _kelasCetak_(kelas) {
  const t = (kelas || '').toString().trim();
  const angka = { 'VII': 7, 'VIII': 8, 'IX': 9, 'X': 10, 'XI': 11, 'XII': 12 };
  const bagian = t.split(/[-\s]+/);
  const n = angka[bagian[0].toUpperCase()];
  if (!n) return t.toUpperCase();
  return ('KELAS ' + n + ' ' + bagian.slice(1).join(' ')).trim();
}

/**
 * Capaian kompetensi gaya rapor sekolah: TP yang sudah mencapai predikat A
 * disebut sebagai capaian, sisanya sebagai hal yang perlu ditingkatkan.
 * Teks TP dipakai apa adanya dan utuh, tidak dipotong.
 */
function _capaianKompetensi_(h, namaMapel, kelas, petaTP) {
  const ai = _ambilDeskripsiAI_(h, namaMapel, kelas);
  if (ai) return ai;
  const batas = _num_(h.kkm, KKM_BAWAAN) + 15;      // sama dengan ambang predikat A
  let kuat = [], lemah = [];
  for (const id in h.tps) {
    const t = h.tps[id];
    const nilai = (t.sum !== null && t.sum !== undefined) ? t.sum : _rata_([t.f1, t.f2, t.f3]);
    if (nilai === null || nilai === undefined || nilai === '') continue;
    let teks = _teksTP_(petaTP, id, namaMapel, kelas).toString().replace(/\s+/g, ' ').trim().replace(/\.+$/, '');
    if (!teks) teks = 'tujuan pembelajaran ' + id;
    (nilai >= batas ? kuat : lemah).push(teks);
  }
  let kalimat = [];
  if (kuat.length) kalimat.push('Mencapai Kompetensi dengan sangat baik dalam hal ' + kuat.join(', ') + '.');
  if (lemah.length) kalimat.push('Perlu peningkatan dalam hal ' + lemah.join(', ') + '.');
  return kalimat.join(' ');
}

function generateRaporSemester_(data) {
  const ss = _ss_();
  const dataSiswa = ss.getSheetByName('DB_Siswa').getDataRange().getValues();
  const dataPengaturan = ss.getSheetByName('DB_Pengaturan') ? ss.getSheetByName('DB_Pengaturan').getDataRange().getValues() : [];
  let p = {}; for (let i = 1; i < dataPengaturan.length; i++) p[dataPengaturan[i][0]] = dataPengaturan[i][1];

  const intra = _baca_('DB_Nilai_Intra', 9);
  const sts = _baca_('DB_Nilai_STS', 5);
  const ekstra = _baca_('DB_Nilai_Ekstra', 6);
  const presensi = _baca_('DB_Presensi', 6);
  const catatan = _baca_('DB_Catatan_Wali', 4);

  const imgLogo = ambilAsetDataUri_('LOGO') || _gambarBase64_(p['URL_Logo']);
  const imgTtdKepsek = ambilAsetDataUri_('TTD_KEPSEK') || _gambarBase64_(p['URL_TTD_Kepsek']);
  const imgStempel = ambilAsetDataUri_('STEMPEL') || _gambarBase64_(p['URL_Stempel']);
  const dataGuru = ss.getSheetByName('DB_Guru') ? ss.getSheetByName('DB_Guru').getDataRange().getValues() : [];
  let petaTtdGuru = {}, petaNipGuru = {};
  for (let i = 1; i < dataGuru.length; i++) {
    const nm = (dataGuru[i][1] || '').toString().trim();
    if (!nm) continue;
    petaTtdGuru[nm] = dataGuru[i][5];
    petaNipGuru[nm] = (dataGuru[i][3] || '').toString().trim();
  }
  let cacheTtdWali = {};

  const g = {
    ttdT: _num_(p['TTD_Tinggi'], 70), ttdX: _num_(p['TTD_X'], -60), ttdY: _num_(p['TTD_Y'], 10),
    stpT: _num_(p['Stempel_Tinggi'], 80), stpX: _num_(p['Stempel_X'], 0), stpY: _num_(p['Stempel_Y'], 0),
    waliT: _num_(p['TTDWali_Tinggi'], 70), waliX: _num_(p['TTDWali_X'], 0), waliY: _num_(p['TTDWali_Y'], 0)
  };

  const cfg = getPengaturanHitung_();
  const petaKkm = _petaKkm_(), petaTP = _petaTP_(), petaKatrol = _petaKatrol_();
  const semester = data.semester === 'Genap' ? 'Genap' : 'Ganjil';
  const tahunAjaran = p['Tahun_Ajaran'] || _tahunAjaranBerjalan_();
  const fase = p['Fase'] || 'D';
  const namaSekolah = p['Nama_Sekolah'] || 'SMP Kristen 1 YPK';
  // Nama panjang hanya untuk kop. Baris identitas dan tanda tangan memakai nama singkat
  // supaya tidak membungkus sampai berbaris-baris.
  // Baris identitas di rapor memakai isian khusus bila diisi di Pengaturan;
  // bila kosong, nama dan alamat sekolah dirapikan sendiri.
  const sekolahBaris = (p['Sekolah_Rapor'] || '').toString().trim()
    || (p['Nama_Sekolah_Singkat'] || '').toString().trim()
    || _namaSekolahSaja_(namaSekolah);
  const alamatSekolah = (p['Alamat_Rapor'] || '').toString().trim() || _alamatSaja_(p['Alamat_Sekolah']);
  const namaSingkat = (p['Nama_Sekolah_Singkat'] || '').toString().trim() || _namaSekolahSaja_(namaSekolah);
  // Nama yang kepanjangan tidak dipaksakan masuk baris tanda tangan: lebih baik
  // sebutan jabatannya saja daripada membungkus sampai empat baris.
  const singkatMuat = namaSingkat.length <= 26;
  const namaYayasan = (p['Nama_Yayasan'] || '').toString().trim();
  const akreditasi = (p['Akreditasi'] || '').toString().trim();
  const kontak = [
    (p['Alamat_Sekolah'] || '').toString().trim(),
    p['Telepon'] ? 'Telp. ' + p['Telepon'] : '',
    p['Email_Sekolah'] ? 'Email: ' + p['Email_Sekolah'] : ''
  ].filter(x => x).join('  •  ');
  const nomorSekolah = [
    p['NSS'] ? 'NSS: ' + p['NSS'] : '',
    p['NPSN'] ? 'NPSN: ' + p['NPSN'] : ''
  ].filter(x => x).join('  •  ');

  const pakaiKop = p['Kop_Rapor'] === 'YA';
  // Pada contoh rapor sekolah, baris tanggal memakai nama sekolah. Bila nama itu
  // terlalu panjang, dipakai Tempat Cetak; bila itu pun kosong, cukup tanggalnya.
  const tempatTanggal = singkatMuat ? namaSingkat : (p['Tempat_Cetak'] || '').toString().trim();
  let tglCetak = p['Tanggal_Cetak'] || '';
  if (tglCetak) {
    try {
      const d = new Date(tglCetak);
      const bln = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
      tglCetak = d.getDate() + ' ' + bln[d.getMonth()] + ' ' + d.getFullYear();
    } catch (e) { tglCetak = tglCetak.toString(); }
  }

  let siswaToPrint = [];
  for (let i = 1; i < dataSiswa.length; i++) {
    const r = dataSiswa[i];
    const cocok = data.mode_cetak === 'kelas'
      ? r[3].toString() === data.kelas.toString()
      : r[0].toString().trim() === (data.nis || '').toString().trim();
    if (cocok) siswaToPrint.push({ nis: r[0], nisn: r[1], nama: r[2], kelas: r[3], wali: r[4] });
    if (cocok && data.mode_cetak !== 'kelas') break;
  }
  if (siswaToPrint.length === 0) throw new Error('Data Siswa tidak ditemukan!');

  const esc = v => (v === null || v === undefined ? '' : v.toString())
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const tampil = v => (v === null || v === undefined || v === '') ? '-' : v;

  // Satu ukuran huruf dipakai di seluruh rapor: tabel, identitas, judul,
  // tanda tangan, sampai kaki halaman. Yang membedakan hanya tebal dan perataan.
  let html = '<html><head><meta charset="utf-8"><style>'
    + 'body{font-family:Arial,Helvetica,sans-serif; font-size:10px; line-height:1.35; color:#000; margin:0;}'
    + 'table{width:100%; border-collapse:collapse; font-size:10px;}'
    + 'td,th{font-size:10px;}'
    + 'table.data th,table.data td{border:1px solid #000; padding:4px 5px; vertical-align:top;}'
    + 'table.data th{text-align:center; font-weight:bold;}'
    + '.identitas td{border:none; padding:1px 2px; vertical-align:top;}'
    + '.judul{text-align:center; font-weight:bold; margin:9px 0 6px 0; letter-spacing:.6px;}'
    + '.bagian{font-weight:bold;}'
    + '.kaki{margin-top:12px;}'
    + '.kaki td{border:none; color:#333;}'
    + '.ttd td{border:none; text-align:center; vertical-align:top; padding-top:4px;}'
    + '.garis-nama{font-weight:bold; text-decoration:underline;}'
    + '</style></head><body>';

  for (let i = 0; i < siswaToPrint.length; i++) {
    const s = siswaToPrint[i];

    // ---- kumpulkan nilai ----
    let mentah = {};
    intra.forEach(r => {
      if (_rapikan_(r[1]) !== _rapikan_(s.nis)) return;
      const nm = r[2].toString().trim();
      if (!mentah[nm]) mentah[nm] = { tps: {}, ag: '', an: '' };
      mentah[nm].tps[r[3].toString().trim()] = { f1: r[4], f2: r[5], f3: r[6], sum: r[7] };
    });
    sts.forEach(r => {
      if (_rapikan_(r[1]) !== _rapikan_(s.nis)) return;
      const nm = r[2].toString().trim();
      if (!mentah[nm]) mentah[nm] = { tps: {}, ag: '', an: '' };
      mentah[nm].ag = r[3]; mentah[nm].an = r[4];
    });
    let hitung = {};
    for (const nm in mentah) hitung[nm] = _hitungMapel_(mentah[nm], nm, s.kelas, semester, cfg, petaKkm, petaTP, petaKatrol, s.nis);

    // ---- daftar mapel menurut pemetaan ----
    const daftar = _mapelKelas_(s.kelas);
    const wajib = daftar.filter(m => (m.kelompok || '').toString().toLowerCase().indexOf('lokal') === -1);
    const lokal = daftar.filter(m => (m.kelompok || '').toString().toLowerCase().indexOf('lokal') !== -1);

    const barisMapel = (daftarMapel) => {
      let h = '', no = 1;
      daftarMapel.forEach(m => {
        const d = hitung[m.nama];
        const capaian = d ? _capaianKompetensi_(d, m.nama, s.kelas, petaTP) : '';
        h += '<tr><td align="center" width="4%">' + (no++) + '</td>'
          + '<td width="22%">' + esc(m.nama) + '</td>'
          + '<td align="center" width="11%"><b>' + (d ? tampil(d.naBulat) : '-') + '</b></td>'
          + '<td style="text-align:justify;">' + esc(capaian) + '</td></tr>';
      });
      if (!daftarMapel.length) h = '<tr><td colspan="4" align="center"><i>Belum ada mata pelajaran yang dipetakan untuk kelas ini.</i></td></tr>';
      return h;
    };

    const kop = `<table style="margin-bottom:0;"><tr>
        <td style="border:none; width:70px; text-align:center; vertical-align:middle;">`
      + (imgLogo ? `<img src="${imgLogo}" style="height:60px;">` : '')
      + `</td>
        <td style="border:none; text-align:center; vertical-align:middle; line-height:1.25;">`
      + (namaYayasan ? `<div style="letter-spacing:.3px;">${esc(namaYayasan.toUpperCase())}</div>` : '')
      + `<div style="font-size:15px; font-weight:bold; letter-spacing:.5px;">${esc((namaYayasan ? _namaSekolahSaja_(namaSekolah) : namaSekolah).toUpperCase())}</div>`
      + (akreditasi ? `<div>Terakreditasi ${esc(akreditasi)}</div>` : '')
      + (nomorSekolah ? `<div>${esc(nomorSekolah)}</div>` : '')
      + (kontak ? `<div>${esc(kontak)}</div>` : '')
      + `</td>
        <td style="border:none; width:70px;"></td>
      </tr></table>
      <hr style="border:0; border-top:2px solid #000; margin:3px 0 0 0;">
      <hr style="border:0; border-top:1px solid #000; margin:1px 0 8px 0;">`;

    const kepalaIdentitas = `<table class="identitas"><tr>
        <td width="13%">Nama Murid</td><td width="37%">: <b>${esc(s.nama)}</b></td>
        <td width="13%">Kelas</td><td>: ${esc(_kelasCetak_(s.kelas))}</td></tr>
      <tr><td>NIS/NISN</td><td>: ${esc(tampil(s.nis))} / ${esc(s.nisn || '-')}</td>
        <td>Fase</td><td>: ${esc(fase)}</td></tr>
      <tr><td>Sekolah</td><td>: ${esc(sekolahBaris)}</td>
        <td>Semester</td><td>: ${semester === 'Genap' ? '2' : '1'}</td></tr>
      <tr><td>Alamat</td><td>: ${esc(alamatSekolah || '-')}</td>
        <td>Tahun Ajaran</td><td>: ${esc(tahunAjaran)}</td></tr></table>
      <hr style="border:0; border-top:1px solid #000; margin:6px 0 0 0;">`;

    const kaki = (halaman) => `<table class="kaki"><tr><td>${esc(_kelasCetak_(s.kelas))} | ${esc(s.nama.toString().toUpperCase())} | ${esc(tampil(s.nis))}</td>`
      + `<td style="text-align:right;">Halaman : ${halaman}</td></tr></table>`;

    // ================= HALAMAN 1 =================
    html += (pakaiKop ? kop : '') + kepalaIdentitas
      + '<div class="judul">LAPORAN HASIL BELAJAR</div>'
      + '<table class="data"><tr><th width="4%">No</th><th width="22%">Mata Pelajaran</th><th width="11%" style="white-space:nowrap;">Nilai Akhir</th><th>Capaian Kompetensi</th></tr>'
      + '<tr><td colspan="4" class="bagian">Mata Pelajaran Wajib</td></tr>'
      + barisMapel(wajib) + '</table>'
      + kaki(1)
      + '<div style="page-break-after:always;"></div>';

    // ================= HALAMAN 2 =================
    html += kepalaIdentitas + '<div style="height:8px;"></div>';

    html += '<table class="data"><tr><th width="4%">No</th><th width="22%">Mata Pelajaran</th><th width="11%" style="white-space:nowrap;">Nilai Akhir</th><th>Capaian Kompetensi</th></tr>'
      + '<tr><td colspan="4" class="bagian">Muatan Lokal</td></tr>'
      + barisMapel(lokal) + '</table><div style="height:8px;"></div>';

    // ---- Kokurikuler ----
    const koku = _paragrafKokurikuler_(s.nis, semester);
    html += '<table class="data"><tr><th>Kokurikuler</th></tr><tr><td style="text-align:justify;">'
      + (koku ? esc(koku).replace(/\n/g, '<br>') : '<i>Belum ada data kokurikuler.</i>')
      + '</td></tr></table><div style="height:8px;"></div>';

    // ---- Ekstrakurikuler ----
    let myEkskul = [];
    ekstra.forEach(r => {
      if (_rapikan_(r[1]) !== _rapikan_(s.nis)) return;
      const sudah = myEkskul.filter(e => e.nama === r[2])[0];
      if (sudah) { sudah.predikat = r[3]; sudah.ket = r[4]; }
      else myEkskul.push({ nama: r[2], predikat: r[3], ket: r[4] });
    });
    html += '<table class="data"><tr><th width="4%">No</th><th width="24%">Ekstrakurikuler</th><th>Keterangan</th></tr>';
    if (myEkskul.length === 0) html += '<tr><td colspan="3" align="center"><i>Tidak mengikuti kegiatan ekstrakurikuler.</i></td></tr>';
    else myEkskul.forEach((e, n) => {
      const ket = (e.ket && e.ket.toString().trim()) ? e.ket : (e.predikat || '-');
      html += '<tr><td align="center">' + (n + 1) + '</td><td>' + esc(e.nama) + '</td><td style="text-align:justify;">' + esc(ket) + '</td></tr>';
    });
    html += '</table><div style="height:8px;"></div>';

    // ---- Ketidakhadiran + Catatan Wali ----
    let hadir = { sakit: 0, izin: 0, alpa: 0 };
    presensi.forEach(r => {
      if (_rapikan_(r[1]) !== _rapikan_(s.nis)) return;
      hadir.sakit += Number(r[3]) || 0; hadir.izin += Number(r[4]) || 0; hadir.alpa += Number(r[5]) || 0;
    });
    let myCatatan = [];
    catatan.forEach(r => { if (_rapikan_(r[1]) === _rapikan_(s.nis) && r[3] && r[3].toString().trim()) myCatatan.push(r[3]); });

    html += '<table style="border-collapse:collapse;"><tr>'
      + '<td style="border:none; width:38%; padding:0 6px 0 0; vertical-align:top;">'
      + '<table class="data"><tr><th colspan="2">Ketidakhadiran</th></tr>'
      + '<tr><td>Sakit</td><td align="center" width="40%">: ' + hadir.sakit + ' hari</td></tr>'
      + '<tr><td>Izin</td><td align="center">: ' + hadir.izin + ' hari</td></tr>'
      + '<tr><td>Tanpa Keterangan</td><td align="center">: ' + hadir.alpa + ' hari</td></tr></table></td>'
      + '<td style="border:none; vertical-align:top;">'
      + '<table class="data"><tr><th>Catatan Wali Kelas</th></tr>'
      + '<tr><td style="height:58px; text-align:justify;">' + esc(myCatatan.length ? myCatatan.join(' ') : '-') + '</td></tr></table></td>'
      + '</tr></table><div style="height:8px;"></div>';

    // ---- Tanggapan orang tua (ruang tulis tangan) ----
    html += '<table class="data"><tr><th>Tanggapan Orang Tua/Wali Murid</th></tr>'
      + '<tr><td style="height:58px;">&nbsp;</td></tr></table>';

    // ---- Tanda tangan ----
    let imgTtdWali = '';
    if (s.wali) {
      const kunci = s.wali.toString().trim();
      if (!(kunci in cacheTtdWali)) cacheTtdWali[kunci] = _gambarBase64_(petaTtdGuru[kunci]);
      imgTtdWali = cacheTtdWali[kunci];
    }
    const tinggiTtd = Math.max(g.ttdT + Math.abs(g.ttdY), g.stpT + Math.abs(g.stpY), g.waliT + Math.abs(g.waliY)) + 8;
    const nipWali = s.wali ? (petaNipGuru[s.wali.toString().trim()] || '') : '';
    const nipKepsek = (p['NIP_Kepsek'] || '').toString().trim();
    const barisNip = n => n && n.toString().trim() && n.toString().trim() !== '-' ? 'NIP ' + esc(n) : 'NIP';

    // Tiap bagian ditaruh pada barisnya sendiri supaya ketiga kolom tetap sejajar
    // walaupun panjang teksnya berbeda.
    html += `<table class="ttd" style="margin-top:10px;">
      <tr><td width="33%"></td><td width="34%"></td>
          <td width="33%">${tempatTanggal ? esc(tempatTanggal) + ', ' : ''}${esc(tglCetak || '____________')}</td></tr>
      <tr><td>Orang Tua Murid,</td><td>Kepala Sekolah${singkatMuat ? ' ' + esc(namaSingkat) : ''}</td><td>Wali Kelas</td></tr>
      <tr>
        <td><div style="height:${tinggiTtd}px;"></div></td>
        <td><div style="height:${tinggiTtd}px; white-space:nowrap; overflow:hidden;">`
      + (imgStempel ? `<img src="${imgStempel}" style="height:${g.stpT}px; margin-left:${g.stpX}px; margin-top:${g.stpY}px; vertical-align:middle;">` : '')
      + (imgTtdKepsek ? `<img src="${imgTtdKepsek}" style="height:${g.ttdT}px; margin-left:${g.ttdX}px; margin-top:${g.ttdY}px; vertical-align:middle;">` : '')
      + `</div></td>
        <td><div style="height:${tinggiTtd}px; white-space:nowrap; overflow:hidden;">`
      + (imgTtdWali ? `<img src="${imgTtdWali}" style="height:${g.waliT}px; margin-left:${g.waliX}px; margin-top:${g.waliY}px; vertical-align:middle;">` : '')
      + `</div></td></tr>
      <tr>
        <td><div style="border-top:1px dotted #000; width:75%; margin:9px auto 0 auto;"></div></td>
        <td><span class="garis-nama">${esc(p['Nama_Kepsek'] || '-')}</span></td>
        <td><span class="garis-nama">${esc(s.wali || '-')}</span></td></tr>
      <tr><td></td><td style="padding-top:1px;">${barisNip(nipKepsek)}</td>
          <td style="padding-top:1px;">${barisNip(nipWali)}</td></tr>
      </table>` + kaki(2);

    if (i < siswaToPrint.length - 1) html += '<div style="page-break-after:always;"></div>';
  }

  html += '</body></html>';
  const namaBerkas = 'Rapor_Semester_' + semester + '_' + (data.mode_cetak === 'kelas' ? data.kelas : data.nis) + '.pdf';
  const blob = Utilities.newBlob(html, MimeType.HTML).getAs(MimeType.PDF).setName(namaBerkas);
  return {
    pesan: 'Rapor semester (format sekolah) berhasil dibuat.',
    siswa: siswaToPrint.map(x => x.nama),
    fileName: namaBerkas,
    pdfBase64: Utilities.base64Encode(blob.getBytes())
  };
}

function generateRapor_(data) {
  const ss = _ss_();
  const dataSiswa = ss.getSheetByName('DB_Siswa').getDataRange().getValues();
  const dataPengaturan = ss.getSheetByName('DB_Pengaturan') ? ss.getSheetByName('DB_Pengaturan').getDataRange().getValues() : [];

  const intra = ss.getSheetByName('DB_Nilai_Intra') ? ss.getSheetByName('DB_Nilai_Intra').getDataRange().getValues() : [];
  const sts = ss.getSheetByName('DB_Nilai_STS') ? ss.getSheetByName('DB_Nilai_STS').getDataRange().getValues() : [];
  const k9 = ss.getSheetByName('DB_Nilai_K9') ? ss.getSheetByName('DB_Nilai_K9').getDataRange().getValues() : [];
  const ekstra = ss.getSheetByName('DB_Nilai_Ekstra') ? ss.getSheetByName('DB_Nilai_Ekstra').getDataRange().getValues() : [];
  const presensi = ss.getSheetByName('DB_Presensi') ? ss.getSheetByName('DB_Presensi').getDataRange().getValues() : [];
  const catatan = ss.getSheetByName('DB_Catatan_Wali') ? ss.getSheetByName('DB_Catatan_Wali').getDataRange().getValues() : [];

  let p = {}; for (let i = 1; i < dataPengaturan.length; i++) p[dataPengaturan[i][0]] = dataPengaturan[i][1];

  // --- Gambar diambil SEKALI saja, lalu dipakai ulang untuk semua siswa ---
  // Prioritas: hasil upload (sheet DB_Aset). Bila kosong, baru pakai link lama.
  const imgLogo = ambilAsetDataUri_('LOGO') || _gambarBase64_(p['URL_Logo']);
  const imgTtdKepsek = ambilAsetDataUri_('TTD_KEPSEK') || _gambarBase64_(p['URL_TTD_Kepsek']);
  const imgStempel = ambilAsetDataUri_('STEMPEL') || _gambarBase64_(p['URL_Stempel']);

  // TTD wali kelas diambil dari kolom "Link URL TTD Guru" di DB_Guru
  const dataGuru = ss.getSheetByName('DB_Guru') ? ss.getSheetByName('DB_Guru').getDataRange().getValues() : [];
  let petaTtdGuru = {};
  for (let i = 1; i < dataGuru.length; i++) { if (dataGuru[i][1]) petaTtdGuru[dataGuru[i][1].toString().trim()] = dataGuru[i][5]; }
  let cacheTtdWali = {};

  // Ukuran & posisi gambar dari halaman Pengaturan
  const g = {
    logoT: _num_(p['Logo_Tinggi'], 85), logoX: _num_(p['Logo_X'], 0), logoY: _num_(p['Logo_Y'], 0),
    ttdT: _num_(p['TTD_Tinggi'], 70), ttdX: _num_(p['TTD_X'], -60), ttdY: _num_(p['TTD_Y'], 10),
    stpT: _num_(p['Stempel_Tinggi'], 80), stpX: _num_(p['Stempel_X'], 0), stpY: _num_(p['Stempel_Y'], 0),
    waliT: _num_(p['TTDWali_Tinggi'], 70), waliX: _num_(p['TTDWali_X'], 0), waliY: _num_(p['TTDWali_Y'], 0)
  };
  // Pengaturan hitung, KKM, dan deskripsi TP dibaca sekali untuk semua siswa
  const cfg = getPengaturanHitung_();
  const petaKkm = _petaKkm_();
  const petaTP = _petaTP_();
  const petaKatrol = _petaKatrol_();
  const asesLabel = (data.semester === 'Genap') ? LABEL_ASESMEN.genap : LABEL_ASESMEN.ganjil;
  const tampil = v => (v === null || v === undefined || v === '') ? '-' : v;

  const tinggiBlokTtd = Math.max(g.ttdT + Math.abs(g.ttdY), g.stpT + Math.abs(g.stpY), g.waliT + Math.abs(g.waliY)) + 20;
  const lebarKolomLogo = g.logoT + 25;

  let tglFormated = p['Tanggal_Cetak'] || 'Tanggal';
  if (tglFormated !== 'Tanggal') {
    let d = new Date(tglFormated); let bulanIndo = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
    tglFormated = d.getDate() + ' ' + bulanIndo[d.getMonth()] + ' ' + d.getFullYear();
  }

  let idxMulai = urutanBulan[data.bulan_mulai] || 0;
  let idxAkhir = urutanBulan[data.bulan_akhir] || 12;

  let siswaToPrint = [];
  if (data.mode_cetak === 'kelas') {
    for (let i = 1; i < dataSiswa.length; i++) { if (dataSiswa[i][3].toString() === data.kelas.toString()) siswaToPrint.push({ nis: dataSiswa[i][0], nama: dataSiswa[i][2], kelas: dataSiswa[i][3], wali: dataSiswa[i][4] }); }
  } else {
    for (let i = 1; i < dataSiswa.length; i++) { if (dataSiswa[i][0].toString().trim() === data.nis.toString().trim()) { siswaToPrint.push({ nis: dataSiswa[i][0], nama: dataSiswa[i][2], kelas: dataSiswa[i][3], wali: dataSiswa[i][4] }); break; } }
  }
  if (siswaToPrint.length === 0) throw new Error('Data Siswa tidak ditemukan!');

  let html = "<html><head><style>body{font-family:sans-serif;} table{width:100%; border-collapse:collapse; margin-bottom:15px;} th,td{border:1px solid #000; padding:6px; font-size:12px; vertical-align:middle;}</style></head><body>";

  for (let i = 0; i < siswaToPrint.length; i++) {
    let s = siswaToPrint[i];
    let myGrades = {};

    for (let j = 1; j < intra.length; j++) {
      let r = intra[j];
      let bulanRecord = r[8] ? r[8].toString().trim() : '';
      let idxRecord = urutanBulan[bulanRecord];

      let validBulan = false;
      if (data.tipe_rapor === 'Semester') validBulan = true;
      else if (idxRecord >= idxMulai && idxRecord <= idxAkhir) validBulan = true;

      if (r[1].toString().trim() === s.nis.toString().trim() && validBulan) {
        let mapel = r[2]; let id_tp = r[3];
        if (!myGrades[mapel]) myGrades[mapel] = { tps: {}, ag: '', an: '', uprak: '-', us: '-' };
        myGrades[mapel].tps[id_tp] = { f1: r[4], f2: r[5], f3: r[6], sum: r[7] };
      }
    }

    for (let j = 1; j < sts.length; j++) {
      if (sts[j][1].toString().trim() === s.nis.toString().trim()) {
        let mapel = sts[j][2];
        if (myGrades[mapel]) { myGrades[mapel].ag = sts[j][3]; myGrades[mapel].an = sts[j][4]; }
      }
    }

    if (s.kelas.includes('IX') && data.semester === 'Genap' && data.tipe_rapor === 'Semester') {
      for (let j = 1; j < k9.length; j++) {
        if (k9[j][1].toString().trim() === s.nis.toString().trim()) {
          let mapel = k9[j][2];
          if (myGrades[mapel]) {
            if (k9[j][3] === 'uprak') myGrades[mapel].uprak = k9[j][4] !== '' ? k9[j][4] : '-';
            if (k9[j][3] === 'us') myGrades[mapel].us = k9[j][4] !== '' ? k9[j][4] : '-';
          }
        }
      }
    }

    // Semua nilai sudah terkumpul: olah lewat mesin hitung bersama
    let hitung = {};
    for (const nm in myGrades) {
      hitung[nm] = _hitungMapel_(myGrades[nm], nm, s.kelas, data.semester, cfg, petaKkm, petaTP, petaKatrol, s.nis);
      hitung[nm].uprak = myGrades[nm].uprak;
      hitung[nm].us = myGrades[nm].us;
    }

    let myEkskul = [];
    if (data.show_ekskul) {
      for (let j = 1; j < ekstra.length; j++) {
        let r = ekstra[j]; let bulanRecord = r[5] ? r[5].toString().trim() : ''; let idxRecord = urutanBulan[bulanRecord];
        let validBulan = false; if (data.tipe_rapor === 'Semester') validBulan = true; else if (idxRecord >= idxMulai && idxRecord <= idxAkhir) validBulan = true;
        if (r[1].toString().trim() === s.nis.toString().trim() && validBulan) {
          let found = myEkskul.find(e => e.nama === r[2]);
          if (found) { found.predikat = r[3]; found.ket = r[4]; } else { myEkskul.push({ nama: r[2], predikat: r[3], ket: r[4] }); }
        }
      }
    }

    let myPresensi = { sakit: 0, izin: 0, alpa: 0 };
    if (data.show_presensi) {
      for (let j = 1; j < presensi.length; j++) {
        let r = presensi[j]; let bulanRecord = r[2] ? r[2].toString().trim() : ''; let idxRecord = urutanBulan[bulanRecord];
        let validBulan = false; if (data.tipe_rapor === 'Semester') validBulan = true; else if (idxRecord >= idxMulai && idxRecord <= idxAkhir) validBulan = true;
        if (r[1].toString().trim() === s.nis.toString().trim() && validBulan) {
          myPresensi.sakit += Number(r[3]) || 0; myPresensi.izin += Number(r[4]) || 0; myPresensi.alpa += Number(r[5]) || 0;
        }
      }
    }

    let myCatatan = [];
    if (data.show_catatan) {
      for (let j = 1; j < catatan.length; j++) {
        let r = catatan[j]; let bulanRecord = r[2] ? r[2].toString().trim() : ''; let idxRecord = urutanBulan[bulanRecord];
        let validBulan = false; if (data.tipe_rapor === 'Semester') validBulan = true; else if (idxRecord >= idxMulai && idxRecord <= idxAkhir) validBulan = true;
        if (r[1].toString().trim() === s.nis.toString().trim() && validBulan) { if (r[3] && r[3].toString().trim() !== '') myCatatan.push(r[3]); }
      }
    }

    // ---- KOP SEKOLAH + LOGO ----
    html += `<table style="border:none; width:100%; margin-bottom:0;"><tr>
      <td style="border:none; width:${lebarKolomLogo}px; text-align:center; vertical-align:middle;">${imgLogo ? `<img src="${imgLogo}" style="height:${g.logoT}px; margin-left:${g.logoX}px; margin-top:${g.logoY}px;">` : ''}</td>
      <td style="border:none; text-align:center; vertical-align:middle;">
        <div style="font-size:20px; font-weight:bold; line-height:1.2;">${p['Nama_Sekolah'] || 'SMP Kristen 1 YPK'}</div>
        <div style="font-size:12px;">${p['Alamat_Sekolah'] || '-'}</div>
      </td>
      <td style="border:none; width:${lebarKolomLogo}px;"></td>
    </tr></table>
    <hr style="border:0; border-top:3px solid #000; margin:2px 0 12px 0;"/>
    <div style="text-align:center;"><h3 style="margin:0 0 15px 0;">LAPORAN HASIL BELAJAR (${data.tipe_rapor.toUpperCase()})</h3></div>`;
    let labelPeriode = data.bulan_mulai === data.bulan_akhir ? data.bulan_mulai : (data.bulan_mulai + ' - ' + data.bulan_akhir);
    html += `<table style="border:none;"><tr><td style="border:none; width:15%;">Nama Siswa</td><td style="border:none; width:35%;">: <b>${s.nama}</b></td><td style="border:none; width:15%;">Kelas</td><td style="border:none;">: ${s.kelas}</td></tr><tr><td style="border:none;">NIS</td><td style="border:none;">: ${s.nis}</td><td style="border:none;">Periode</td><td style="border:none;">: ${labelPeriode}</td></tr></table>`;

    const daftarMapel = Object.keys(hitung);

    if (data.tipe_rapor === 'Bulanan') {
      html += `<h4>A. Nilai Akademik (Per Tujuan Pembelajaran)</h4>`;
      html += `<table><tr><th width="4%">No</th><th width="18%">Mata Pelajaran</th><th>Kode TP</th><th width="7%">Formatif 1</th><th width="7%">Formatif 2</th><th width="7%">Formatif 3</th><th width="8%">Sumatif TP</th><th width="9%">${asesLabel.pendek}</th><th width="8%">Nilai Akhir</th><th width="7%">Predikat</th></tr>`;

      let noMapel = 1;
      daftarMapel.forEach(mapelName => {
        const h = hitung[mapelName];
        const tpsArray = Object.keys(h.tps);
        const rowSpan = Math.max(1, tpsArray.length);

        if (tpsArray.length === 0) {
          html += `<tr><td align="center">${noMapel++}</td><td>${mapelName}</td><td align="center">-</td><td align="center">-</td><td align="center">-</td><td align="center">-</td><td align="center">-</td><td align="center">${tampil(h.asesmen)}</td><td align="center"><b>${tampil(h.naBulat)}</b></td><td align="center">${h.predikat}</td></tr>`;
          return;
        }
        for (let t = 0; t < tpsArray.length; t++) {
          const tpId = tpsArray[t]; const n = h.tps[tpId];
          html += `<tr>`;
          if (t === 0) html += `<td align="center" rowspan="${rowSpan}">${noMapel++}</td><td rowspan="${rowSpan}">${mapelName}</td>`;
          html += `<td align="center">${tpId}</td><td align="center">${tampil(n.f1)}</td><td align="center">${tampil(n.f2)}</td><td align="center">${tampil(n.f3)}</td><td align="center"><b>${tampil(n.sum)}</b></td>`;
          if (t === 0) {
            html += `<td align="center" rowspan="${rowSpan}">${tampil(h.asesmen)}</td><td align="center" rowspan="${rowSpan}"><b>${tampil(h.naBulat)}</b></td><td align="center" rowspan="${rowSpan}">${h.predikat}</td>`;
          }
          html += `</tr>`;
        }
      });
      html += `</table>`;
    }
    else {
      html += `<h4>A. Rekap Nilai Akademik Semester</h4>`;
      html += `<table><tr><th width="4%">No</th><th>Mata Pelajaran</th><th width="7%">KKM</th><th width="11%">Rata-rata<br>Formatif</th><th width="11%">Rata-rata<br>Sumatif TP</th><th width="12%">${asesLabel.pendek}</th><th width="12%">NILAI AKHIR</th><th width="10%">Predikat</th></tr>`;

      let noMapel = 1;
      daftarMapel.forEach(mapelName => {
        const h = hitung[mapelName];
        html += `<tr><td align="center">${noMapel++}</td><td>${mapelName}</td><td align="center">${tampil(h.kkm)}</td><td align="center">${tampil(h.rataF)}</td><td align="center">${tampil(h.rataS)}</td><td align="center">${tampil(h.asesmen)}</td><td align="center"><b>${tampil(h.naBulat)}</b></td><td align="center">${h.predikat} (${h.predikatLabel})</td></tr>`;
      });
      html += `</table>`;
      const bobotSama = daftarMapel.every(nm => {
        const b = hitung[nm].bobot, b0 = hitung[daftarMapel[0]].bobot;
        return b.F === b0.F && b.S === b0.S && b.A === b0.A;
      });
      if (daftarMapel.length > 0 && bobotSama) {
        const b = hitung[daftarMapel[0]].bobot;
        html += `<p style="font-size:11px; margin:-8px 0 14px 0;"><i>Nilai Akhir = Formatif ${b.F}% + Sumatif TP ${b.S}% + ${asesLabel.panjang} ${b.A}%.</i></p>`;
      } else {
        html += `<p style="font-size:11px; margin:-8px 0 14px 0;"><i>Nilai Akhir dihitung dari Formatif, Sumatif TP, dan ${asesLabel.panjang} dengan bobot sesuai ketentuan masing-masing mata pelajaran.</i></p>`;
      }

      if (s.kelas.includes('IX') && data.semester === 'Genap') {
        html += `<h4>B. Nilai Kelulusan</h4>`;
        html += `<table><tr><th width="5%">No</th><th>Mata Pelajaran</th><th width="15%">Ujian Praktik</th><th width="15%">Ujian Sekolah</th></tr>`;
        let noUjian = 1;
        daftarMapel.forEach(mapelName => {
          const h = hitung[mapelName];
          if (h.uprak !== '-' || h.us !== '-') {
            html += `<tr><td align="center">${noUjian++}</td><td>${mapelName}</td><td align="center">${h.uprak}</td><td align="center">${h.us}</td></tr>`;
          }
        });
        html += `</table>`;
      }
    }

    // Deskripsi capaian, disusun otomatis dari TP tertinggi dan terendah
    if (cfg.deskripsiOtomatis) {
      const adaIsi = daftarMapel.some(nm => hitung[nm].deskripsi);
      if (adaIsi) {
        html += `<h4>Deskripsi Capaian Kompetensi</h4>`;
        html += `<table><tr><th width="4%">No</th><th width="22%">Mata Pelajaran</th><th>Deskripsi</th></tr>`;
        let noDesk = 1;
        daftarMapel.forEach(mapelName => {
          const d = hitung[mapelName].deskripsi;
          if (!d) return;
          html += `<tr><td align="center">${noDesk++}</td><td>${mapelName}</td><td style="text-align:justify;">${d}</td></tr>`;
        });
        html += `</table>`;
      }
    }

    if (data.show_ekskul) {
      html += `<h4>Kegiatan Ekstrakurikuler</h4>`;
      html += `<table><tr><th width="5%">No</th><th width="30%">Kegiatan Ekstrakurikuler</th><th width="15%">Predikat</th><th>Keterangan</th></tr>`;
      if (myEkskul.length === 0) { html += `<tr><td colspan="4" align="center">- Tidak ada data ekstrakurikuler -</td></tr>`; }
      else { myEkskul.forEach((e, idx) => { html += `<tr><td align="center">${idx + 1}</td><td>${e.nama}</td><td align="center">${e.predikat}</td><td>${e.ket}</td></tr>`; }); }
      html += `</table>`;
    }

    if (data.show_presensi) {
      html += `<h4>Ketidakhadiran</h4>`;
      html += `<table style="width:50%;"><tr><td>Sakit</td><td align="center">${myPresensi.sakit} hari</td></tr><tr><td>Izin</td><td align="center">${myPresensi.izin} hari</td></tr><tr><td>Tanpa Keterangan</td><td align="center">${myPresensi.alpa} hari</td></tr></table>`;
    }

    if (data.show_catatan) {
      let catatanText = myCatatan.length > 0 ? myCatatan.join(' | ') : '-';
      html += `<h4>Catatan Wali Kelas</h4>`;
      html += `<table style="width:100%;"><tr><td style="padding:15px;"><i>${catatanText}</i></td></tr></table>`;
    }

    // ---- TANDA TANGAN: TTD wali kelas, stempel & TTD kepala sekolah ----
    let imgTtdWali = '';
    if (s.wali) {
      let kunciWali = s.wali.toString().trim();
      if (!(kunciWali in cacheTtdWali)) cacheTtdWali[kunciWali] = _gambarBase64_(petaTtdGuru[kunciWali]);
      imgTtdWali = cacheTtdWali[kunciWali];
    }

    html += `<br><table style="border:none; margin-top:25px;"><tr>
      <td style="border:none; text-align:center; width:50%; vertical-align:top;">
        <p style="margin:0 0 4px 0;">&nbsp;</p>
        <p style="margin:0;">Wali Kelas,</p>
        <div style="height:${tinggiBlokTtd}px; white-space:nowrap; overflow:hidden;">${imgTtdWali ? `<img src="${imgTtdWali}" style="height:${g.waliT}px; margin-left:${g.waliX}px; margin-top:${g.waliY}px; vertical-align:middle;">` : ''}</div>
        <p style="margin:0;"><b>${s.wali || '-'}</b></p>
      </td>
      <td style="border:none; text-align:center; width:50%; vertical-align:top;">
        <p style="margin:0 0 4px 0;">${p['Tempat_Cetak'] || 'Tempat'}, ${tglFormated}</p>
        <p style="margin:0;">Kepala Sekolah,</p>
        <div style="height:${tinggiBlokTtd}px; white-space:nowrap; overflow:hidden;">${imgStempel ? `<img src="${imgStempel}" style="height:${g.stpT}px; margin-left:${g.stpX}px; margin-top:${g.stpY}px; vertical-align:middle;">` : ''}${imgTtdKepsek ? `<img src="${imgTtdKepsek}" style="height:${g.ttdT}px; margin-left:${g.ttdX}px; margin-top:${g.ttdY}px; vertical-align:middle;">` : ''}</div>
        <p style="margin:0;"><b>${p['Nama_Kepsek'] || 'Nama Kepsek'}</b><br>NIP. ${p['NIP_Kepsek'] || '-'}</p>
      </td>
    </tr></table>`;
    if (i < siswaToPrint.length - 1) html += `<div style="page-break-after: always;"></div>`;
  }
  html += '</body></html>';

  let blob = Utilities.newBlob(html, MimeType.HTML).getAs(MimeType.PDF).setName('Rapor_' + data.tipe_rapor + '_' + data.bulan_mulai + '.pdf');
  return { pesan: 'Dokumen PDF Rapor berhasil digenerate!', siswa: siswaToPrint.map(s => s.nama), fileName: 'Rapor_' + data.tipe_rapor + '_' + data.bulan_mulai + '.pdf', pdfBase64: Utilities.base64Encode(blob.getBytes()) };
}
// =====================================================================
// KEAMANAN LOGIN ADMIN — PASSWORD + KODE OTP LEWAT EMAIL + MASA SESI
// ---------------------------------------------------------------------
// Hanya akun ber-peran Admin yang wajib melewati tahap ini. Guru, wali
// kelas, dan orang tua tetap masuk cukup dengan email seperti sebelumnya.
//
// Tiga sheet dibuat otomatis dan sebaiknya dibiarkan tersembunyi:
//   DB_Auth : password (disimpan sebagai sidik SHA-256 + garam, bukan teks asli)
//   DB_OTP  : kode sekali pakai yang sedang berlaku
//   DB_Sesi : sesi login aktif (yang membuat "jangan tanya OTP lagi" bekerja)
// =====================================================================

const DURASI_SESI = {
  '10m': { detik: 600, label: '10 menit' },
  '3j': { detik: 10800, label: '3 jam' },
  '7h': { detik: 604800, label: '1 minggu' },
  '30h': { detik: 2592000, label: '30 hari' }
};

const _OTP_BERLAKU = 600;      // kode OTP hangus setelah 10 menit
const _OTP_MAKS_SALAH = 5;     // salah 5 kali -> kode dibatalkan
const _PWD_MAKS_SALAH = 5;     // salah password 5 kali -> akun dikunci
const _PWD_KUNCI = 900;        // lama penguncian: 15 menit
const _HASH_PUTARAN = 1000;    // perlambat percobaan tebak password
const _PWD_MIN = 8;

// ---------- Alat bantu ----------
function _sheetSiap_(nama, header) {
  const ss = _ss_();
  let sh = ss.getSheetByName(nama);
  if (!sh) {
    sh = ss.insertSheet(nama);
    sh.appendRow(header);
    sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
    try { sh.hideSheet(); } catch (e) { }
  }
  return sh;
}
function _sheetAuth_() { return _sheetSiap_('DB_Auth', ['Email', 'Hash', 'Garam', 'Gagal', 'Terkunci Sampai', 'Dibuat', 'Terakhir Login']); }
function _sheetOtp_() { return _sheetSiap_('DB_OTP', ['Email', 'Hash Kode', 'Tujuan', 'Kedaluwarsa', 'Percobaan']); }
function _sheetSesi_() { return _sheetSiap_('DB_Sesi', ['Hash Token', 'Email', 'Kedaluwarsa', 'Dibuat', 'Durasi']); }

/** Sidik satu arah. Password diputar berulang agar mahal ditebak. */
function _sidik_(teks, garam, putaran) {
  let hasil = garam + '|' + teks;
  const n = putaran || 1;
  for (let i = 0; i < n; i++) {
    hasil = Utilities.base64Encode(
      Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, hasil, Utilities.Charset.UTF_8));
  }
  return hasil;
}
function _sidikToken_(token) { return _sidik_(token, 'sesi', 1); }

function _kodeOtpBaru_() {
  const acak = Utilities.getUuid().replace(/[^0-9]/g, '') + Math.floor(Math.random() * 1e6);
  return (acak + '000000').substring(0, 6);
}
function _tokenBaru_() { return Utilities.getUuid() + Utilities.getUuid().replace(/-/g, ''); }
function _email_(v) { return (v || '').toString().toLowerCase().trim(); }
function _sekarang_() { return new Date().getTime(); }

/** budi@gmail.com -> b***i@gmail.com */
function _samarkanEmail_(e) {
  const bagian = _email_(e).split('@');
  if (bagian.length !== 2) return e;
  const n = bagian[0];
  const depan = n.substring(0, 1);
  const belakang = n.length > 2 ? n.substring(n.length - 1) : '';
  return depan + '***' + belakang + '@' + bagian[1];
}

function _kunciTulis_(fn) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { throw new Error('Server sedang sibuk. Coba lagi beberapa detik.'); }
  try { const h = fn(); SpreadsheetApp.flush(); CacheService.getScriptCache().remove('versi_akses'); return h; } finally { lock.releaseLock(); }
}

function _barisAuth_(sh, email) {
  if (sh.getLastRow() < 2) return -1;
  const d = sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues();
  for (let i = 0; i < d.length; i++) if (_email_(d[i][0]) === email) return i + 2;
  return -1;
}

/** Profil akses lengkap; null bila email tidak terdaftar di DB_Users. */
function _profil_(email) { return verifikasiLogin_(email); }
function _adalahAdmin_(profil) { return !!profil && (profil.roles || []).indexOf('Admin') !== -1; }

// ---------- Langkah 1: aplikasi menanyakan cara masuk ----------
/**
 * Dipanggil begitu email diisi di layar login.
 * Menentukan apakah akun ini perlu password + OTP, dan apakah passwordnya
 * sudah pernah dibuat.
 */
function cekAkunLogin(emailInput) {
  const email = _email_(emailInput);
  const profil = _profil_(email);
  if (!profil) return { ada: false };
  if (!_adalahAdmin_(profil)) return { ada: true, admin: false };

  const sh = _sheetAuth_();
  const baris = _barisAuth_(sh, email);
  let punyaPassword = false;
  if (baris > 0) punyaPassword = sh.getRange(baris, 2).getValue().toString() !== '';
  return {
    ada: true, admin: true,
    punyaPassword: punyaPassword,
    emailSamar: _samarkanEmail_(email)
  };
}

// ---------- Kode OTP ----------
const _OTP_MAKS_KIRIM = 5;      // paling banyak 5 kode per 15 menit untuk satu email
const _KUOTA_ADMIN = 10;        // sisa kuota email harian yang disimpan khusus Admin

/** Mencegah orang iseng menghabiskan kuota email dengan meminta kode berulang-ulang. */
function _batasiKirimOtp_(email, tujuan) {
  const cache = CacheService.getScriptCache();
  const kunci = 'otp_kirim_' + _sidik_(email, 'batas', 1);
  const n = Number(cache.get(kunci) || 0);
  if (n >= _OTP_MAKS_KIRIM) throw new Error('Terlalu banyak permintaan kode. Coba lagi dalam 15 menit.');
  if (tujuan === 'MASUK' && MailApp.getRemainingDailyQuota() <= _KUOTA_ADMIN) {
    throw new Error('Jatah pengiriman kode hari ini sudah habis. Silakan coba lagi besok atau hubungi Admin sekolah.');
  }
  cache.put(kunci, String(n + 1), 900);
}

function _kirimOtp_(email, tujuan, namaOrang) {
  _batasiKirimOtp_(email, tujuan);
  const kode = _kodeOtpBaru_();
  const kedaluwarsa = _sekarang_() + _OTP_BERLAKU * 1000;

  _kunciTulis_(function () {
    const sh = _sheetOtp_();
    const akhir = sh.getLastRow();
    const sisa = akhir > 1
      ? sh.getRange(2, 1, akhir - 1, 5).getValues()
          .filter(r => _email_(r[0]) !== email && Number(r[3]) > _sekarang_())
      : [];
    sisa.push([email, _sidik_(kode, 'otp', 1), tujuan, kedaluwarsa, 0]);
    if (akhir > 1) sh.getRange(2, 1, akhir - 1, 5).clearContent();
    sh.getRange(2, 1, sisa.length, 5).setValues(sisa);
    return true;
  });

  const judul = tujuan !== 'PASSWORD' ? 'Kode Masuk E-Rapor' : 'Kode Verifikasi Password E-Rapor';
  const keperluan = tujuan === 'LOGIN' ? 'masuk ke aplikasi E-Rapor sebagai Admin'
    : tujuan === 'MASUK' ? 'masuk ke aplikasi E-Rapor'
    : 'membuat atau mengganti password Admin E-Rapor';
  const html =
    '<div style="font-family:Segoe UI,Arial,sans-serif;max-width:520px;margin:auto;border:1px solid #e3e6ea;border-radius:12px;overflow:hidden">' +
    '<div style="background:#0d6efd;color:#fff;padding:18px 22px"><div style="font-size:19px;font-weight:bold">E-Rapor &mdash; SMP Kristen 1 YPK</div></div>' +
    '<div style="padding:22px">' +
    '<p style="margin:0 0 12px">Halo <b>' + _amanHtml_(namaOrang || 'Bapak/Ibu') + '</b>,</p>' +
    '<p style="margin:0 0 16px">Berikut kode untuk ' + keperluan + ':</p>' +
    '<div style="text-align:center;margin:20px 0"><span style="display:inline-block;font-size:34px;font-weight:bold;letter-spacing:10px;background:#f1f4f8;border:1px dashed #adb5bd;border-radius:10px;padding:14px 20px">' + kode + '</span></div>' +
    '<p style="margin:0 0 10px">Kode berlaku <b>10 menit</b> dan hanya bisa dipakai sekali.</p>' +
    '<p style="margin:0;color:#b02a37"><b>Jika Anda tidak sedang mencoba masuk, abaikan email ini' + (tujuan === 'MASUK' ? '. Jangan berikan kode ini kepada siapa pun.' : ' dan segera ganti password Anda.') + '</b></p>' +
    '</div>' +
    '<div style="background:#f8f9fa;padding:12px 22px;color:#6c757d;font-size:12px">Email otomatis, mohon tidak dibalas.</div>' +
    '</div>';

  try {
    MailApp.sendEmail({ to: email, subject: judul + ' — ' + kode, htmlBody: html });
  } catch (e) {
    const pesanAsli = (e && e.message) ? e.message : '';
    if (/permission|authoriz/i.test(pesanAsli)) {
      throw new Error('Izin kirim email belum diberikan. Pemilik script perlu membuka editor Apps Script, menjalankan satu fungsi apa saja, lalu menyetujui izin Gmail yang diminta.');
    }
    throw new Error('Kode gagal dikirim ke email (' + pesanAsli + '). Kemungkinan kuota pengiriman Gmail hari ini sudah habis.');
  }
  return { ok: true, emailSamar: _samarkanEmail_(email), berlaku: _OTP_BERLAKU };
}

/** Memeriksa kode OTP; kode yang benar langsung dihapus agar sekali pakai. */
function _periksaOtp_(email, kodeInput, tujuan) {
  const kode = (kodeInput || '').toString().replace(/\D/g, '');
  if (kode.length !== 6) throw new Error('Kode harus 6 angka.');

  return _kunciTulis_(function () {
    const sh = _sheetOtp_();
    const akhir = sh.getLastRow();
    if (akhir < 2) throw new Error('Kode sudah tidak berlaku. Minta kode baru.');
    const d = sh.getRange(2, 1, akhir - 1, 5).getValues();

    let idx = -1;
    for (let i = 0; i < d.length; i++) {
      if (_email_(d[i][0]) === email && d[i][2].toString() === tujuan) { idx = i; break; }
    }
    if (idx === -1) throw new Error('Belum ada kode aktif. Minta kode baru.');
    if (Number(d[idx][3]) < _sekarang_()) throw new Error('Kode sudah kedaluwarsa. Minta kode baru.');

    const cocok = d[idx][1].toString() === _sidik_(kode, 'otp', 1);
    if (!cocok) {
      const salah = Number(d[idx][4] || 0) + 1;
      if (salah >= _OTP_MAKS_SALAH) {
        d.splice(idx, 1);
        _tulisUlangOtp_(sh, akhir, d);
        throw new Error('Kode salah ' + _OTP_MAKS_SALAH + ' kali. Kode dibatalkan, silakan minta kode baru.');
      }
      d[idx][4] = salah;
      _tulisUlangOtp_(sh, akhir, d);
      throw new Error('Kode salah. Sisa percobaan: ' + (_OTP_MAKS_SALAH - salah) + '.');
    }

    d.splice(idx, 1);                 // sekali pakai
    _tulisUlangOtp_(sh, akhir, d);
    return true;
  });
}

function _tulisUlangOtp_(sh, akhirLama, baris) {
  const hidup = baris.filter(r => r[0].toString() !== '' && Number(r[3]) > _sekarang_());
  if (akhirLama > 1) sh.getRange(2, 1, akhirLama - 1, 5).clearContent();
  if (hidup.length > 0) sh.getRange(2, 1, hidup.length, 5).setValues(hidup);
}

// ---------- Sesi ----------
function _buatSesi_(email, durasiKey) {
  const d = DURASI_SESI[durasiKey] || DURASI_SESI['3j'];
  const token = _tokenBaru_();
  const kedaluwarsa = _sekarang_() + d.detik * 1000;

  _kunciTulis_(function () {
    const sh = _sheetSesi_();
    const akhir = sh.getLastRow();
    const sisa = akhir > 1
      ? sh.getRange(2, 1, akhir - 1, 5).getValues().filter(r => r[0].toString() !== '' && Number(r[2]) > _sekarang_())
      : [];
    sisa.push([_sidikToken_(token), email, kedaluwarsa, new Date(), d.label]);
    if (akhir > 1) sh.getRange(2, 1, akhir - 1, 5).clearContent();
    sh.getRange(2, 1, sisa.length, 5).setValues(sisa);
    return true;
  });

  return { token: token, kedaluwarsa: kedaluwarsa, durasiLabel: d.label };
}

/** Penanda versi hak akses; berubah setiap kali data atau sesi diubah. */
function _versiAkses_() {
  const cache = CacheService.getScriptCache();
  let v = cache.get('versi_akses');
  if (!v) { v = Utilities.getUuid(); cache.put('versi_akses', v, 21600); }
  return v;
}

/**
 * Profil pemilik sesi, atau null bila sesinya tidak ada / sudah habis.
 * Disimpan sebentar di cache supaya pemeriksaan pada tiap permintaan tetap ringan.
 */
function _profilSesi_(token) {
  if (!token || typeof token !== 'string') return null;
  const sidik = _sidikToken_(token);
  const kunci = 'sesi_' + sidik;
  const versi = _versiAkses_();
  const ada = _cacheAmbil_(kunci);
  if (ada && ada.versi === versi) return ada.profil.sesiSampai > _sekarang_() ? ada.profil : null;

  const baris = _baca_('DB_Sesi', 5).filter(r => r[0].toString() === sidik)[0];
  if (!baris || !(Number(baris[2]) > _sekarang_())) return null;
  const profil = _profil_(_email_(baris[1]));
  if (!profil) return null;
  profil.sesiSampai = Number(baris[2]);
  profil.sesiDurasi = baris[4];
  _cacheSimpan_(kunci, { versi: versi, profil: profil });
  return profil;
}

/** Dipanggil saat halaman dibuka: kalau sesi masih hidup, tidak perlu login lagi. */
function verifikasiSesi(token) { return _profilSesi_(token); }

function logoutSesi(token) {
  if (!token) return true;
  try {
    return _kunciTulis_(function () {
      const sh = _ss_().getSheetByName('DB_Sesi');
      if (!sh || sh.getLastRow() < 2) return true;
      const akhir = sh.getLastRow();
      const sidik = _sidikToken_(token);
      const sisa = sh.getRange(2, 1, akhir - 1, 5).getValues()
        .filter(r => r[0].toString() !== '' && r[0].toString() !== sidik && Number(r[2]) > _sekarang_());
      sh.getRange(2, 1, akhir - 1, 5).clearContent();
      if (sisa.length > 0) sh.getRange(2, 1, sisa.length, 5).setValues(sisa);
      return true;
    });
  } catch (e) { return true; }
}

/** Mengakhiri SEMUA sesi milik satu admin (dipakai setelah ganti password). */
function _hapusSesiEmail_(email) {
  try {
    _kunciTulis_(function () {
      const sh = _ss_().getSheetByName('DB_Sesi');
      if (!sh || sh.getLastRow() < 2) return true;
      const akhir = sh.getLastRow();
      const sisa = sh.getRange(2, 1, akhir - 1, 5).getValues()
        .filter(r => r[0].toString() !== '' && _email_(r[1]) !== email && Number(r[2]) > _sekarang_());
      sh.getRange(2, 1, akhir - 1, 5).clearContent();
      if (sisa.length > 0) sh.getRange(2, 1, sisa.length, 5).setValues(sisa);
      return true;
    });
  } catch (e) { }
}

function _amanHtml_(v) { return v.toString().replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

/** Guru, wali kelas, dan orang tua masuk memakai kode email tanpa password. */
function mintaOtpMasuk(emailInput) {
  const email = _email_(emailInput);
  const profil = _profil_(email);
  if (!profil) throw new Error('Email tidak terdaftar.');
  if (_adalahAdmin_(profil)) throw new Error('Akun Admin masuk memakai password.');
  return _kirimOtp_(email, 'MASUK', profil.nama);
}

// ---------- Langkah 2: password ----------
function loginAdmin(emailInput, password) {
  const email = _email_(emailInput);
  const profil = _profil_(email);
  if (!_adalahAdmin_(profil)) throw new Error('Akun ini bukan Admin.');

  const sh = _sheetAuth_();
  const baris = _barisAuth_(sh, email);
  if (baris === -1 || sh.getRange(baris, 2).getValue().toString() === '') {
    throw new Error('Password belum dibuat. Gunakan tombol "Buat / lupa password".');
  }

  const nilai = sh.getRange(baris, 1, 1, 7).getValues()[0];
  const terkunciSampai = Number(nilai[4] || 0);
  if (terkunciSampai > _sekarang_()) {
    const menit = Math.ceil((terkunciSampai - _sekarang_()) / 60000);
    throw new Error('Akun dikunci sementara karena salah password. Coba lagi dalam ' + menit + ' menit.');
  }

  const cocok = nilai[1].toString() === _sidik_(password || '', nilai[2].toString(), _HASH_PUTARAN);
  if (!cocok) {
    const salah = Number(nilai[3] || 0) + 1;
    const kunci = salah >= _PWD_MAKS_SALAH ? _sekarang_() + _PWD_KUNCI * 1000 : '';
    sh.getRange(baris, 4, 1, 2).setValues([[salah, kunci]]);
    SpreadsheetApp.flush();
    if (kunci) throw new Error('Password salah ' + _PWD_MAKS_SALAH + ' kali. Akun dikunci 15 menit.');
    throw new Error('Password salah. Sisa percobaan: ' + (_PWD_MAKS_SALAH - salah) + '.');
  }

  sh.getRange(baris, 4, 1, 2).setValues([[0, '']]);
  const hasil = _kirimOtp_(email, 'LOGIN', profil.nama);
  hasil.nama = profil.nama;
  return hasil;
}

/** Kode untuk membuat password pertama kali atau mengganti yang lupa. */
function mintaOtpPassword(emailInput) {
  const email = _email_(emailInput);
  const profil = _profil_(email);
  if (!_adalahAdmin_(profil)) throw new Error('Akun ini bukan Admin.');
  return _kirimOtp_(email, 'PASSWORD', profil.nama);
}

/** Aturan password, diperiksa SEBELUM kode OTP dipakai. */
function _validasiPassword_(passwordBaru) {
  const p = (passwordBaru || '').toString();
  if (p.length < _PWD_MIN) throw new Error('Password minimal ' + _PWD_MIN + ' karakter.');
  if (!/[A-Za-z]/.test(p) || !/[0-9]/.test(p)) throw new Error('Password harus memuat huruf dan angka.');
  return p;
}

function _simpanPassword_(email, passwordBaru) {
  _validasiPassword_(passwordBaru);
  const garam = Utilities.getUuid();
  const hash = _sidik_(passwordBaru.toString(), garam, _HASH_PUTARAN);
  _kunciTulis_(function () {
    const sh = _sheetAuth_();
    const baris = _barisAuth_(sh, email);
    if (baris === -1) sh.appendRow([email, hash, garam, 0, '', new Date(), '']);
    else sh.getRange(baris, 1, 1, 7).setValues([[email, hash, garam, 0, '', new Date(), '']]);
    return true;
  });
}

/** Membuat/mengganti password memakai kode OTP, lalu langsung masuk. */
function simpanPasswordLewatOtp(emailInput, kode, passwordBaru, durasiKey) {
  const email = _email_(emailInput);
  const profil = _profil_(email);
  if (!_adalahAdmin_(profil)) throw new Error('Akun ini bukan Admin.');
  // Password diperiksa LEBIH DULU: kalau tidak, password yang ditolak akan
  // membakar kode OTP yang masih sah dan pengguna harus minta kode baru.
  _validasiPassword_(passwordBaru);
  _periksaOtp_(email, kode, 'PASSWORD');
  _simpanPassword_(email, passwordBaru);
  _hapusSesiEmail_(email);                       // sesi lama ikut diputus
  const sesi = _buatSesi_(email, durasiKey);
  return { ok: true, pesan: 'Password tersimpan. Anda langsung masuk.', token: sesi.token, durasiLabel: sesi.durasiLabel, kedaluwarsa: sesi.kedaluwarsa, profil: profil };
}

// ---------- Langkah 3: OTP + lama sesi ----------
function verifikasiOtpLogin(emailInput, kode, durasiKey) {
  const email = _email_(emailInput);
  const profil = _profil_(email);
  if (!profil) throw new Error('Email tidak terdaftar.');
  // Kode 'LOGIN' hanya terbit setelah password Admin benar. Admin tidak bisa
  // memakai kode 'MASUK', jadi langkah password tidak dapat dilompati.
  const admin = _adalahAdmin_(profil);
  _periksaOtp_(email, kode, admin ? 'LOGIN' : 'MASUK');

  if (admin) {
    const sh = _sheetAuth_();
    const baris = _barisAuth_(sh, email);
    if (baris > 0) sh.getRange(baris, 7).setValue(new Date());
  }

  const sesi = _buatSesi_(email, durasiKey);
  return { ok: true, token: sesi.token, durasiLabel: sesi.durasiLabel, kedaluwarsa: sesi.kedaluwarsa, profil: profil };
}

/** Ganti password dari dalam aplikasi (admin sudah masuk). */
function gantiPasswordAdmin(token, passwordLama, passwordBaru) {
  const profil = verifikasiSesi(token);
  if (!profil) throw new Error('Sesi sudah berakhir. Silakan masuk kembali.');
  if (!_adalahAdmin_(profil)) throw new Error('Akun ini bukan Admin.');
  const email = _email_(profil.email);
  const sh = _sheetAuth_();
  const baris = _barisAuth_(sh, email);
  if (baris === -1) throw new Error('Data password tidak ditemukan.');
  const nilai = sh.getRange(baris, 1, 1, 7).getValues()[0];
  if (nilai[1].toString() !== _sidik_(passwordLama || '', nilai[2].toString(), _HASH_PUTARAN)) {
    throw new Error('Password lama salah.');
  }
  _simpanPassword_(email, passwordBaru);
  _hapusSesiEmail_(email);
  const sesi = _buatSesi_(email, '3j');
  return { ok: true, pesan: 'Password berhasil diganti. Sesi di perangkat lain diputus.', token: sesi.token };
}

/** Alat bantu: cek izin & sisa kuota kirim email tanpa mengirim apa pun. */
function cekIzinEmail() {
  Logger.log('Sisa kuota email hari ini: ' + MailApp.getRemainingDailyQuota());
}

// =====================================================================
// GERBANG KEAMANAN
// ---------------------------------------------------------------------
// Siapa pun yang tahu alamat aplikasi bisa memanggil fungsi server yang
// terbuka. Karena itu hanya fungsi login dan api() yang dibiarkan terbuka.
// Fungsi lain diberi akhiran garis bawah (nama_), yang oleh Apps Script
// otomatis ditutup dari luar. JANGAN menghapus akhiran itu, dan jangan
// menambah fungsi tanpa akhiran kecuali memang boleh dipanggil tanpa login.
//
// api() memeriksa sesi, lalu izin peran, baru menjalankan fungsinya.
// Email pemanggil selalu diambil dari sesi, bukan dari kiriman aplikasi.
// =====================================================================

const _MENU_TABEL = {
  'Guru': 'menu-guru', 'Siswa': 'menu-siswa', 'Mapel': 'menu-mapel', 'Ekskul': 'menu-ekskul', 'TP': 'menu-tp',
  'Pengguna': 'menu-pengguna', 'Maping': 'menu-mapel', 'Agenda': 'menu-pengaturan-rapor'
};

function api(token, nama, args) {
  const profil = _profilSesi_(token);
  if (!profil) throw new Error('SESI_BERAKHIR: Sesi sudah berakhir. Silakan masuk kembali.');
  const daftar = _daftarApi_();
  if (!Object.prototype.hasOwnProperty.call(daftar, nama)) throw new Error('Permintaan tidak dikenal. Muat ulang halaman lalu coba lagi.');
  const a = _akses_(profil);
  const isi = Array.isArray(args) ? args.slice() : [];
  daftar[nama].cek(a, isi);
  const hasil = daftar[nama].fn.apply(null, isi);
  return daftar[nama].saring ? daftar[nama].saring(a, hasil) : hasil;
}

/** Merangkum hak satu pengguna menjadi pertanyaan ya/tidak yang mudah dibaca. */
function _akses_(profil) {
  const peran = profil.roles || [], relasi = profil.relasi || {};
  const punya = r => peran.indexOf(r) !== -1;
  const cocok = (r, nilai) => punya(r) && (relasi[r] || []).some(x =>
    x.toString().toUpperCase() === 'ALL' || (_rapikan_(nilai) !== '' && _rapikan_(x) === _rapikan_(nilai)));
  const admin = punya('Admin');
  return {
    profil: profil, email: _email_(profil.email), admin: admin, punya: punya,
    menu: function () {
      if (admin) return true;
      const izin = punya('Co Admin') ? (relasi['Co Admin'] || []) : [];
      return Array.prototype.slice.call(arguments).some(m => izin.indexOf(m) !== -1);
    },
    mapel: m => cocok('Guru Mapel', m),
    ekskul: e => cocok('Guru Ekskul', e),
    kelas: k => cocok('Wali Kelas', k),
    staf: admin || ['Co Admin', 'Guru Mapel', 'Guru Ekskul', 'Wali Kelas'].some(punya)
  };
}

function _tolak_(pesan) { throw new Error(pesan || 'Akun Anda tidak punya izin untuk tindakan ini.'); }

function _wajibMenu_() {
  const menu = Array.prototype.slice.call(arguments);
  return function (a) { if (!a.menu.apply(null, menu)) _tolak_(); };
}

function _wajibMapel_(a, menu, mapel) {
  if (a.menu.apply(null, menu) || a.mapel(mapel)) return;
  _tolak_((mapel || '').toString().trim() === '' ? 'Pilih mata pelajaran Anda lebih dulu.'
    : 'Mata pelajaran "' + mapel + '" tidak terhubung dengan akun Anda. Minta Admin memeriksa Data Pengguna.');
}

function _wajibKelas_(a, menu, kelas) {
  if (a.menu(menu) || a.kelas(kelas)) return;
  _tolak_('Kelas "' + (kelas || '-') + '" tidak terhubung dengan akun Anda. Minta Admin memeriksa Data Pengguna.');
}

/** Wali kelas hanya boleh menyentuh siswa di kelasnya sendiri. */
function _wajibSiswaKelas_(a, menu, daftarNis) {
  if (a.menu(menu)) return;
  if (!a.punya('Wali Kelas')) _tolak_();
  let kelas = {};
  _baca_('DB_Siswa', 4).forEach(r => { kelas[_rapikan_(r[0])] = r[3]; });
  daftarNis.forEach(nis => {
    if (!a.kelas(kelas[_rapikan_(nis)])) _tolak_('Siswa dengan NIS ' + nis + ' bukan anggota kelas Anda.');
  });
}

/** Setiap baris kiriman diperiksa; satu baris terlarang membatalkan semuanya. */
function _tiapBaris_(daftar, periksa) {
  if (!Array.isArray(daftar) || daftar.length === 0) throw new Error('Tidak ada data yang dikirim.');
  daftar.forEach(periksa);
}

function _wajibTabel_(a, tipe) {
  if (!Object.prototype.hasOwnProperty.call(_MENU_TABEL, tipe)) _tolak_('Jenis data tidak dikenal.');
  if (a.menu(_MENU_TABEL[tipe])) return;
  if (tipe === 'TP' && a.punya('Guru Mapel')) return;       // disaring lagi per mapel
  _tolak_();
}

/**
 * Co Admin yang boleh mengelola pengguna tidak boleh mengangkat Admin,
 * mengubah akun Admin/Co Admin, atau menambah hak untuk dirinya sendiri.
 */
function _wajibBolehAkun_(a, email, peranBaru) {
  if (a.admin) return;
  const tinggi = r => r === 'Admin' || r === 'Co Admin';
  const lama = verifikasiLogin_(email || '');
  if (_email_(email) === a.email || (peranBaru || []).map(r => (r || '').toString().trim()).some(tinggi) || (lama && lama.roles.some(tinggi))) {
    _tolak_('Hanya Admin yang boleh mengatur akun Admin, akun Co Admin, dan akun Anda sendiri.');
  }
}

/** Orang tua tidak menerima daftar seluruh siswa, guru, dan TP. */
function _dropdownUntuk_(a, d) {
  if (a.staf || !d) return d;
  return { mapels: [], ekskuls: [], gurus: [], siswas: [], kelas: [], tps: [], waktu: d.waktu };
}

function _daftarApi_() {
  const bebas = function () { };
  const pakaiEmail = o => Object.assign({}, o || {});
  const tabelSimpan = tipe => function (a, x) { _wajibTabel_(a, tipe); x[0] = pakaiEmail(x[0]); x[0]._email = a.email; };
  const nilaiMapel = menu => function (a, x) {
    x[0] = pakaiEmail(x[0]); x[0].email = a.email;
    _wajibMapel_(a, menu, x[0].mapel);
  };
  const rapor = function (a, x) {
    const d = x[0] = pakaiEmail(x[0]);
    if (d.mode_cetak === 'kelas') _wajibKelas_(a, 'menu-cetak', d.kelas);
    else _wajibSiswaKelas_(a, 'menu-cetak', [d.nis]);
  };
  const deskripsi = function (a, x) {
    const o = x[0] = pakaiEmail(x[0]); o.email = a.email;
    if (a.menu('menu-rekap') || (!(o.mapel || '').toString().trim() && a.kelas(o.kelas))) return;
    _wajibMapel_(a, ['menu-rekap'], o.mapel);
  };
  const pengaturan = _wajibMenu_('menu-pengaturan-rapor');
  const pengguna = _wajibMenu_('menu-pengguna');
  const menuK9 = tipe => tipe === 'us' ? ['menu-nilai-us'] : ['menu-nilai-praktek'];

  return {
    // Umum
    getDashboardData: { cek: bebas, fn: getDashboardData_ },
    getAllDropdownData: { cek: bebas, fn: getAllDropdownData_, saring: _dropdownUntuk_ },
    getRefreshBundle: { cek: bebas, fn: getRefreshBundle_,
      saring: (a, h) => ({ dashboard: h.dashboard, dropdown: _dropdownUntuk_(a, h.dropdown) }) },
    catatAktivitas: { cek: (a, x) => { x[0] = a.email; x[1] = (a.profil.roles || []).join(', '); x[2] = (x[2] || '').toString().substring(0, 100); x[3] = (x[3] || '').toString().substring(0, 500); }, fn: catatAktivitas_ },
    getLogAktivitas: { cek: _wajibMenu_('menu-log'), fn: getLogAktivitas_ },

    // Data master
    getModulData: { cek: (a, x) => { _wajibTabel_(a, x[0]); x[1] = a.email; }, fn: getModulData_ },
    deleteModulData: { cek: (a, x) => {
      _wajibTabel_(a, x[0]); x[2] = a.email;
      const bagian = (x[1] || '').toString().split('||');
      if (x[0] === 'TP') _wajibMapel_(a, ['menu-tp'], bagian[1]);
      if (x[0] === 'Pengguna') _wajibBolehAkun_(a, bagian[0], []);
    }, fn: deleteModulData_ },
    simpanDataGuru: { cek: tabelSimpan('Guru'), fn: simpanDataGuru_ },
    simpanDataSiswa: { cek: tabelSimpan('Siswa'), fn: simpanDataSiswa_ },
    simpanDataMapel: { cek: tabelSimpan('Mapel'), fn: simpanDataMapel_ },
    simpanDataEkskul: { cek: tabelSimpan('Ekskul'), fn: simpanDataEkskul_ },
    simpanDataMaping: { cek: tabelSimpan('Maping'), fn: simpanDataMaping_ },
    simpanDataAgenda: { cek: tabelSimpan('Agenda'), fn: simpanDataAgenda_ },
    isiMapingOtomatis: { cek: _wajibMenu_('menu-mapel'), fn: isiMapingOtomatis_ },
    simpanDataTP: { cek: (a, x) => {
      tabelSimpan('TP')(a, x);
      _wajibMapel_(a, ['menu-tp'], x[0].nama_mapel);
      if (x[0]._old_id) _wajibMapel_(a, ['menu-tp'], x[0]._old_id.toString().split('||')[1]);
    }, fn: simpanDataTP_ },

    // Pengguna
    getPenggunaDetail: { cek: pengguna, fn: getPenggunaDetail_ },
    simpanPenggunaPeran: { cek: (a, x) => {
      pengguna(a); x[0] = pakaiEmail(x[0]);
      _wajibBolehAkun_(a, x[0].email, (x[0].peran || []).map(p => p.role));
    }, fn: simpanPenggunaPeran_ },
    hapusPenggunaSemuaPeran: { cek: (a, x) => { pengguna(a); _wajibBolehAkun_(a, x[0], []); }, fn: hapusPenggunaSemuaPeran_ },
    simpanPenggunaMassal: { cek: (a, x) => { pengguna(a); if (!a.admin) _tiapBaris_(x[0], r => _wajibBolehAkun_(a, r.email, [r.role])); }, fn: simpanPenggunaMassal_ },

    // Nilai
    getDataUntukFormNilai: { cek: (a, x) => _wajibMapel_(a, ['menu-nilai-intra'], x[1]), fn: getDataUntukFormNilai_ },
    simpanNilaiIntraMasal: { cek: (a, x) => _tiapBaris_(x[0], r => _wajibMapel_(a, ['menu-nilai-intra'], r.id_mapel)), fn: simpanNilaiIntraMasal_ },
    getDataUntukFormSts: { cek: (a, x) => _wajibMapel_(a, ['menu-nilai-sts'], x[1]), fn: getDataUntukFormSts_ },
    simpanNilaiStsMasal: { cek: (a, x) => _tiapBaris_(x[0], r => _wajibMapel_(a, ['menu-nilai-sts'], r.id_mapel)), fn: simpanNilaiStsMasal_ },
    getDataUntukFormK9: { cek: (a, x) => _wajibMapel_(a, menuK9(x[2]), x[1]), fn: getDataUntukFormK9_ },
    simpanK9Masal: { cek: (a, x) => _tiapBaris_(x[0], r => _wajibMapel_(a, menuK9(r.tipe), r.id_mapel)), fn: simpanK9Masal_ },
    getDataUntukFormEkstra: { cek: (a, x) => { if (!a.menu('menu-nilai-ekstra') && !a.ekskul(x[1])) _tolak_(); }, fn: getDataUntukFormEkstra_ },
    simpanNilaiEkstraGrid: { cek: (a, x) => _tiapBaris_(x[0], r => { if (!a.menu('menu-nilai-ekstra') && !a.ekskul(r.nama_ekskul)) _tolak_('Ekstrakurikuler "' + r.nama_ekskul + '" tidak terhubung dengan akun Anda.'); }), fn: simpanNilaiEkstraGrid_ },
    pindahNilaiFormatif: { cek: nilaiMapel(['menu-nilai-intra']), fn: pindahNilaiFormatif_ },
    pindahNilaiAsesmen: { cek: nilaiMapel(['menu-nilai-sts']), fn: pindahNilaiAsesmen_ },

    // Presensi, catatan, kokurikuler
    getDataPresensiKelas: { cek: (a, x) => _wajibKelas_(a, 'menu-presensi', x[0]), fn: getDataPresensiKelas_ },
    simpanPresensiMassal: { cek: (a, x) => { _tiapBaris_(x[0], () => { }); _wajibSiswaKelas_(a, 'menu-presensi', x[0].map(r => r.nis)); }, fn: simpanPresensiMassal_ },
    getDataCatatanKelas: { cek: (a, x) => _wajibKelas_(a, 'menu-catatan', x[0]), fn: getDataCatatanKelas_ },
    simpanCatatanMassal: { cek: (a, x) => { _tiapBaris_(x[0], () => { }); _wajibSiswaKelas_(a, 'menu-catatan', x[0].map(r => r.nis)); }, fn: simpanCatatanMassal_ },
    getKokurikuler: { cek: (a, x) => _wajibKelas_(a, 'menu-kokurikuler', x[0]), fn: getKokurikuler_ },
    templateKokurikuler: { cek: (a, x) => _wajibKelas_(a, 'menu-kokurikuler', x[0]), fn: templateKokurikuler_ },
    simpanKokurikuler: { cek: (a, x) => {
      const o = x[0] || {};
      _wajibKelas_(a, 'menu-kokurikuler', o.kelas);
      _tiapBaris_(o.baris, () => { });
      _wajibSiswaKelas_(a, 'menu-kokurikuler', o.baris.map(r => r.nis));
    }, fn: simpanKokurikuler_ },

    // Rekap, katrol, deskripsi AI
    getRekapNilai: { cek: (a, x) => {
      if (a.menu('menu-rekap') || a.punya('Guru Mapel')) return;
      _wajibKelas_(a, 'menu-rekap', (x[0] || {}).kelas);
    }, fn: getRekapNilai_ },
    simpanNilaiRekap: { cek: nilaiMapel(['menu-rekap']), fn: simpanNilaiRekap_ },
    hapusNilaiRekap: { cek: nilaiMapel(['menu-rekap']), fn: hapusNilaiRekap_ },
    getKatrolMapel: { cek: (a, x) => { x[0] = a.email; _wajibMapel_(a, ['menu-katrol'], x[1]); }, fn: getKatrolMapel_ },
    simpanKatrolMapel: { cek: nilaiMapel(['menu-katrol']), fn: simpanKatrolMapel_ },
    hapusKatrolMapel: { cek: (a, x) => { x[0] = a.email; _wajibMapel_(a, ['menu-katrol'], x[1]); }, fn: hapusKatrolMapel_ },
    getDaftarKatrol: { cek: (a, x) => { x[0] = a.email; if (!a.menu('menu-katrol') && !a.punya('Guru Mapel')) _tolak_(); }, fn: getDaftarKatrol_ },
    buatDeskripsiAI: { cek: deskripsi, fn: buatDeskripsiAI_ },
    hapusDeskripsiAI: { cek: deskripsi, fn: hapusDeskripsiAI_ },

    // Pengaturan dan cadangan
    getPengaturanRapor: { cek: pengaturan, fn: getPengaturanRapor_ },
    simpanPengaturanRapor: { cek: pengaturan, fn: simpanPengaturanRapor_ },
    ujiKoneksiAI: { cek: pengaturan, fn: ujiKoneksiAI_ },
    simpanAset: { cek: pengaturan, fn: simpanAset_ },
    hapusAset: { cek: pengaturan, fn: hapusAset_ },
    getAsetSemua: { cek: pengaturan, fn: getAsetSemua_ },
    prosesBackup: { cek: _wajibMenu_('menu-backup'), fn: prosesBackup_ },

    // Cetak
    generateRapor: { cek: rapor, fn: generateRapor_ },
    generateRaporSemester: { cek: rapor, fn: generateRaporSemester_ },
    getRaporAnak: { cek: (a, x) => {
      if (!a.punya('Orang Tua')) _tolak_();
      x[0] = pakaiEmail(x[0]);
      x[0].email_ortu = a.email;
      x[0].mode_cetak = 'siswa';        // orang tua tidak boleh meminta rapor sekelas
    }, fn: getRaporAnak_ }
  };
}
