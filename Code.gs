/**
 * CozyKos Creative Fest 2027: penerima pendaftaran dan Final Submission (Google Apps Script)
 *
 * Data masuk ke satu Google Sheet dengan tiga tab:
 *   - "Kategori A"        pendaftar Hybrid Creative, kode entri HC###
 *   - "Kategori B"        pendaftar Create Your Way, kode entri CYW###
 *   - "Final Submission"  riwayat setiap pengiriman link Reels
 * Saat peserta mengirim Final Submission, baris pendaftarnya di tab kategori ikut diperbarui
 * (kolom Link Reels, Waktu Final Submission, Jumlah Final Submission).
 *
 * CARA PASANG
 * 1. Buka Google Sheet "CozyKos Creative Fest 2027 - Data Peserta" (tab dan header sudah disiapkan),
 *    lalu menu Extensions > Apps Script.
 * 2. Hapus isi Code.gs bawaan, tempel seluruh file ini, lalu simpan.
 * 3. Pilih fungsi `setup` di toolbar, klik Run, lalu izinkan aksesnya.
 *    Tab Kategori A, Kategori B, dan Final Submission dibuat lengkap dengan header.
 * 4. Deploy > New deployment > tipe "Web app".
 *      Execute as: Me
 *      Who has access: Anyone
 *    Klik Deploy, lalu salin URL yang berakhiran /exec.
 * 5. Tempel URL itu ke CONFIG.endpoint di public/index.html, lalu upload ke GitHub.
 * 6. Uji lewat cozyfest.id/#uji. Kode entri uji berawalan TEST- (contoh TEST-HC123).
 *    Sebelum registrasi dibuka, hapus baris uji dan ubah ALLOW_TEST menjadi false,
 *    lalu Deploy > Manage deployments > Edit > Version: New version > Deploy.
 *    Setiap kali kode ini diubah, wajib deploy versi baru dengan cara yang sama.
 */

const CFG = {
  OPEN_AT:         new Date('2026-12-28T01:00:00+07:00'),   // registrasi dibuka
  CLOSE_AT:        new Date('2027-02-16T23:59:59+07:00'),   // registrasi ditutup
  SUBMIT_OPEN_AT:  new Date('2027-01-05T00:00:00+07:00'),   // Final Submission dibuka
  SUBMIT_CLOSE_AT: new Date('2027-02-17T23:59:59+07:00'),   // Final Submission ditutup
  ALLOW_TEST: true,            // ubah ke false sebelum launching
  MIN_AGE: 17,
  TZ: 'Asia/Jakarta',
  TAB_FINAL: 'Final Submission'
};

const CATS = {
  A: { name: 'A Hybrid Creative', prefix: 'HC',  tab: 'Kategori A' },
  B: { name: 'B Create Your Way', prefix: 'CYW', tab: 'Kategori B' }
};

const STATUS = ['Registered', 'Verified', 'Submitted', 'Under Review', 'Revision Required', 'Approved',
  'Published', 'Valid Entry', 'Finalist', 'Winner', 'Tidak Valid', 'Mengundurkan Diri', 'Test'];
const STATUS_PESERTA = ['Mahasiswa', 'Konten Kreator', 'Pekerja', 'Umum'];

const HEADERS = ['Kode Entri', 'Waktu Daftar (WIB)', 'Status', 'Kategori', 'Nama Ketua', 'Tanggal Lahir', 'Usia',
  'Status Peserta', 'Provinsi', 'WhatsApp', 'Instagram', 'TikTok', 'Tipe', 'Jumlah Anggota', 'Nama Anggota',
  'IG Anggota', 'Persetujuan Anggota', 'Sumber Info', 'Versi T&C', 'Waktu Persetujuan T&C',
  'Link Reels', 'Waktu Final Submission', 'Jumlah Final Submission', 'Catatan Admin', 'Halaman Asal'];

const FINAL_HEADERS = ['Waktu (WIB)', 'Kode Entri', 'Kategori', 'Nama Ketua', 'Link Reels',
  'Tautan bisa diakses', 'Versi disetujui', 'Pengiriman ke-', 'Halaman Asal'];

/* ---------- Setup sekali jalan ---------- */
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(CATS).forEach(k => prepareTab_(ss, CATS[k].tab, HEADERS, true));
  prepareTab_(ss, CFG.TAB_FINAL, FINAL_HEADERS, false);
  const first = ss.getSheets()[0];
  if (/^(Sheet|Sheet1|Lembar1|Sheet 1)$/i.test(first.getName()) && first.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(first);
  }
  return 'Siap. Lanjutkan ke Deploy > New deployment.';
}

function prepareTab_(ss, name, headers, isCategory) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setBackground('#10233f').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(isCategory ? 1 : 0);
  sh.getRange(2, 1, sh.getMaxRows() - 1, headers.length).setNumberFormat('@');
  sh.setColumnWidths(1, headers.length, 150);
  if (isCategory) {
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).setAllowInvalid(false).build();
    sh.getRange(2, HEADERS.indexOf('Status') + 1, sh.getMaxRows() - 1, 1).setDataValidation(rule);
    sh.setColumnWidth(1, 120);
  }
}

/* ---------- Endpoint ---------- */
function doGet() {
  return json_({ ok: true, event: 'CozyKos Creative Fest 2027', now: fmt_(new Date()) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (err) {
    return fail_('BUSY', 'Server sedang sibuk. Tunggu sebentar lalu kirim lagi.');
  }
  try {
    const raw = JSON.parse(e && e.postData && e.postData.contents ? e.postData.contents : '{}');
    if (clean_(raw.website, 50)) return json_({ ok: true, id: 'OK' });   // honeypot: abaikan bot
    return raw.action === 'final' ? final_(raw) : register_(raw);
  } catch (err) {
    console.error(err);
    return fail_('ERROR', 'Data belum tersimpan karena gangguan server. Coba kirim lagi beberapa menit lagi.');
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Pendaftaran ---------- */
function register_(raw) {
  const d = parseRegister_(raw);
  const isTest = d.test && CFG.ALLOW_TEST;
  const now = new Date();
  if (!isTest && now < CFG.OPEN_AT) return fail_('CLOSED', 'Registrasi belum dibuka. Pendaftaran mulai 28 Desember 2026 pukul 01.00 WIB.');
  if (!isTest && now > CFG.CLOSE_AT) return fail_('CLOSED', 'Registrasi sudah ditutup pada 16 Februari 2027 pukul 23.59 WIB.');

  const errors = validateRegister_(d);
  if (errors.length) return fail_('INVALID', 'Periksa lagi isian berikut: ' + errors.join('; ') + '.');

  const cat = CATS[d.kategori];
  const sh = SpreadsheetApp.getActive().getSheetByName(cat.tab);
  if (!sh) return fail_('SETUP', 'Formulir belum siap. Hubungi panitia.');

  const dup = findDuplicate_(sh, d, isTest);
  if (dup) return fail_('DUPLICATE', 'Kamu sudah terdaftar di kategori ' + cat.name + ' dengan kode entri ' + dup +
    '. Satu orang hanya boleh punya satu entri per kategori. Kalau ini keliru, hubungi panitia.', { id: dup });

  const code = newCode_(sh, cat.prefix, isTest);
  if (!code) return fail_('FULL', 'Kuota kode entri kategori ini sudah habis. Hubungi panitia.');

  const anggota = d.tipe === 'Tim' ? d.anggota : [];
  const row = {
    'Kode Entri': code,
    'Waktu Daftar (WIB)': fmt_(now),
    'Status': isTest ? 'Test' : 'Registered',
    'Kategori': cat.name,
    'Nama Ketua': d.nama,
    'Tanggal Lahir': d.tanggalLahir,
    'Usia': String(ageOf_(d.tanggalLahir)),
    'Status Peserta': d.statusPeserta,
    'Provinsi': d.provinsi,
    'WhatsApp': d.whatsapp,
    'Instagram': '@' + d.instagram,
    'TikTok': d.tiktok ? '@' + d.tiktok : '',
    'Tipe': d.tipe,
    'Jumlah Anggota': String(anggota.length + 1),
    'Nama Anggota': anggota.map(m => m.nama).join(', '),
    'IG Anggota': anggota.map(m => m.instagram ? '@' + m.instagram : '').filter(Boolean).join(', '),
    'Persetujuan Anggota': d.tipe === 'Tim' ? 'Ya' : '',
    'Sumber Info': d.sumberInfo,
    'Versi T&C': d.tncVersion,
    'Waktu Persetujuan T&C': fmt_(now),
    'Link Reels': '',
    'Waktu Final Submission': '',
    'Jumlah Final Submission': '0',
    'Catatan Admin': '',
    'Halaman Asal': d.halaman
  };
  const values = HEADERS.map(h => safe_(row[h]));
  sh.getRange(sh.getLastRow() + 1, 1, 1, values.length).setNumberFormat('@').setValues([values]);
  return json_({ ok: true, id: code, kategori: d.kategori, test: isTest });
}

function parseRegister_(r) {
  const s = (v, n) => clean_(v, n);
  const anggota = (Array.isArray(r.anggota) ? r.anggota : []).slice(0, 3)
    .map(m => ({ nama: s(m && m.nama, 80), instagram: cleanHandle_(m && m.instagram) }))
    .filter(m => m.nama.length >= 3);
  return {
    kategori: s(r.kategori || r.jalur, 2).toUpperCase(),
    nama: s(r.nama, 80), tanggalLahir: s(r.tanggalLahir, 10),
    statusPeserta: s(r.statusPeserta, 30), provinsi: s(r.provinsi, 40),
    whatsapp: s(r.whatsapp, 16).replace(/\D/g, ''),
    instagram: cleanHandle_(r.instagram), tiktok: cleanHandle_(r.tiktok),
    sumberInfo: s(r.sumberInfo, 60), tipe: r.tipe === 'Tim' ? 'Tim' : 'Individu',
    anggota: anggota, anggotaSetuju: r.anggotaSetuju === true,
    persetujuan: r.persetujuan || {}, tncVersion: s(r.tncVersion, 30),
    test: r.test === true, halaman: s(r.halaman, 200)
  };
}

function validateRegister_(d) {
  const e = [];
  if (!CATS[d.kategori]) e.push('kategori tidak dikenali');
  if (d.nama.length < 3) e.push('nama lengkap');
  const age = ageOf_(d.tanggalLahir);
  if (age < 0) e.push('tanggal lahir');
  else if (age < CFG.MIN_AGE) e.push('usia minimal ' + CFG.MIN_AGE + ' tahun');
  if (STATUS_PESERTA.indexOf(d.statusPeserta) < 0) e.push('status peserta');
  if (!/^[A-Za-z0-9._]{1,30}$/.test(d.instagram)) e.push('username Instagram');
  if (d.tiktok && !/^[A-Za-z0-9._]{2,24}$/.test(d.tiktok)) e.push('username TikTok');
  if (!d.provinsi) e.push('provinsi domisili');
  if (!/^62\d{8,13}$/.test(d.whatsapp)) e.push('nomor WhatsApp');
  if (!d.sumberInfo) e.push('sumber info');
  if (d.tipe === 'Tim') {
    if (!d.anggota.length) e.push('nama anggota tim');
    if (!d.anggotaSetuju) e.push('persetujuan anggota tim');
  }
  if (!(d.persetujuan.syarat && d.persetujuan.tnc)) e.push('semua persetujuan');
  return e;
}

/** Satu orang satu entri per kategori: cek nomor WhatsApp dan Instagram (ketua dan anggota). */
function findDuplicate_(sh, d, isTest) {
  const last = sh.getLastRow();
  if (last < 2) return '';
  const col = h => HEADERS.indexOf(h);
  const data = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const mine = new Set([d.instagram.toLowerCase()].concat(d.anggota.map(m => m.instagram.toLowerCase())).filter(Boolean));
  for (const r of data) {
    const status = String(r[col('Status')]);
    if ((status === 'Test') !== isTest) continue;
    if (status === 'Mengundurkan Diri' || status === 'Tidak Valid') continue;
    if (String(r[col('WhatsApp')]).replace(/\D/g, '') === d.whatsapp) return String(r[col('Kode Entri')]);
    const igs = [r[col('Instagram')]].concat(String(r[col('IG Anggota')]).split(','))
      .map(x => cleanHandle_(String(x)).toLowerCase()).filter(Boolean);
    if (igs.some(x => mine.has(x))) return String(r[col('Kode Entri')]);
  }
  return '';
}

/** Kode acak 3 angka (100–999) yang belum dipakai di tab ini. Contoh: HC546, CYW719, TEST-HC123. */
function newCode_(sh, prefix, isTest) {
  const head = (isTest ? 'TEST-' : '') + prefix;
  const last = sh.getLastRow();
  const used = new Set(last < 2 ? [] : sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]).toUpperCase()));
  const free = [];
  for (let n = 100; n <= 999; n++) if (!used.has(head + n)) free.push(n);
  if (!free.length) return '';
  return head + free[Math.floor(Math.random() * free.length)];
}

/* ---------- Final Submission ---------- */
function final_(raw) {
  const code = clean_(raw.kode, 12).toUpperCase().replace(/\s+/g, '');
  const wa = clean_(raw.whatsapp, 16).replace(/\D/g, '');
  const link = clean_(raw.link, 300);
  const isTest = raw.test === true && CFG.ALLOW_TEST;
  const now = new Date();
  if (!isTest && now < CFG.SUBMIT_OPEN_AT) return fail_('CLOSED', 'Final Submission dibuka mulai 5 Januari 2027 pukul 00.00 WIB.');
  if (!isTest && now > CFG.SUBMIT_CLOSE_AT) return fail_('CLOSED', 'Final Submission sudah ditutup pada 17 Februari 2027 pukul 23.59 WIB.');

  const m = /^(TEST-)?(HC|CYW)(\d{3})$/.exec(code);
  if (!m) return fail_('INVALID', 'Kode entri tidak valid. Contoh kode yang benar: HC123 atau CYW123.');
  if (m[1] && !isTest) return fail_('INVALID', 'Kode entri uji tidak bisa dipakai untuk Final Submission resmi.');
  if (!/^https?:\/\/(www\.|m\.)?instagram\.com\/(reel|reels|p)\/[A-Za-z0-9_-]{5,}/i.test(link))
    return fail_('INVALID', 'Link harus berupa link Instagram Reels, contoh: https://www.instagram.com/reel/AbC123xyz/');
  if (raw.aksesPublik !== true || raw.versiDisetujui !== true) return fail_('INVALID', 'Centang kedua persetujuan.');

  const kategori = m[2] === 'HC' ? 'A' : 'B';
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(CATS[kategori].tab);
  const log = ss.getSheetByName(CFG.TAB_FINAL);
  if (!sh || !log) return fail_('SETUP', 'Formulir belum siap. Hubungi panitia.');

  const last = sh.getLastRow();
  const data = last < 2 ? [] : sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const col = h => HEADERS.indexOf(h);
  const idx = data.findIndex(r => String(r[col('Kode Entri')]).toUpperCase() === code);
  if (idx < 0) return fail_('NOT_FOUND', 'Kode entri ' + code + ' tidak ditemukan. Periksa lagi kodenya, atau hubungi panitia.');
  const r = data[idx];
  if (String(r[col('WhatsApp')]).replace(/\D/g, '') !== wa)
    return fail_('MISMATCH', 'Nomor WhatsApp tidak cocok dengan data pendaftaran kode ' + code + '. Pakai nomor yang sama seperti saat mendaftar.');
  const status = String(r[col('Status')]);
  if (status === 'Tidak Valid' || status === 'Mengundurkan Diri')
    return fail_('INACTIVE', 'Kode entri ' + code + ' sudah tidak aktif. Hubungi panitia.');

  const count = (Number(r[col('Jumlah Final Submission')]) || 0) + 1;
  const rowNum = idx + 2;
  sh.getRange(rowNum, col('Link Reels') + 1, 1, 3).setNumberFormat('@')
    .setValues([[safe_(link), fmt_(now), String(count)]]);
  const logRow = [fmt_(now), code, CATS[kategori].name, String(r[col('Nama Ketua')]), link, 'Ya', 'Ya', String(count), clean_(raw.halaman, 200)];
  log.getRange(log.getLastRow() + 1, 1, 1, logRow.length).setNumberFormat('@').setValues([logRow.map(safe_)]);
  return json_({ ok: true, id: code, kategori: kategori, resubmit: count > 1 });
}

/* ---------- Utilitas ---------- */
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function fail_(code, message, extra) { return json_(Object.assign({ ok: false, code: code, message: message }, extra || {})); }
function fmt_(d) { return Utilities.formatDate(d, CFG.TZ, 'yyyy-MM-dd HH:mm:ss'); }
function clean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max || 200); }
function cleanHandle_(v) { return clean_(v, 40).replace(/^@+/, '').trim(); }
/** Cegah formula injection di Sheets: nilai yang diawali = + - @ diberi tanda kutip. */
function safe_(v) { const s = String(v == null ? '' : v); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function ageOf_(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
  if (!m) return -1;
  const today = Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd').split('-').map(Number);
  let a = today[0] - Number(m[1]);
  if (today[1] < Number(m[2]) || (today[1] === Number(m[2]) && today[2] < Number(m[3]))) a--;
  return a > 120 ? -1 : a;
}
