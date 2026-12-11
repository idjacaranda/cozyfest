/**
 * CozyKos Creative Fest 2027: penerima formulir registrasi (Google Apps Script)
 *
 * CARA PASANG
 * 1. Buat Google Sheet baru (akun organisasi, jangan dibagikan publik).
 * 2. Menu Extensions > Apps Script. Hapus isi Code.gs bawaan, tempel seluruh file ini, simpan.
 * 3. Pilih fungsi `setup` di toolbar, klik Run, lalu izinkan akses (Sheets + kirim email).
 *    Sheet "Registrasi" dibuat lengkap dengan header dan pilihan status.
 * 4. Deploy > New deployment > tipe "Web app".
 *      Execute as: Me
 *      Who has access: Anyone
 *    Klik Deploy, salin URL yang berakhiran /exec.
 * 5. Tempel URL itu ke CONFIG.endpoint di index.html.
 * 6. Uji lewat halaman dengan alamat .../#uji-form. Entri uji berawalan TEST-.
 *    Sebelum launching, hapus baris uji dan ubah ALLOW_TEST menjadi false,
 *    lalu Deploy > Manage deployments > Edit > Version: New version > Deploy.
 *    (Setiap kali kode ini diubah, wajib deploy versi baru dengan cara yang sama.)
 */

const CFG = {
  SHEET_NAME: 'Registrasi',
  OPEN_AT:  new Date('2027-01-01T00:00:00+07:00'),
  CLOSE_AT: new Date('2027-02-15T23:59:59+07:00'),
  ALLOW_TEST: true,            // ubah ke false sebelum launching
  SEND_EMAIL: true,            // email konfirmasi ke peserta
  EVENT_NAME: 'CozyKos Creative Fest 2027',
  SENDER_NAME: 'Panitia CozyKos Creative Fest 2027',
  REPLY_TO: '',                // contoh: 'creativefest@cozykos.id'
  INSTAGRAM: '@cozykosfest',
  MIN_AGE: 17,
  TZ: 'Asia/Jakarta'
};

const JALUR = {
  A: 'A Hybrid Stories', B: 'B Creative Hunt',
  C1: 'C1 A Day in CozyKos', C2: 'C2 Room Tour CozyKos', C3: 'C3 Kuliah dari CozyKos',
  C4: 'C4 Best Room Setup', C5: 'C5 Funny Anak Kos Story', C6: 'C6 Cinematic CozyKos', C7: 'C7 My CozyKos Story'
};

const STATUS = ['Registered', 'Verified', 'Submitted', 'Under Review', 'Revision Required', 'Approved',
  'Published', 'Valid Entry', 'Finalist', 'Winner', 'Tidak Valid', 'Mengundurkan Diri', 'Test'];

const HEADERS = ['ID Entri', 'Waktu Daftar (WIB)', 'Status', 'Jalur', 'Nama Jalur', 'Kategori',
  'Nama Ketua', 'Tanggal Lahir', 'Usia', 'Instagram', 'Email', 'WhatsApp', 'Kota', 'Provinsi',
  'Tipe', 'Jumlah Anggota', 'Nama Anggota', 'IG Anggota', 'Persetujuan Anggota',
  'Domisili Jatim', 'Properti', 'Nama Penghuni', 'Tenant Aktif', 'Kampus', 'Mahasiswa Aktif',
  'Judul Sementara', 'Ikut Penghargaan Performa', 'Sumber Info', 'Versi T&C', 'Waktu Persetujuan T&C',
  'Consent Marketing', 'Catatan Admin', 'Halaman Asal'];

/* ---------- Setup sekali jalan ---------- */
function setup() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CFG.SHEET_NAME);
  if (!sh) sh = ss.insertSheet(CFG.SHEET_NAME);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#10233f').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
  sh.getRange(2, 1, sh.getMaxRows() - 1, HEADERS.length).setNumberFormat('@');
  const statusCol = HEADERS.indexOf('Status') + 1;
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUS, true).setAllowInvalid(false).build();
  sh.getRange(2, statusCol, sh.getMaxRows() - 1, 1).setDataValidation(rule);
  sh.setColumnWidth(1, 170);
  sh.setColumnWidths(2, HEADERS.length - 1, 140);
  return 'Siap. Lanjutkan ke Deploy > New deployment.';
}

/* ---------- Endpoint ---------- */
function doGet() {
  return json_({ ok: true, event: CFG.EVENT_NAME, open: isOpen_(), now: fmt_(new Date()) });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (err) {
    return json_({ ok: false, code: 'BUSY', message: 'Server sedang sibuk. Tunggu sebentar lalu kirim lagi.' });
  }
  try {
    const d = parse_(e);
    if (d.website) return json_({ ok: true, id: 'CKF27-OK' });          // honeypot: diam-diam abaikan bot

    const isTest = d.test === true && CFG.ALLOW_TEST;
    const now = new Date();
    if (!isTest && now < CFG.OPEN_AT) return fail_('CLOSED', 'Registrasi belum dibuka. Pendaftaran mulai 1 Januari 2027 pukul 00.00 WIB.');
    if (!isTest && now > CFG.CLOSE_AT) return fail_('CLOSED', 'Registrasi sudah ditutup pada 15 Februari 2027 pukul 23.59 WIB.');

    const errors = validate_(d);
    if (errors.length) return fail_('INVALID', 'Periksa lagi isian berikut: ' + errors.join('; ') + '.');

    const sh = SpreadsheetApp.getActive().getSheetByName(CFG.SHEET_NAME);
    if (!sh) return fail_('SETUP', 'Formulir belum siap. Hubungi admin.');

    const dup = findDuplicate_(sh, d, isTest);
    if (dup) return fail_('DUPLICATE', 'Kamu sudah terdaftar di jalur ' + JALUR[d.jalur] + ' dengan ID ' + dup +
      '. Satu orang hanya boleh punya satu entri per jalur. Kalau ini keliru, hubungi admin.', { id: dup });

    const id = nextId_(d.jalur, isTest);
    const anggota = Array.isArray(d.anggota) ? d.anggota.slice(0, 3) : [];
    const row = {
      'ID Entri': id,
      'Waktu Daftar (WIB)': fmt_(now),
      'Status': isTest ? 'Test' : 'Registered',
      'Jalur': d.jalur,
      'Nama Jalur': JALUR[d.jalur],
      'Kategori': d.jalur.charAt(0),
      'Nama Ketua': d.nama,
      'Tanggal Lahir': d.tanggalLahir,
      'Usia': String(ageOf_(d.tanggalLahir)),
      'Instagram': '@' + cleanIg_(d.instagram),
      'Email': String(d.email).toLowerCase(),
      'WhatsApp': d.whatsapp,
      'Kota': d.kota,
      'Provinsi': d.provinsi,
      'Tipe': d.tipe === 'Tim' ? 'Tim' : 'Individu',
      'Jumlah Anggota': String(d.tipe === 'Tim' ? anggota.length + 1 : 1),
      'Nama Anggota': anggota.map(m => clean_(m.nama, 80)).join(', '),
      'IG Anggota': anggota.map(m => m.instagram ? '@' + cleanIg_(m.instagram) : '').filter(Boolean).join(', '),
      'Persetujuan Anggota': yn_(d.anggotaSetuju),
      'Domisili Jatim': yn_(d.domisiliJatim),
      'Properti': d.properti,
      'Nama Penghuni': d.namaPenghuni,
      'Tenant Aktif': yn_(d.tenantAktif),
      'Kampus': d.kampus,
      'Mahasiswa Aktif': yn_(d.mahasiswaAktif),
      'Judul Sementara': d.judul,
      'Ikut Penghargaan Performa': d.ikutPerforma ? 'Ya' : 'Tidak',
      'Sumber Info': d.sumberInfo,
      'Versi T&C': d.tncVersion,
      'Waktu Persetujuan T&C': fmt_(now),
      'Consent Marketing': d.marketing ? 'Ya' : 'Tidak',
      'Catatan Admin': '',
      'Halaman Asal': d.halaman
    };
    const values = HEADERS.map(h => safe_(row[h]));
    const r = sh.getLastRow() + 1;
    sh.getRange(r, 1, 1, values.length).setNumberFormat('@').setValues([values]);

    if (CFG.SEND_EMAIL) {
      try { sendConfirmation_(d, id, isTest); } catch (mailErr) { console.warn('Email gagal: ' + mailErr); }
    }
    return json_({ ok: true, id: id, jalur: d.jalur, test: isTest });
  } catch (err) {
    console.error(err);
    return fail_('ERROR', 'Pendaftaran belum tersimpan karena gangguan server. Coba kirim lagi beberapa menit lagi.');
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Validasi ---------- */
function parse_(e) {
  const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
  const d = JSON.parse(raw);
  const s = (v, n) => clean_(v, n);
  return {
    jalur: s(d.jalur, 3).toUpperCase(),
    nama: s(d.nama, 80), tanggalLahir: s(d.tanggalLahir, 10),
    instagram: s(d.instagram, 31), kota: s(d.kota, 60), provinsi: s(d.provinsi, 40),
    email: s(d.email, 100), whatsapp: s(d.whatsapp, 16).replace(/\D/g, ''),
    tipe: s(d.tipe, 10), anggota: Array.isArray(d.anggota) ? d.anggota : [],
    anggotaSetuju: d.anggotaSetuju, domisiliJatim: d.domisiliJatim,
    properti: s(d.properti, 40), namaPenghuni: s(d.namaPenghuni, 80), tenantAktif: d.tenantAktif,
    kampus: s(d.kampus, 100), mahasiswaAktif: d.mahasiswaAktif,
    judul: s(d.judul, 100), ikutPerforma: d.ikutPerforma === true, sumberInfo: s(d.sumberInfo, 60),
    persetujuan: d.persetujuan || {}, marketing: d.marketing === true,
    tncVersion: s(d.tncVersion, 30), test: d.test === true, website: s(d.website, 50), halaman: s(d.halaman, 200)
  };
}

function validate_(d) {
  const e = [];
  if (!JALUR[d.jalur]) e.push('jalur tidak dikenali');
  if (d.nama.length < 3) e.push('nama lengkap');
  const age = ageOf_(d.tanggalLahir);
  if (age < 0) e.push('tanggal lahir');
  else if (age < CFG.MIN_AGE) e.push('usia minimal ' + CFG.MIN_AGE + ' tahun');
  if (!/^[A-Za-z0-9._]{1,30}$/.test(cleanIg_(d.instagram))) e.push('username Instagram');
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(d.email)) e.push('email');
  if (!/^62\d{8,13}$/.test(d.whatsapp)) e.push('nomor WhatsApp');
  if (d.kota.length < 3) e.push('kota domisili');
  if (!d.provinsi) e.push('provinsi domisili');
  if (!d.sumberInfo) e.push('sumber info');
  if (d.tipe === 'Tim') {
    const named = d.anggota.filter(m => m && clean_(m.nama, 80).length >= 3);
    if (!named.length) e.push('nama anggota tim');
    if (d.anggota.length > 3) e.push('maksimal 4 orang per tim');
    if (d.anggotaSetuju !== true) e.push('persetujuan anggota tim');
  }
  if (d.jalur === 'B') {
    if (d.provinsi !== 'Jawa Timur') e.push('kategori B khusus domisili Jawa Timur');
    if (d.domisiliJatim !== true) e.push('pernyataan domisili Jawa Timur');
  }
  if (d.jalur.charAt(0) === 'C') {
    if (!d.properti) e.push('properti CozyKos');
    if (d.namaPenghuni.length < 3) e.push('nama penghuni terdaftar');
    if (d.tenantAktif !== true) e.push('pernyataan status penghuni');
  }
  if (d.jalur === 'C3') {
    if (d.kampus.length < 3) e.push('nama kampus');
    if (d.mahasiswaAktif !== true) e.push('pernyataan mahasiswa aktif');
  }
  const p = d.persetujuan;
  if (!(p.syarat && p.orisinal && p.periode && p.verifikasi && p.tnc)) e.push('semua persetujuan wajib');
  return e;
}

/** Satu orang satu entri per jalur: cek email & Instagram (ketua dan anggota) di jalur yang sama. */
function findDuplicate_(sh, d, isTest) {
  const last = sh.getLastRow();
  if (last < 2) return '';
  const col = h => HEADERS.indexOf(h);
  const data = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const mine = new Set([cleanIg_(d.instagram).toLowerCase()]);
  (d.anggota || []).forEach(m => { if (m && m.instagram) mine.add(cleanIg_(m.instagram).toLowerCase()); });
  const email = String(d.email).toLowerCase();
  for (const r of data) {
    const status = String(r[col('Status')]);
    if ((status === 'Test') !== isTest) continue;
    if (status === 'Mengundurkan Diri' || status === 'Tidak Valid') continue;
    if (String(r[col('Jalur')]) !== d.jalur) continue;
    if (String(r[col('Email')]).toLowerCase() === email) return String(r[col('ID Entri')]);
    const igs = [r[col('Instagram')]].concat(String(r[col('IG Anggota')]).split(','))
      .map(x => cleanIg_(String(x)).toLowerCase()).filter(Boolean);
    if (igs.some(x => mine.has(x))) return String(r[col('ID Entri')]);
  }
  return '';
}

/* ---------- ID entri: CKF27-A-0001, CKF27-C3-0012, TEST-CKF27-B-001 ---------- */
function nextId_(jalur, isTest) {
  const props = PropertiesService.getScriptProperties();
  const key = (isTest ? 'test_' : 'seq_') + jalur;
  const n = Number(props.getProperty(key) || 0) + 1;
  props.setProperty(key, String(n));
  return isTest ? 'TEST-CKF27-' + jalur + '-' + pad_(n, 3) : 'CKF27-' + jalur + '-' + pad_(n, 4);
}

/* ---------- Email konfirmasi ---------- */
function sendConfirmation_(d, id, isTest) {
  const verif = { A: 'Panitia mengecek syarat umum kamu.', B: 'Panitia mengecek domisili Jawa Timur. Siapkan KTP atau dokumen domisili, nanti diminta lewat kanal privat.', C: 'ME atau MyCozyKos mengecek status penghuni.' }[d.jalur.charAt(0)];
  const subject = (isTest ? '[UJI] ' : '') + 'ID entri ' + id + ' | ' + CFG.EVENT_NAME;
  const html =
    '<div style="font-family:Arial,sans-serif;font-size:15px;color:#10233f;line-height:1.6;max-width:560px">' +
    '<p>Halo ' + esc_(d.nama) + ',</p>' +
    '<p>Pendaftaran kamu untuk <b>' + esc_(JALUR[d.jalur]) + '</b> sudah kami terima.</p>' +
    '<p style="font-size:22px;font-weight:bold;font-family:monospace;background:#f1f7fe;padding:12px 16px;border-left:5px solid #d6a43c">' + esc_(id) + '</p>' +
    '<p>Simpan ID ini. Kamu akan memakainya saat pre-screening dan final submission.</p>' +
    '<p><b>Langkah berikutnya</b></p><ol>' +
    '<li>' + verif + ' Paling lama 2 hari kerja.</li>' +
    '<li>Unduh guidebook dan Creative Asset Kit di halaman resmi.</li>' +
    '<li>Kirim video ke pre-screening sebelum upload ke Instagram. Periode upload resmi 20 Januari–17 Februari 2027.</li></ol>' +
    '<p>Panitia tidak pernah meminta biaya, password, atau kode OTP. Informasi resmi hanya dari ' + CFG.INSTAGRAM + ' dan halaman pendaftaran.</p>' +
    '<p>Salam,<br>' + CFG.SENDER_NAME + '</p></div>';
  const opt = { to: d.email, subject: subject, htmlBody: html, name: CFG.SENDER_NAME };
  if (CFG.REPLY_TO) opt.replyTo = CFG.REPLY_TO;
  MailApp.sendEmail(opt);
}

/* ---------- Utilitas ---------- */
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function fail_(code, message, extra) { return json_(Object.assign({ ok: false, code: code, message: message }, extra || {})); }
function isOpen_() { const n = new Date(); return n >= CFG.OPEN_AT && n <= CFG.CLOSE_AT; }
function fmt_(d) { return Utilities.formatDate(d, CFG.TZ, 'yyyy-MM-dd HH:mm:ss'); }
function pad_(n, w) { return String(n).padStart(w, '0'); }
function yn_(v) { return v === true ? 'Ya' : v === false ? 'Tidak' : ''; }
function clean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max || 200); }
function cleanIg_(v) { return clean_(v, 40).replace(/^@+/, '').trim(); }
function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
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
