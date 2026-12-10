/**
 * Booking PTI (Parent-Teacher Interview) — backend Google Apps Script
 *
 * Dua halaman dari satu Web App:
 *   Orang tua : <URL web app>              → pilih jadwal, tanpa login
 *   Admin     : <URL web app>?page=admin   → login email + password
 *
 * Data disimpan di Google Sheet tempat script ini dipasang:
 *   "Guru"        daftar guru + pengaturan slot
 *   "Booking"     semua booking orang tua
 *   "Pengaturan"  judul, info, buka/tutup pendaftaran
 * Akun admin (email + hash password) disimpan di Script Properties, bukan di Sheet.
 */

const SH = { T: 'Guru', B: 'Booking', S: 'Pengaturan', W: 'Tunggu' };
const W_COLS = ['id', 'teacherId', 'teacherName', 'studentClass', 'parentName', 'studentName', 'email', 'createdAt', 'status']; // daftar tunggu: status Menunggu / Diberi tahu
// unit = bidang studi, kelas = keterangan level, classes = kelas yang diajar (dipisah "|")
const T_COLS = ['id', 'name', 'unit', 'kelas', 'room', 'email', 'dates', 'start', 'end', 'duration', 'gap', 'active', 'classes', 'breakStart', 'breakEnd', 'modes', 'cat', 'meet', 'breakStart2', 'breakEnd2'];
// cat: 'kelas' = guru kelas, 'bidang' = guru bidang studi, 'tasmi' = tasmi
const CATS = ['kelas', 'bidang', 'tasmi'];
// modes: 'both' = tatap muka & online, 'online' = hanya online, 'offline' = hanya tatap muka
const MODES = ['both', 'online', 'offline'];
const B_COLS = ['code', 'teacherId', 'teacherName', 'room', 'date', 'time', 'end', 'parentName', 'studentName',
  'studentClass', 'email', 'mode', 'topic', 'status', 'createdAt', 'updatedAt',
  'reqDate', 'reqTime', 'reqEnd', 'reqNote', 'reqAt',
  'ppi', 'pair', 'munTime', 'munName', 'attend']; // attend = kehadiran: '' / Hadir / Tidak hadir. ppi = siswa PPI; pair = kode booking induk (baris munaqosyah); munTime/munName = bagian munaqosyah di akhir sesi homeroom. req* = permintaan pindah jadwal dari orang tua (menunggu admin)
const DEFAULT_SETTINGS = {
  title: 'Pendaftaran PTI',
  subtitle: 'SD Binekas · Semester 1 TA 2026/2027',
  info: 'Senin–Selasa, 21–22 Desember 2026.\nHomeroom Teachers dan Subject Teachers: 15 menit per sesi.\nMohon datang 5 menit sebelum jadwal. Untuk sesi online, Homeroom Teachers menghubungi melalui video call WhatsApp, sedangkan Subject Teachers memakai Google Meet (link dikirim otomatis ke email Anda setelah mendaftar).',
  open: 'true',
  publicUrl: '', // alamat halaman (mis. GitHub Pages). Kosong = pakai URL Web App Apps Script
  notifyEmail: 'pti.sdbinekas@gmail.com', // email panitia: semua notifikasi (booking baru, batal, minta pindah) masuk ke sini; juga jadi Reply-To email orang tua
  classCfg: '', // JSON pengaturan per kelas: {"1 Akasia":{n,ppi,start,end,bs,be,nb}}
  contact: ''   // kontak admin yang tampil untuk orang tua, mis. "TU SD Binekas: 0812-xxxx (WA) / pti.sdbinekas@gmail.com"
};

const SESSION_SECONDS = 6 * 60 * 60;

/* ================= Web app ================= */

function doGet(e) {
  setup();
  const page = e && e.parameter && e.parameter.page === 'admin' ? 'admin' : 'parent';
  const t = HtmlService.createTemplateFromFile('Index');
  t.page = page;
  t.view = e && e.parameter && e.parameter.view === 'cek' ? 'cek' : '';
  t.code = e && e.parameter ? String(e.parameter.code || '').toUpperCase().replace(/[^A-Z0-9-]/g, '').slice(0, 12) : '';
  const s = getSettings_();
  return t.evaluate()
    .setTitle(page === 'admin' ? 'Admin PTI' : (s.title || 'Booking PTI'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ================= API JSON (dipakai halaman di GitHub Pages) ================= */
const API_FNS = ['getPublicData', 'createBooking', 'findBooking', 'findBookings', 'cancelBooking', 'requestReschedule', 'cancelRequest',
  'adminLogin', 'adminForgotPassword', 'adminResetPassword', 'adminLogout', 'adminData', 'adminSaveTeacher', 'adminDeleteTeacher', 'adminBulk', 'adminSaveBooking',
  'adminCancelBooking', 'adminResolveRequest', 'adminSendReminder', 'adminSaveSettings', 'adminSaveAdmin', 'adminDeleteAdmin',
  'adminExport', 'adminListExports', 'adminNewProject', 'joinWaitlist', 'adminSetAttend', 'adminSendTeacherSummary', 'teacherSchedule', 'adminGridSave'];

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (API_FNS.indexOf(req.fn) < 0) throw new Error('Fungsi tidak dikenal.');
    if (!PropertiesService.getScriptProperties().getProperty('ADMINS')) setup();
    out = { ok: true, data: globalThis[req.fn].apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Jalankan sekali dari editor (pilih "setup" lalu Run): membuat sheet dan akun admin pertama. */
function setup() {
  sheet_(SH.T, T_COLS);
  sheet_(SH.B, B_COLS);
  const s = sheet_(SH.S, ['key', 'value']);
  if (s.getLastRow() < 2) {
    const rows = Object.keys(DEFAULT_SETTINGS).map(k => [k, DEFAULT_SETTINGS[k]]);
    s.getRange(2, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
  }
  const admins = getAdmins_();
  if (!Object.keys(admins).length) {
    const owner = (Session.getEffectiveUser().getEmail() || 'admin@sekolah.id').toLowerCase();
    const pw = 'PTI-' + Utilities.getUuid().slice(0, 8);   // password awal acak, lihat di Execution log
    admins[owner] = hashPw_(pw);
    saveAdmins_(admins);
    console.log('Admin pertama: ' + owner + ' / password awal: ' + pw + ' — segera ganti di menu Akun admin.');
  }
}

/**
 * Opsional: jalankan sekali untuk mengisi semua guru dari form Jotform PTI:
 *   - 12 guru bidang studi (sesi 15 menit) → AKTIF
 *   - 15 guru kelas (sesi 30 menit)       → TIDAK AKTIF (nyalakan dari halaman admin)
 *   - 15 tasmi per kelas (sesi 15 menit)  → TIDAK AKTIF (nyalakan dari halaman admin)
 * Semua: 21–22 Des 2026, 08:00–16:00, istirahat 11:30–12:30. Nama yang sudah ada tidak akan dobel.
 */
function isiDataGuruBinekas() {
  setup();
  const C = ['1 Gumujeng', '1 Someah', '2 Gentur', '2 Rancage', '3 Calakan', '3 Rancingeus', '3 Singer', '4 Gumanti', '4 Jatmika',
    '4 Marahmay', '5 Binangkit', '5 Macakal', '5 Rucita', '6 Gumilang', '6 Sonagar', '6 Parigel'];
  const lv = (a, b) => C.filter(c => +c[0] >= a && +c[0] <= b).join('|');
  const base = { room: '', email: '', dates: '2026-12-21,2026-12-22', start: '08:00', end: '16:00', gap: '0', breakStart: '11:30', breakEnd: '12:30', breakStart2: '09:00', breakEnd2: '09:30', modes: 'both' };
  const list = [];
  [['Pak Anggi', 'Sport', 'Level 1–3', 1, 3], ['Pak Yopi', 'Music', 'Level 1–4', 1, 4], ['Pak Agam', 'Sport', 'Level 4–6', 4, 6],
    ['Pak Aldy', 'Music', 'Level 5–6', 5, 6], ['Bu Irena Putri', 'Berenang', 'Perempuan · Level 1–6', 1, 6], ['Pak Riffa', 'Berenang', 'Laki-laki · Level 3–4', 3, 4],
    ['Pak Teguh', 'Religion', 'Level 5–6', 5, 6], ['Bu Tirani', 'Religion', 'Level 1–2', 1, 2], ['Pak Yana', 'Budaya Jawa Barat', 'Level 1–6', 1, 6],
    ['Bu Pirda', 'Religion', 'Level 3–4', 3, 4], ['Ms Devina', 'English', 'Level 1–4', 1, 4], ['Ms Indah', 'English', 'Level 5–6', 5, 6]]
    .forEach(g => list.push(Object.assign({}, base, { name: g[0], cat: 'bidang', unit: g[1], kelas: g[2], classes: lv(g[3], g[4]), duration: '15', active: 'true' })));
  C.filter(c => c !== '6 Parigel').forEach(c => {
    const nm = c.slice(2);
    list.push(Object.assign({}, base, { name: 'Kelas ' + nm, cat: 'kelas', unit: '', kelas: 'Level ' + c[0], classes: c, duration: '30', active: 'false' }));
    list.push(Object.assign({}, base, { name: 'Munaqosyah ' + c, cat: 'tasmi', unit: '', kelas: 'Level ' + c[0], classes: c, duration: '15', active: 'false' }));
  });
  const have = new Set(rows_(SH.T, T_COLS).map(t => t.name.toLowerCase()));
  list.forEach((t, i) => {
    if (have.has(t.name.toLowerCase())) return;
    t.id = 'G' + (Date.now() + i).toString(36).toUpperCase();
    append_(SH.T, T_COLS, t);
  });
}

/* ================= API halaman orang tua (tanpa login) ================= */

function getPublicData() {
  const teachers = rows_(SH.T, T_COLS).filter(t => isOn_(t.active)).map(t => { const c = Object.assign({}, t); delete c.email; delete c.meet; return c; });
  const all = rows_(SH.B, B_COLS);
  const taken = Array.from(occupied_(all, ''));
  const st = getSettings_(); delete st.notifyEmail;
  return { settings: st, teachers: teachers, taken: taken, busy: busyList_(all, '') };
}

/** Link Google Meet guru, hanya untuk booking online (tidak pernah ikut data publik). */
function meetOf_(b) {
  if (!b || b.mode !== 'Online') return '';
  const t = rows_(SH.T, T_COLS).find(x => x.id === b.teacherId);
  return t && t.meet && catOf_(t) === 'bidang' ? t.meet : ''; // homeroom & munaqosyah: video call WhatsApp, bukan Meet
}
function tObj_(b) { return rows_(SH.T, T_COLS).find(x => x.id === b.teacherId) || {}; }
function withMeet_(b) { return b ? Object.assign({}, b, { meet: meetOf_(b) }) : b; }

function createBooking(p) {
  const b = withLock_(() => saveBooking_(p || {}, { admin: false }));
  const s = getSettings_(), t = rows_(SH.T, T_COLS).find(x => x.id === b.teacherId) || {};
  mailParent_(b, s, 'baru');
  mailSchool_(b, s, 'baru');
  if (t.email) mailTeacher_(b, t, s);
  return withMeet_(b);
}

function findBooking(code, email) {
  const b = findOwn_(code, email);
  if (!b) throw new Error('Booking tidak ditemukan. Periksa kode dan email yang dipakai saat mendaftar.');
  return withMeet_(b);
}

/** Semua jadwal satu orang tua (cukup email). Baris munaqosyah otomatis tidak ditampilkan terpisah; sudah ada di rincian jadwal homeroom. */
function findBookings(email) {
  email = String(email || '').trim().toLowerCase();
  if (!/^\S+@\S+\.\S+$/.test(email)) throw new Error('Format email belum benar.');
  const list = rows_(SH.B, B_COLS).filter(b => !b.pair && String(b.email).toLowerCase() === email)
    .sort((a, b) => (a.status === b.status ? 0 : a.status === 'Aktif' ? -1 : 1) || (a.date + a.time).localeCompare(b.date + b.time));
  if (!list.length) throw new Error('Belum ada jadwal dengan email ini. Pastikan email sama dengan yang dipakai saat mendaftar.');
  return list.map(withMeet_);
}

function cancelBooking(code, email) {
  const res = withLock_(() => {
    const b = findOwn_(code, email);
    if (!b) throw new Error('Booking tidak ditemukan.');
    b.status = 'Dibatalkan';
    b.updatedAt = now_();
    syncPair_(b, rows_(SH.B, B_COLS));
    update_(SH.B, B_COLS, b);
    return b;
  });
  mailSchool_(res, getSettings_(), 'batal');
  notifyWaitlist_(res.teacherId);
  return res;
}

/** Orang tua mengajukan pindah jam (guru yang sama). Jam baru ditahan, jadwal lama tetap berlaku sampai admin menyetujui. */
function requestReschedule(code, email, date, time, note) {
  const res = withLock_(() => {
    const b = findOwn_(code, email);
    if (!b) throw new Error('Booking tidak ditemukan.');
    if (b.status !== 'Aktif') throw new Error('Booking ini sudah dibatalkan.');
    if (b.reqDate) throw new Error('Masih ada permintaan pindah yang menunggu admin. Batalkan dulu permintaan itu jika ingin memilih jam lain.');
    const t = rows_(SH.T, T_COLS).find(x => x.id === b.teacherId);
    if (!t) throw new Error('Guru tidak ditemukan. Silakan hubungi admin.');
    const allT = rows_(SH.T, T_COLS).filter(x => isOn_(x.active));
    const slot = slotsFor_(forCls_(t, b.studentClass), toMin_(b.end) - toMin_(b.time), dayFor_(allT, catOf_(t), b.studentClass)).find(x => x.date === date && x.time === time);
    if (!slot) throw new Error('Jam tersebut tidak tersedia.');
    if (slot.date === b.date && slot.time === b.time) throw new Error('Itu jadwal Anda yang sekarang. Pilih jam lain.');
    const allB = rows_(SH.B, B_COLS);
    if (clash_(allB, t.id, slot.date, slot.time, slot.end, b.code)) throw new Error('Maaf, jam ini sudah diambil. Silakan pilih jam lain.');
    const ov = parentClash_(allB, String(b.email).toLowerCase(), slot.date, slot.time, fromMin_(toMin_(slot.end) + (catOf_(t) === 'kelas' ? MUN : 0)), b.code);
    if (ov) throw new Error('Jam ini bertabrakan dengan jadwal Anda yang lain: ' + ov.teacherName + ' pukul ' + ov.time + '–' + ov.end + '. Pilih jam lain.');
    b.reqDate = slot.date; b.reqTime = slot.time; b.reqEnd = slot.end; b.reqNote = clean_(note, 300); b.reqAt = now_();
    update_(SH.B, B_COLS, b);
    return b;
  });
  const s = getSettings_();
  mailParent_(res, s, 'minta');
  mailAdmins_(res, s);
  return withMeet_(res);
}

function cancelRequest(code, email) {
  return withLock_(() => {
    const b = findOwn_(code, email);
    if (!b) throw new Error('Booking tidak ditemukan.');
    clearReq_(b); update_(SH.B, B_COLS, b);
    return withMeet_(b);
  });
}

function clearReq_(b) { b.reqDate = ''; b.reqTime = ''; b.reqEnd = ''; b.reqNote = ''; b.reqAt = ''; }

/** Semua jam yang terpakai: jadwal booking aktif + jam yang sedang diminta (ditahan). exceptCode = abaikan booking ini. */
function occupied_(all, exceptCode) {
  const set = new Set();
  all.forEach(b => {
    if (b.status !== 'Aktif' || b.code === exceptCode) return;
    set.add(b.teacherId + '|' + b.date + '|' + b.time);
    if (b.reqDate) set.add(b.teacherId + '|' + b.reqDate + '|' + b.reqTime);
  });
  return set;
}

/** Interval terpakai [guru, tanggal, menitMulai, menitSelesai] — dipakai untuk cek tabrakan (sesi bisa 10/15/30 menit). */
function busyList_(all, ex) {
  const o = [];
  all.forEach(b => {
    if (b.status !== 'Aktif' || b.code === ex || (ex && b.pair === ex)) return;
    o.push([b.teacherId, b.date, toMin_(b.time), toMin_(b.end)]);
    if (b.reqDate) o.push([b.teacherId, b.reqDate, toMin_(b.reqTime), toMin_(b.reqEnd)]);
  });
  return o;
}
/** Jadwal aktif milik email yang sama dan bertumpuk waktu (orang tua tidak bisa di dua tempat). ex = kode yang diabaikan (beserta pasangan munaqosyah-nya). */
function parentClash_(all, email, date, s, e, ex) {
  const a = toMin_(s), z = toMin_(e);
  return all.find(x => x.status === 'Aktif' && (!ex || (x.code !== ex && x.pair !== ex)) && String(x.email).toLowerCase() === email &&
    x.date === date && toMin_(x.time) < z && toMin_(x.end) > a) || null;
}
function clash_(all, tid, date, s, e, ex) {
  const a = toMin_(s), z = toMin_(e);
  return busyList_(all, ex).some(x => x[0] === tid && x[1] === date && x[2] < z && a < x[3]);
}
/** Samakan baris munaqosyah dengan booking induknya (tanggal, jam akhir, data anak, status). */
function syncPair_(b, all) {
  all.filter(x => x.pair === b.code).forEach(x => {
    x.date = b.date; x.time = b.end; x.end = fromMin_(toMin_(b.end) + MUN);
    ['parentName', 'studentName', 'studentClass', 'email', 'mode', 'status'].forEach(k => x[k] = b[k]);
    x.updatedAt = b.updatedAt;
    update_(SH.B, B_COLS, x);
    b.munTime = x.time; b.munName = x.teacherName;
  });
}

/* ================= API halaman admin (email + password) ================= */

/** Lupa password: kirim kode 6 angka (berlaku 15 menit) ke email admin. Jawaban selalu sama agar email admin tidak bisa ditebak. */
function adminForgotPassword(email) {
  email = String(email || '').trim().toLowerCase();
  if (!/^\S+@\S+\.\S+$/.test(email)) throw new Error('Format email belum benar.');
  const cache = CacheService.getScriptCache();
  if (getAdmins_()[email] && !cache.get('rstlock_' + email)) {
    const code = String(100000 + parseInt(Utilities.getUuid().replace(/\D/g, '').slice(0, 6).padEnd(6, '7'), 10) % 900000);
    const h = hashPw_(code);
    cache.put('rst_' + email, JSON.stringify({ salt: h.salt, hash: h.hash, tries: 0 }), 900);
    cache.put('rstlock_' + email, '1', 60);
    const s = getSettings_();
    try {
      send_({ to: email, name: s.title || 'PTI', subject: 'Kode reset password Admin PTI',
        body: 'Kode reset password Admin PTI Anda: ' + code + '\n\nKode berlaku 15 menit. Jika Anda tidak meminta reset, abaikan email ini.',
        htmlBody: '<div style="font-family:Arial,sans-serif;font-size:15px;color:#16172a"><p>Kode reset password Admin PTI Anda:</p><p style="font-size:32px;font-weight:800;letter-spacing:6px;color:#241c80;margin:8px 0">' + code + '</p><p>Kode berlaku 15 menit. Jika Anda tidak meminta reset, abaikan email ini.</p></div>' });
    } catch (err) { console.error('Gagal kirim kode reset: ' + err); }
  }
  return true;
}
/** Setelah kode dari email benar, password baru disimpan. */
function adminResetPassword(email, code, newPassword) {
  email = String(email || '').trim().toLowerCase();
  if (String(newPassword || '').length < 8) throw new Error('Password minimal 8 karakter.');
  const cache = CacheService.getScriptCache(), raw = cache.get('rst_' + email);
  const bad = new Error('Kode salah atau sudah kedaluwarsa. Minta kode baru.');
  if (!raw || !getAdmins_()[email]) { Utilities.sleep(1200); throw bad; }
  const r = JSON.parse(raw);
  if (r.tries >= 5) { cache.remove('rst_' + email); throw bad; }
  if (hashPw_(String(code || '').trim(), r.salt).hash !== r.hash) {
    r.tries++; cache.put('rst_' + email, JSON.stringify(r), 900); Utilities.sleep(1200); throw bad;
  }
  const lock = LockService.getScriptLock(); lock.waitLock(45000);
  try { const a = getAdmins_(); a[email] = hashPw_(String(newPassword)); saveAdmins_(a); } finally { lock.releaseLock(); }
  cache.remove('rst_' + email);
  return true;
}

function adminLogin(email, password) {
  email = String(email || '').trim().toLowerCase();
  const a = getAdmins_()[email];
  if (!a || hashPw_(String(password || ''), a.salt).hash !== a.hash) {
    Utilities.sleep(1200);
    throw new Error('Email atau password salah.');
  }
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + token, email, SESSION_SECONDS);
  return { token: token, email: email };
}

function adminLogout(token) {
  CacheService.getScriptCache().remove('tok_' + token);
  return true;
}

function adminData(token) {
  const me = auth_(token);
  const url = appUrl_();
  return {
    me: me, admins: Object.keys(getAdmins_()).sort(), parentUrl: url, adminUrl: adminLink_(),
    sheetUrl: (() => { try { const ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(REKAP) || sheet_(SH.B, B_COLS); return ss.getUrl() + '#gid=' + sh.getSheetId(); } catch (e) { return ''; } })(),
    settings: getSettings_(), teachers: rows_(SH.T, T_COLS), bookings: rows_(SH.B, B_COLS), waitlist: rows_(SH.W, W_COLS),
    tkeys: rows_(SH.T, T_COLS).reduce((o, t) => { o[t.id] = tKey_(t.id); return o; }, {})
  };
}

function adminSaveTeacher(token, t) {
  auth_(token);
  t = t || {};
  const rec = {};
  T_COLS.forEach(c => rec[c] = clean_(t[c], c === 'dates' || c === 'classes' ? 2000 : 200));
  if (!rec.name) throw new Error('Nama guru wajib diisi.');
  rec.dates = rec.dates.split(',').map(s => s.trim()).filter(s => /^\d{4}-\d{2}-\d{2}$/.test(s)).sort().join(',');
  if (!/^\d{2}:\d{2}$/.test(rec.start) || !/^\d{2}:\d{2}$/.test(rec.end)) throw new Error('Format jam harus HH:MM.');
  if (toMin_(rec.end) <= toMin_(rec.start)) throw new Error('Jam selesai harus setelah jam mulai.');
  if (rec.breakStart || rec.breakEnd) {
    if (!/^\d{2}:\d{2}$/.test(rec.breakStart) || !/^\d{2}:\d{2}$/.test(rec.breakEnd) || toMin_(rec.breakEnd) <= toMin_(rec.breakStart)) throw new Error('Jam istirahat belum benar.');
  }
  if (rec.breakStart2 || rec.breakEnd2) {
    if (!/^\d{2}:\d{2}$/.test(rec.breakStart2) || !/^\d{2}:\d{2}$/.test(rec.breakEnd2) || toMin_(rec.breakEnd2) <= toMin_(rec.breakStart2)) throw new Error('Jam istirahat ke-2 belum benar.');
  }
  rec.duration = String(Math.max(5, parseInt(rec.duration, 10) || 15));
  rec.gap = String(Math.max(0, parseInt(rec.gap, 10) || 0));
  rec.active = rec.active === 'false' ? 'false' : 'true';
  rec.modes = MODES.indexOf(rec.modes) >= 0 ? rec.modes : 'both';
  rec.cat = CATS.indexOf(rec.cat) >= 0 ? rec.cat : 'bidang';
  if (rec.meet && !/^https:\/\/meet\.google\.com\/[a-z0-9-]+$/i.test(rec.meet)) throw new Error('Link Google Meet harus berbentuk https://meet.google.com/xxx-xxxx-xxx');
  return withLock_(() => {
    if (!rec.id) {
      rec.id = 'G' + Date.now().toString(36).toUpperCase();
      append_(SH.T, T_COLS, rec);
    } else {
      if (!update_(SH.T, T_COLS, rec)) throw new Error('Guru tidak ditemukan.');
      rows_(SH.B, B_COLS).filter(b => b.teacherId === rec.id && (b.teacherName !== rec.name || b.room !== rec.room)).forEach(b => {
        b.teacherName = rec.name; b.room = rec.room; update_(SH.B, B_COLS, b);
      });
    }
    return true;
  });
}

function adminDeleteTeacher(token, id) {
  auth_(token);
  return withLock_(() => {
    if (rows_(SH.B, B_COLS).some(b => b.teacherId === id && b.status === 'Aktif')) {
      throw new Error('Guru ini masih punya booking aktif. Batalkan atau pindahkan dulu bookingnya, atau sembunyikan gurunya saja.');
    }
    const sh = sheet_(SH.T, T_COLS), r = rowIndex_(sh, id);
    if (r > 0) sh.deleteRow(r);
    return true;
  });
}

/**
 * Ubah banyak guru sekaligus.
 * target: 'all' | 'cat:kelas' | 'cat:bidang' | 'cat:tasmi' | 'unit:<bidang studi>' | 'ids:<id1,id2,...>'
 * field : 'modes' (both/online/offline), 'active' ('true'/'false'), atau 'dates' ('2026-12-21,2026-12-22')
 * Mengembalikan jumlah guru yang berubah.
 */
function adminBulk(token, target, field, value) {
  auth_(token);
  if (field === 'modes' && MODES.indexOf(value) < 0) throw new Error('Pilihan mode tidak dikenal.');
  if (field === 'active') value = value === 'false' || value === false ? 'false' : 'true';
  else if (field === 'dates') {
    value = normDates_(value);
    if (!value) throw new Error('Pilih minimal satu tanggal.');
  } else if (field !== 'modes') throw new Error('Kolom tidak dikenal.');
  return withLock_(() => {
    let n = 0;
    rows_(SH.T, T_COLS).forEach(t => {
      if (!matchTarget_(t, target)) return;
      const cur = field === 'modes' ? (t.modes || 'both') : field === 'dates' ? normDates_(t.dates) : (isOn_(t.active) ? 'true' : 'false');
      if (cur !== value) { t[field] = value; update_(SH.T, T_COLS, t); n++; }
    });
    return n;
  });
}

function normDates_(v) {
  return Array.from(new Set(String(v || '').split(',').map(x => x.trim()).filter(x => /^\d{4}-\d{2}-\d{2}$/.test(x)))).sort().join(',');
}

function matchTarget_(t, target) {
  target = String(target || '');
  if (target === 'all') return true;
  if (target.indexOf('cat:') === 0) return (t.cat || 'bidang') === target.slice(4);
  if (target.indexOf('unit:') === 0) return (t.cat || 'bidang') === 'bidang' && String(t.unit).trim().toLowerCase() === target.slice(5).trim().toLowerCase();
  if (target.indexOf('ids:') === 0) return target.slice(4).split(',').indexOf(t.id) >= 0;
  return false;
}

/** Tambah booking (b.code kosong) atau ubah booking (b.code terisi): data, guru, atau jam. */
function adminSaveBooking(token, b, notify) {
  auth_(token);
  const res = withLock_(() => saveBooking_(b || {}, { admin: true }));
  if (notify) mailParent_(res, getSettings_(), b && b.code ? 'ubah' : 'baru');
  return res;
}

/** Lembar jadwal (tabel seperti spreadsheet): simpan banyak baris sekaligus. Baris tanpa kode = booking baru; dry=true hanya memeriksa. */
function adminGridSave(token, rows, dry) {
  auth_(token);
  rows = Array.isArray(rows) ? rows : [];
  if (rows.length > 300) throw new Error('Terlalu banyak baris sekaligus (maks 300).');
  const out = withLock_(() => gridApply_(rows, dry));
  if (!dry && out.saved) { try { rekapRefresh_(true); } catch (e) {} }
  return out;
}

/** Inti penyimpanan baris (dipakai tabel di aplikasi dan sheet Rekap). Panggil di dalam withLock_. */
function gridApply_(rows, dry) {
  const nt = v => { const m = String(v || '').trim().match(/^(\d{1,2})[:.](\d{2})$/); return m ? String(+m[1]).padStart(2, '0') + ':' + m[2] : ''; };
  {
    const T = rows_(SH.T, T_COLS), all = rows_(SH.B, B_COLS), errs = [];
    let saved = 0, made = 0;
    rows.forEach((r, idx) => {
      const label = 'Baris ' + (idx + 1) + (r.studentName ? ' (' + r.studentName + ')' : '');
      try {
        const code = String(r.code || '').trim().toUpperCase();
        const old = code ? all.find(x => x.code === code) : null;
        if (code && !old) throw new Error('Kode ' + code + ' tidak ditemukan.');
        if (old && old.pair) throw new Error('Baris Munaqosyah mengikuti sesi homeroom dan tidak diedit langsung.');
        const t = T.find(x => x.id === r.teacherId);
        if (!t) throw new Error('Guru belum dipilih.');
        const date = String(r.date || '').trim();
        if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Tanggal belum benar.');
        const time = nt(r.time);
        if (!time) throw new Error('Jam mulai belum benar.');
        const ppi = r.ppi === true || r.ppi === 'Ya';
        let end = nt(r.end);
        if (!end) end = fromMin_(toMin_(time) + durFor_(t, ppi));
        if (toMin_(end) <= toMin_(time)) throw new Error('Jam selesai harus setelah jam mulai.');
        const studentName = clean_(r.studentName, 80), studentClass = clean_(r.studentClass, 60);
        if (!studentName) throw new Error('Nama anak wajib diisi.');
        if (!studentClass) throw new Error('Kelas wajib diisi.');
        const email = clean_(r.email, 120).toLowerCase();
        if (email && !/^\S+@\S+\.\S+$/.test(email)) throw new Error('Email belum benar.');
        const status = r.status === 'Dibatalkan' ? 'Dibatalkan' : 'Aktif';
        const b = Object.assign({}, old || { code: '', createdAt: now_(), updatedAt: '', reqDate: '', reqTime: '', reqEnd: '', reqNote: '', reqAt: '', pair: '', munTime: '', munName: '', attend: '' }, {
          teacherId: t.id, teacherName: t.name, room: t.room || '', date: date, time: time, end: end,
          parentName: clean_(r.parentName, 80) || (old ? old.parentName : '') || '-', studentName: studentName, studentClass: studentClass,
          email: email, mode: modeFor_(t, r.mode === 'Online' ? 'online' : 'offline'), topic: clean_(r.topic, 500), status: status, ppi: ppi ? 'Ya' : ''
        });
        if (old) b.updatedAt = now_();
        const pairs = old ? all.filter(x => x.pair === old.code) : [];
        const mt = catOf_(t) === 'kelas' ? T.find(x => catOf_(x) === 'tasmi' && isOn_(x.active) && clsList_(x).indexOf(studentClass) >= 0) : null;
        if (status === 'Aktif') {
          if (clash_(all, t.id, date, time, end, old ? old.code : '')) throw new Error('Jam ' + time + '–' + end + ' sudah dipakai booking lain untuk guru ini.');
          const ms = end, me = fromMin_(toMin_(end) + MUN);
          if (mt && !pairs.length && clash_(all, mt.id, date, ms, me, '')) throw new Error('Jam Munaqosyah ' + ms + '–' + me + ' bentrok.');
          pairs.forEach(x => { if (clash_(all, x.teacherId, date, ms, me, x.code)) throw new Error('Jam Munaqosyah ' + ms + '–' + me + ' bentrok.'); });
        }
        if (dry) { saved++; return; }
        if (old) {
          if (pairs.length) { syncPair_(b, all); Object.assign(old, b); }
          else Object.assign(old, b);
          update_(SH.B, B_COLS, old);
          if (status === 'Aktif' && mt && !pairs.length && catOf_(t) === 'kelas') {
            const pb = Object.assign({}, b, { code: newCode_(all), teacherId: mt.id, teacherName: mt.name, room: mt.room || '', time: end, end: fromMin_(toMin_(end) + MUN),
              topic: 'Munaqosyah (bagian dari sesi ' + t.name + ')', pair: old.code, ppi: '', munTime: '', munName: '' });
            old.munTime = pb.time; old.munName = mt.name; update_(SH.B, B_COLS, old);
            append_(SH.B, B_COLS, pb); all.push(pb); made++;
          }
        } else {
          b.code = newCode_(all);
          all.push(b);
          let pb = null;
          if (status === 'Aktif' && mt) {
            pb = Object.assign({}, b, { code: newCode_(all), teacherId: mt.id, teacherName: mt.name, room: mt.room || '', time: end, end: fromMin_(toMin_(end) + MUN),
              topic: 'Munaqosyah (bagian dari sesi ' + t.name + ')', pair: b.code, ppi: '', munTime: '', munName: '' });
            b.munTime = pb.time; b.munName = mt.name;
          }
          append_(SH.B, B_COLS, b);
          if (pb) { append_(SH.B, B_COLS, pb); all.push(pb); }
          made++;
        }
        saved++;
      } catch (err) { errs.push({ row: idx, msg: label + ': ' + String(err.message || err) }); }
    });
    return { saved: saved, created: made, errors: errs, dry: !!dry };
  }
}

function adminCancelBooking(token, code, notify) {
  auth_(token);
  const b = withLock_(() => {
    const x = rows_(SH.B, B_COLS).find(r => r.code === code);
    if (!x) throw new Error('Booking tidak ditemukan.');
    x.status = 'Dibatalkan'; x.updatedAt = now_();
    syncPair_(x, rows_(SH.B, B_COLS));
    update_(SH.B, B_COLS, x);
    return x;
  });
  if (notify) mailParent_(b, getSettings_(), 'batal');
  notifyWaitlist_(b.teacherId);
  return true;
}

/** Admin menyetujui (pindahkan ke jam yang diminta) atau menolak permintaan pindah jadwal. */
function adminResolveRequest(token, code, approve, note, notify) {
  auth_(token);
  const b = withLock_(() => {
    const x = rows_(SH.B, B_COLS).find(r => r.code === code);
    if (!x || !x.reqDate) throw new Error('Permintaan tidak ditemukan atau sudah diproses.');
    if (approve) {
      if (clash_(rows_(SH.B, B_COLS), x.teacherId, x.reqDate, x.reqTime, x.reqEnd, x.code)) throw new Error('Jam yang diminta sudah terpakai booking lain.');
      x.date = x.reqDate; x.time = x.reqTime; x.end = x.reqEnd;
    }
    x.updatedAt = now_();
    const asked = { date: x.reqDate, time: x.reqTime, end: x.reqEnd };
    clearReq_(x);
    if (approve) syncPair_(x, rows_(SH.B, B_COLS));
    update_(SH.B, B_COLS, x);
    x._asked = asked;
    return x;
  });
  if (notify) mailParent_(b, getSettings_(), approve ? 'setuju' : 'tolak', clean_(note, 300));
  if (approve) notifyWaitlist_(b.teacherId);
  return true;
}

function adminSendReminder(token, codes) {
  auth_(token);
  const s = getSettings_(), want = new Set([].concat(codes || []));
  const list = rows_(SH.B, B_COLS).filter(b => want.has(b.code) && b.status === 'Aktif' && b.email);
  let n = 0;
  list.forEach(b => { if (mailParent_(b, s, 'pengingat')) n++; });
  return n;
}

function adminSaveSettings(token, s) {
  auth_(token);
  s = s || {};
  const cur = getSettings_();
  Object.keys(DEFAULT_SETTINGS).forEach(k => {
    if (!(k in s)) return;
    if (k === 'classCfg') {
      const v = String(s[k] || '').trim();
      if (v) { try { const o = JSON.parse(v); if (!o || typeof o !== 'object' || Array.isArray(o)) throw 1; } catch (e) { throw new Error('Pengaturan kelas tidak valid.'); } }
      cur[k] = v.slice(0, 20000);
    } else cur[k] = clean_(s[k], 2000);
  });
  const sh = sheet_(SH.S, ['key', 'value']);
  const rows = Object.keys(cur).map(k => [k, safe_(cur[k])]);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  sh.getRange(2, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
  return true;
}

/** Mulai project baru: hapus SEMUA booking (dan opsional semua guru), lalu ganti judul/subjudul. Admin & pengaturan lain tetap. */
function adminNewProject(token, title, subtitle, deleteTeachers) {
  auth_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(45000);
  try {
    const nb = clearSheet_(SH.B, B_COLS);
    clearSheet_(SH.W, W_COLS);
    PropertiesService.getScriptProperties().deleteProperty('REM');
    const nt = deleteTeachers ? clearSheet_(SH.T, T_COLS) : 0;
    const cur = getSettings_();
    if (title) cur.title = clean_(title, 200);
    if (subtitle != null) cur.subtitle = clean_(subtitle, 200);
    const sh = sheet_(SH.S, ['key', 'value']);
    const rows = Object.keys(cur).map(k => [k, safe_(cur[k])]);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
    sh.getRange(2, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
    return { bookings: nb, teachers: nt };
  } finally { lock.releaseLock(); }
}

function clearSheet_(name, cols) {
  const sh = sheet_(name, cols), n = Math.max(0, sh.getLastRow() - 1);
  if (n > 0) sh.getRange(2, 1, n, sh.getLastColumn()).clearContent();
  return n;
}

/** Tambah admin baru, atau ganti password admin yang sudah ada (termasuk diri sendiri). */
function adminSaveAdmin(token, email, password) {
  auth_(token);
  email = String(email || '').trim().toLowerCase();
  if (!/^\S+@\S+\.\S+$/.test(email)) throw new Error('Format email admin belum benar.');
  if (String(password || '').length < 8) throw new Error('Password minimal 8 karakter.');
  const lock = LockService.getScriptLock(); lock.waitLock(45000);
  try {
    const a = getAdmins_();
    a[email] = hashPw_(String(password));
    saveAdmins_(a);
  } finally { lock.releaseLock(); }
  return true;
}

function adminDeleteAdmin(token, email) {
  const me = auth_(token);
  email = String(email || '').trim().toLowerCase();
  if (email === me) throw new Error('Tidak bisa menghapus akun yang sedang dipakai.');
  const lock = LockService.getScriptLock(); lock.waitLock(45000);
  try {
    const a = getAdmins_();
    delete a[email];
    if (!Object.keys(a).length) throw new Error('Harus ada minimal satu admin.');
    saveAdmins_(a);
  } finally { lock.releaseLock(); }
  return true;
}

/* ================= Ekspor & arsip (Sheets / Docs / Slides) ================= */

/**
 * kind: 'sheet' | 'doc' | 'slides'
 * f: { t: id guru ('' = semua), d: tanggal ('' = semua), st: status ('Aktif' | 'Dibatalkan' | '' = semua), empty: sertakan jam kosong }
 */
function adminExport(token, kind, f) {
  auth_(token);
  f = f || {};
  const s = getSettings_();
  const teachers = rows_(SH.T, T_COLS).filter(t => !f.t || t.id === f.t);
  const st = f.st == null ? 'Aktif' : f.st;
  const list = rows_(SH.B, B_COLS)
    .filter(b => (!f.t || b.teacherId === f.t) && (!f.d || b.date === f.d) && (!st || b.status === st))
    .sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time) || a.teacherName.localeCompare(b.teacherName));
  const groups = groups_(teachers, list, f.d, kind !== 'slides' && !!f.empty);
  const label = (f.t ? (teachers[0] || {}).name || 'Guru' : 'Semua guru') + ' · ' + (f.d ? tgl_(f.d) : 'Semua tanggal') + (st ? ' · ' + st : '');
  const name = (s.title || 'PTI') + ' — ' + label + ' (' + now_() + ')';
  let out;
  if (kind === 'sheet') out = exportSheet_(name, s, label, list, groups);
  else if (kind === 'doc') out = exportDoc_(name, s, label, list, groups);
  else if (kind === 'slides') out = exportSlides_(name, s, label, list, groups);
  else throw new Error('Format tidak dikenal.');
  const file = DriveApp.getFileById(out.id);
  file.moveTo(folder_());
  return fileInfo_(file);
}

function adminListExports(token) {
  auth_(token);
  const fo = folder_(), it = fo.getFiles(), out = [];
  while (it.hasNext()) out.push(fileInfo_(it.next()));
  out.sort((a, b) => b.ts - a.ts);
  return { folderUrl: fo.getUrl(), files: out.slice(0, 40) };
}

function folder_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('ARSIP_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const f = DriveApp.createFolder('Arsip PTI');
  p.setProperty('ARSIP_ID', f.getId());
  return f;
}

function fileInfo_(file) {
  const id = file.getId(), mt = file.getMimeType(), o = { id: id, name: file.getName(), url: file.getUrl(),
    ts: file.getDateCreated().getTime(), created: Utilities.formatDate(file.getDateCreated(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm'), dl: [] };
  if (mt === MimeType.GOOGLE_SHEETS) {
    o.type = 'Spreadsheet';
    o.dl = [['Excel (.xlsx)', 'https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx'],
      ['PDF', 'https://docs.google.com/spreadsheets/d/' + id + '/export?format=pdf&portrait=false&fitw=true&gridlines=true']];
  } else if (mt === MimeType.GOOGLE_DOCS) {
    o.type = 'Dokumen';
    o.dl = [['Word (.docx)', 'https://docs.google.com/document/d/' + id + '/export?format=docx'],
      ['PDF', 'https://docs.google.com/document/d/' + id + '/export?format=pdf']];
  } else if (mt === MimeType.GOOGLE_SLIDES) {
    o.type = 'Presentasi';
    o.dl = [['PowerPoint (.pptx)', 'https://docs.google.com/presentation/d/' + id + '/export/pptx'],
      ['PDF', 'https://docs.google.com/presentation/d/' + id + '/export/pdf']];
  } else o.type = 'File';
  return o;
}

/** Kelompokkan per guru per tanggal. empty = sertakan jam kosong (berguna sebagai daftar hadir). */
function groups_(teachers, list, onlyDate, empty) {
  const out = [], actT = rows_(SH.T, T_COLS).filter(x => isOn_(x.active));
  teachers.forEach(t => {
    const mine = list.filter(b => b.teacherId === t.id);
    const slots = slotsOfTeacher_(t, actT);
    let dates = Array.from(new Set((empty ? slots.map(x => x.date) : []).concat(mine.map(b => b.date)))).sort();
    if (onlyDate) dates = dates.filter(d => d === onlyDate);
    dates.forEach(date => {
      const day = mine.filter(b => b.date === date), rows = [];
      if (empty) {
        const times = new Set();
        slots.filter(x => x.date === date).forEach(x => {
          times.add(x.time);
          const bs = day.filter(b => b.time === x.time);
          if (bs.length) bs.forEach(b => rows.push(b)); else rows.push({ time: x.time, end: x.end, empty: true });
        });
        day.filter(b => !times.has(b.time)).forEach(b => rows.push(b));
        rows.sort((a, b) => a.time.localeCompare(b.time));
        const bz = rows.filter(r => !r.empty); // jam kosong yang tertimpa sesi lain (mis. PPI 30 menit) disembunyikan
        for (let i = rows.length - 1; i >= 0; i--) { const r = rows[i]; if (r.empty && bz.some(b => toMin_(b.time) < toMin_(r.end) && toMin_(b.end) > toMin_(r.time))) rows.splice(i, 1); }
      } else day.forEach(b => rows.push(b));
      if (rows.length) out.push({ t: t, date: date, rows: rows });
    });
  });
  return out;
}

function exportSheet_(name, s, label, list, groups) {
  const ss = SpreadsheetApp.create(name);
  const H = ['Tanggal', 'Jam', 'Selesai', 'Guru', 'Orang tua', 'Anak', 'Kelas', 'Email', 'Mode', 'Topik', 'Kode', 'Status', 'Dibuat'];
  const all = ss.getSheets()[0].setName('Semua booking');
  const vals = [H].concat(list.map(b => [tgl_(b.date), b.time, b.end, b.teacherName, b.parentName, b.studentName, b.studentClass,
    b.email, b.mode, b.topic, b.code, b.status, b.createdAt]));
  all.getRange(1, 1, vals.length, H.length).setNumberFormat('@').setValues(vals);
  styleHead_(all.getRange(1, 1, 1, H.length));
  all.setFrozenRows(1);
  all.autoResizeColumns(1, H.length);

  const W = ['Jam', 'Orang tua', 'Anak', 'Kelas', 'Email', 'Mode', 'Topik', 'Kode', 'Hadir', 'Catatan'];
  const byT = {};
  groups.forEach(g => (byT[g.t.id] = byT[g.t.id] || { t: g.t, gs: [] }).gs.push(g));
  const used = new Set(['Semua booking']);
  Object.keys(byT).forEach(id => {
    const t = byT[id].t;
    let nm = t.name.replace(/[\[\]\*\?\/\\:]/g, '').slice(0, 90) || 'Guru', n = 2;
    while (used.has(nm)) nm = t.name.slice(0, 85) + ' ' + n++;
    used.add(nm);
    const sh = ss.insertSheet(nm), v = [], heads = [], dates = [];
    v.push([t.name + ' — ' + [t.unit, t.kelas].filter(String).join(' · ')].concat(Array(W.length - 1).fill('')));
    v.push([s.subtitle || ''].concat(Array(W.length - 1).fill('')));
    byT[id].gs.forEach(g => {
      v.push(Array(W.length).fill(''));
      dates.push(v.length + 1); v.push([tgl_(g.date)].concat(Array(W.length - 1).fill('')));
      heads.push(v.length + 1); v.push(W);
      g.rows.forEach(r => v.push(r.empty ? [r.time + '–' + r.end, '— kosong —', '', '', '', '', '', '', '', '']
        : [r.time + '–' + r.end, r.parentName, r.studentName, r.studentClass, r.email, r.mode, r.topic, r.code, '', '']));
    });
    sh.getRange(1, 1, v.length, W.length).setNumberFormat('@').setValues(v);
    sh.getRange(1, 1).setFontSize(14).setFontWeight('bold');
    dates.forEach(r => sh.getRange(r, 1).setFontWeight('bold').setFontSize(12));
    heads.forEach(r => styleHead_(sh.getRange(r, 1, 1, W.length)));
    sh.setColumnWidths(1, W.length, 110);
    sh.setColumnWidth(5, 190); sh.setColumnWidth(7, 220); sh.setColumnWidth(9, 60); sh.setColumnWidth(10, 160);
  });
  SpreadsheetApp.flush();
  return { id: ss.getId() };
}

function styleHead_(rg) { rg.setFontWeight('bold').setBackground('#241c80').setFontColor('#ffffff'); }

function exportDoc_(name, s, label, list, groups) {
  const doc = DocumentApp.create(name), body = doc.getBody();
  body.setPageWidth(842).setPageHeight(595).setMarginTop(36).setMarginBottom(36).setMarginLeft(40).setMarginRight(40); // A4 landscape
  const first = body.getParagraphs()[0];
  body.appendParagraph(s.title || 'PTI').setHeading(DocumentApp.ParagraphHeading.TITLE);
  body.appendParagraph([s.subtitle, label].filter(String).join(' · '));
  body.appendParagraph('Dicetak ' + now_() + ' · ' + list.length + ' booking').editAsText().setForegroundColor('#666666');
  // ringkasan per guru
  const sum = {};
  groups.forEach(g => { const k = g.t.id; sum[k] = sum[k] || [g.t.name, g.t.unit, 0, 0]; g.rows.forEach(r => r.empty ? sum[k][3]++ : sum[k][2]++); });
  const st = body.appendTable([['Guru', 'Bidang studi', 'Booking', 'Jam kosong']].concat(Object.keys(sum).map(k => [sum[k][0], sum[k][1], String(sum[k][2]), String(sum[k][3])])));
  styleDocTable_(st);
  let lastT = '';
  groups.forEach(g => {
    if (g.t.id !== lastT) {
      body.appendPageBreak();
      body.appendParagraph(g.t.name).setHeading(DocumentApp.ParagraphHeading.HEADING1);
      body.appendParagraph([g.t.unit, g.t.kelas, g.t.room].filter(String).join(' · '));
      lastT = g.t.id;
    }
    body.appendParagraph(tgl_(g.date)).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    const rows = [['Jam', 'Orang tua', 'Anak', 'Kelas', 'Mode', 'Topik', 'Kode', 'Hadir']].concat(g.rows.map(r => r.empty
      ? [r.time + '–' + r.end, '— kosong —', '', '', '', '', '', '']
      : [r.time + '–' + r.end, r.parentName, r.studentName, r.studentClass, r.mode, r.topic, r.code, '']));
    const tb = body.appendTable(rows);
    styleDocTable_(tb);
    [70, 120, 100, 80, 65, 160, 65, 45].forEach((w, i) => tb.setColumnWidth(i, w));
  });
  if (first && !first.getText()) first.removeFromParent();
  doc.saveAndClose();
  return { id: doc.getId() };
}

function styleDocTable_(tb) {
  tb.editAsText().setFontSize(9);
  tb.setBorderColor('#bbbbcc');
  const h = tb.getRow(0);
  for (let i = 0; i < h.getNumCells(); i++) h.getCell(i).setBackgroundColor('#241c80').editAsText().setForegroundColor('#ffffff').setBold(true);
}

function exportSlides_(name, s, label, list, groups) {
  const pres = SlidesApp.create(name), W = pres.getPageWidth(), H = pres.getPageHeight();
  const cover = pres.getSlides()[0];
  cover.getPageElements().forEach(e => e.remove());
  cover.getBackground().setSolidFill('#241c80');
  const tx = (sl, text, x, y, w, h, size, color, bold) => {
    const b = sl.insertTextBox(text || ' ', x, y, w, h), ts = b.getText().getTextStyle();
    ts.setFontSize(size).setForegroundColor(color || '#16172a').setBold(!!bold);
    return b;
  };
  tx(cover, s.title || 'PTI', 40, H * 0.3, W - 80, 60, 34, '#ffffff', true);
  tx(cover, [s.subtitle, label].filter(String).join('\n'), 40, H * 0.3 + 70, W - 80, 60, 16, '#ffffff');
  tx(cover, list.length + ' booking · dicetak ' + now_(), 40, H - 60, W - 80, 30, 12, '#ffc83d');
  const PER = 10;
  groups.forEach(g => {
    const pages = Math.ceil(g.rows.length / PER);
    for (let p = 0; p < pages; p++) {
      const chunk = g.rows.slice(p * PER, (p + 1) * PER);
      const sl = pres.appendSlide(SlidesApp.PredefinedLayout.BLANK);
      tx(sl, g.t.name + ' — ' + tgl_(g.date) + (pages > 1 ? ' (' + (p + 1) + '/' + pages + ')' : ''), 30, 16, W - 60, 34, 20, '#241c80', true);
      tx(sl, [g.t.unit, g.t.kelas].filter(String).join(' · '), 30, 48, W - 60, 22, 11, '#5a5e73');
      const head = ['Jam', 'Orang tua', 'Anak · Kelas', 'Mode', 'Topik', 'Hadir'];
      const tb = sl.insertTable(chunk.length + 1, head.length, 30, 76, W - 60, (chunk.length + 1) * 24);
      const put = (r, c, v, hd) => {
        const cell = tb.getCell(r, c);
        if (hd) cell.getFill().setSolidFill('#241c80');
        if (!v) return;
        const t = cell.getText(); t.setText(String(v));
        t.getTextStyle().setFontSize(hd ? 10 : 9).setBold(!!hd).setForegroundColor(hd ? '#ffffff' : '#16172a');
      };
      head.forEach((h, c) => put(0, c, h, true));
      chunk.forEach((r, i) => {
        const v = r.empty ? [r.time + '–' + r.end, '— kosong —', '', '', '', '']
          : [r.time + '–' + r.end, r.parentName, r.studentName + ' · ' + r.studentClass, r.mode, String(r.topic || '').slice(0, 90), ''];
        v.forEach((x, c) => put(i + 1, c, x, false));
      });
    }
  });
  pres.saveAndClose();
  return { id: pres.getId() };
}

/* ================= Logika booking ================= */

function saveBooking_(p, opt) {
  const s = getSettings_();
  if (!opt.admin && !isOn_(s.open)) throw new Error('Pendaftaran PTI sedang ditutup.');
  const allT = rows_(SH.T, T_COLS);
  const t = allT.find(x => x.id === p.teacherId && (opt.admin || isOn_(x.active)));
  if (!t) throw new Error('Guru tidak ditemukan.');
  const parentName = clean_(p.parentName, 80), studentName = clean_(p.studentName, 80);
  if (!parentName || !studentName) throw new Error('Nama orang tua dan nama anak wajib diisi.');
  const email = clean_(p.email, 120).toLowerCase();
  if (!/^\S+@\S+\.\S+$/.test(email)) throw new Error('Email belum benar.');
  const studentClass = clean_(p.studentClass, 60);
  if (!studentClass) throw new Error('Kelas anak wajib dipilih.');
  if (!opt.admin && !teachesC_(t, studentClass)) throw new Error('Guru ini tidak mengajar kelas ' + studentClass + '.');

  const all = rows_(SH.B, B_COLS);
  const code = String(p.code || '').trim().toUpperCase();
  const old = code ? all.find(x => x.code === code) : null;
  if (code && !old) throw new Error('Booking tidak ditemukan.');
  const ppi = p.ppi !== undefined ? (p.ppi === 'Ya' || p.ppi === true) : (old ? old.ppi === 'Ya' : false);
  const dur = old ? toMin_(old.end) - toMin_(old.time) : durFor_(t, ppi);
  const only = opt.admin ? '' : dayFor_(allT.filter(x => isOn_(x.active)), catOf_(t), studentClass);
  const slot = slotsFor_(forCls_(t, studentClass), dur, only).find(x => x.date === p.date && x.time === p.time);
  if (!slot) throw new Error('Jam tersebut tidak tersedia untuk guru ini.');
  if (clash_(all, t.id, slot.date, slot.time, slot.end, code)) {
    throw new Error(opt.admin ? 'Jam ini sudah dipakai booking lain.' : 'Maaf, jam ini baru saja diambil orang tua lain. Silakan pilih jam lain.');
  }
  if (!opt.admin) {
    // Satu email hanya boleh satu jadwal per guru per kelas anak. Mau ganti jam: ajukan pindah di menu Cek / batalkan.
    const dup = all.find(x => x.status === 'Aktif' && !x.pair && x.code !== code && x.teacherId === t.id && String(x.email).toLowerCase() === email &&
      String(x.studentClass) === studentClass);
    if (dup) throw new Error('Anda sudah terdaftar dengan ' + t.name + ' untuk kelas ' + studentClass + ' (' + tgl_(dup.date) + ', ' + dup.time + '). Untuk mengganti jam, buka menu Cek / batalkan lalu ajukan pindah jadwal.');
    const ov = parentClash_(all, email, slot.date, slot.time, fromMin_(toMin_(slot.end) + (catOf_(t) === 'kelas' ? MUN : 0)), code);
    if (ov) throw new Error('Jam ini bertabrakan dengan jadwal Anda yang lain: ' + ov.teacherName + ', ' + tgl_(ov.date) + ' pukul ' + ov.time + '–' + ov.end + '. Pilih jam lain.');
  }
  const b = {
    code: old ? old.code : newCode_(all), teacherId: t.id, teacherName: t.name, room: t.room || '',
    date: slot.date, time: slot.time, end: slot.end, parentName: parentName, studentName: studentName, studentClass: studentClass,
    email: email, mode: modeFor_(t, p.mode), topic: clean_(p.topic, 500),
    status: 'Aktif', createdAt: old ? old.createdAt : now_(), updatedAt: old ? now_() : '',
    reqDate: old ? old.reqDate : '', reqTime: old ? old.reqTime : '', reqEnd: old ? old.reqEnd : '', reqNote: old ? old.reqNote : '', reqAt: old ? old.reqAt : '',
    ppi: ppi ? 'Ya' : '', pair: old ? old.pair : '', munTime: old ? old.munTime : '', munName: old ? old.munName : '', attend: old ? old.attend : ''
  };
  if (b.reqDate && b.reqDate === b.date && b.reqTime === b.time) clearReq_(b); // admin sudah memindahkan ke jam yang diminta
  if (old) {
    syncPair_(b, all);
    update_(SH.B, B_COLS, b);
    return b;
  }
  // Booking baru ke wali kelas (termasuk PPI): otomatis ikut jadwal munaqosyah kelas itu, 15 menit tepat setelah sesi homeroom
  let pb = null;
  if (catOf_(t) === 'kelas') {
    const m = allT.find(x => catOf_(x) === 'tasmi' && isOn_(x.active) && clsList_(x).indexOf(studentClass) >= 0);
    if (m) {
      const ms = slot.end, me = fromMin_(toMin_(slot.end) + MUN);
      if (!clash_(all, m.id, slot.date, ms, me, '')) {
        pb = Object.assign({}, b, { code: newCode_(all.concat([b])), teacherId: m.id, teacherName: m.name, room: m.room || '', time: ms, end: me,
          topic: 'Munaqosyah (bagian dari sesi ' + t.name + ')', pair: b.code, ppi: '', munTime: '', munName: '' });
        b.munTime = ms; b.munName = m.name;
      }
    }
  }
  append_(SH.B, B_COLS, b);
  if (pb) append_(SH.B, B_COLS, pb);
  return b;
}

/** Mode mengikuti pengaturan guru: kalau guru hanya online / hanya tatap muka, pilihan orang tua diabaikan. */
function modeFor_(t, want) {
  if (t.modes === 'online') return 'Online';
  if (t.modes === 'offline') return 'Tatap muka';
  return want === 'Online' ? 'Online' : 'Tatap muka';
}

function findOwn_(code, email) {
  code = String(code || '').trim().toUpperCase();
  email = String(email || '').trim().toLowerCase();
  if (!code || !email) return null;
  return rows_(SH.B, B_COLS).find(b => b.code === code && b.email.toLowerCase() === email) || null;
}

const MUN = 15; // menit munaqosyah: tepat setelah sesi homeroom (15 menit, atau 30 menit untuk PPI); semua siswa ikut
function catOf_(t) { return CATS.indexOf(t.cat) >= 0 ? t.cat : 'bidang'; }
function clsList_(t) { return String(t.classes || '').split('|').map(x => x.trim()).filter(Boolean); }
function teachesC_(t, c) { const l = clsList_(t); return !l.length || l.indexOf(c) >= 0; }
/** Homeroom: level ganjil di tanggal pertama, genap di tanggal kedua. Subject Teachers: kebalikannya. Hanya bila ada >=2 tanggal. */
function dayFor_(teachers, cat, cls) {
  const lv = parseInt(String(cls || '').charAt(0), 10) || 0;
  const d = Array.from(new Set([].concat.apply([], teachers.filter(t => catOf_(t) === cat).map(t => String(t.dates || '').split(',').map(x => x.trim()).filter(Boolean))))).sort();
  if (d.length < 2 || !lv) return '';
  const odd = lv % 2 === 1;
  return cat === 'kelas' ? (odd ? d[0] : d[1]) : (odd ? d[1] : d[0]);
}
/** Pengaturan per kelas (jam/istirahat) menimpa pengaturan guru untuk siswa di kelas itu. */
function classCfg_() { try { const o = JSON.parse(getSettings_().classCfg || '{}'); return o && typeof o === 'object' ? o : {}; } catch (e) { return {}; } }
function forCls_(t, cls) {
  const c = classCfg_()[cls];
  if (!c) return t;
  const r = Object.assign({}, t);
  if (/^\d{2}:\d{2}$/.test(c.start || '')) r.start = c.start;
  if (/^\d{2}:\d{2}$/.test(c.end || '')) r.end = c.end;
  if (c.gap !== undefined && c.gap !== '') r.gap = String(parseInt(c.gap, 10) || 0);
  if (c.nb) { r.breakStart = ''; r.breakEnd = ''; r.breakStart2 = ''; r.breakEnd2 = ''; }
  else {
    if (/^\d{2}:\d{2}$/.test(c.bs || '') && /^\d{2}:\d{2}$/.test(c.be || '')) { r.breakStart = c.bs; r.breakEnd = c.be; }
    if (/^\d{2}:\d{2}$/.test(c.bs2 || '') && /^\d{2}:\d{2}$/.test(c.be2 || '')) { r.breakStart2 = c.bs2; r.breakEnd2 = c.be2; }
  }
  return r;
}
/** Kunci link pribadi guru (tanpa login): hash dari id guru + garam rahasia di Script Properties. */
function tKey_(id) {
  const p = PropertiesService.getScriptProperties();
  let salt = p.getProperty('TSALT');
  if (!salt) { salt = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('TSALT', salt); }
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + id);
  return raw.slice(0, 8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
/** Jadwal satu guru lewat link pribadi. Hanya nama orang tua/siswa, tanpa email. */
function teacherSchedule(id, key) {
  id = String(id || ''); key = String(key || '');
  const t = rows_(SH.T, T_COLS).find(x => x.id === id);
  if (!t || key !== tKey_(id)) throw new Error('Link guru tidak valid.');
  const s = getSettings_();
  const list = rows_(SH.B, B_COLS).filter(b => b.status === 'Aktif' && b.teacherId === id)
    .sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time))
    .map(b => ({ date: b.date, time: b.time, end: b.end, parentName: b.parentName, studentName: b.studentName, studentClass: b.studentClass, mode: b.mode, topic: b.topic, code: b.code, ppi: b.ppi, attend: b.attend, munName: b.munName || '' }));
  const slots = slotsOfTeacher_(t, rows_(SH.T, T_COLS).filter(x => isOn_(x.active))).map(x => ({ date: x.date, time: x.time, end: x.end }));
  return { title: s.title || 'PTI', subtitle: s.subtitle || '', teacher: { name: t.name, unit: t.unit, kelas: t.kelas, room: t.room, meet: catOf_(t) === 'bidang' ? (t.meet || '') : '' }, bookings: list, slots: slots };
}
/** Jam (slot) milik satu guru: homeroom per 15 menit, ikut pengaturan & hari per kelas bila gurunya satu kelas. */
function slotsOfTeacher_(t, actT) {
  if (catOf_(t) === 'tasmi') { // munaqosyah mengikuti jam homeroom kelas yang sama, bergeser 15 menit (08:00 homeroom -> 08:15 munaqosyah)
    const key = String(t.classes || ''), k = rows_(SH.T, T_COLS).find(x => catOf_(x) === 'kelas' && String(x.classes || '') === key);
    if (k) return slotsOfTeacher_(k, actT).map(x => ({ date: x.date, time: fromMin_(toMin_(x.time) + MUN), end: fromMin_(toMin_(x.end) + MUN) }));
  }
  const cl = String(t.classes || '').split('|').map(x => x.trim()).filter(Boolean);
  return slotsFor_(cl.length === 1 ? forCls_(t, cl[0]) : t, durFor_(t, false), cl.length === 1 ? dayFor_(actT, catOf_(t), cl[0]) : '');
}
function durFor_(t, ppi) { return catOf_(t) === 'kelas' ? (ppi ? 30 : 15) : (parseInt(t.duration, 10) || 15); } // slot tampil 15 menit; sesi wali kelas bergeser tiap 15 menit
function slotsFor_(t, dur, only) {
  const out = [], s = toMin_(t.start || '08:00'), e = toMin_(t.end || '12:00');
  const d = parseInt(dur, 10) || parseInt(t.duration, 10) || 15, g = parseInt(t.gap, 10) || 0;
  if (d < 5) return out;
  const br = [[t.breakStart, t.breakEnd], [t.breakStart2, t.breakEnd2]].filter(b => b[0] && b[1]).map(b => [toMin_(b[0]), toMin_(b[1])]);
  String(t.dates || '').split(',').map(x => x.trim()).filter(Boolean).sort().filter(x => !only || x === only).forEach(date => {
    for (let m = s; m + d <= e; m += d + g) {
      const x = br.find(b => m < b[1] && m + d > b[0]);
      if (x) { m = x[1] - d - g; continue; } // lewati jam istirahat (maks. 2)
      out.push({ date: date, time: fromMin_(m), end: fromMin_(m + d) });
    }
  });
  return out;
}

function newCode_(all) {
  const A = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789', used = new Set(all.map(b => b.code));
  let c;
  do { c = 'PTI-'; for (let i = 0; i < 4; i++) c += A.charAt(Math.floor(Math.random() * A.length)); } while (used.has(c));
  return c;
}

/* ================= Email ================= */

function tgl_(d) {
  const HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  const BLN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  const p = d.split('-').map(Number), dt = new Date(p[0], p[1] - 1, p[2]);
  return HARI[dt.getDay()] + ', ' + p[2] + ' ' + BLN[p[1] - 1] + ' ' + p[0];
}

function detail_(b) {
  return 'Kode booking : ' + b.code + '\nGuru         : ' + b.teacherName + '\nHari         : ' + tgl_(b.date) +
    '\nJam          : ' + b.time + '–' + b.end + ' WIB\nMode         : ' + b.mode + (b.mode === 'Online' ? '' : ' (' + (b.room || 'di sekolah') + ')') +
    '\nAnak         : ' + b.studentName + ' · ' + b.studentClass + '\nOrang tua    : ' + b.parentName + (b.topic ? '\nTopik        : ' + b.topic : '');
}

/* Email berformat HTML (dengan versi teks polos sebagai cadangan). */
const MAIL = {
  baru: { tag: 'Terkonfirmasi', color: '#1e9e5a', subject: 'Konfirmasi PTI', title: 'Jadwal PTI Anda sudah tercatat', lead: 'Terima kasih, pendaftaran Parent-Teacher Interview Anda sudah kami terima.' },
  ubah: { tag: 'Jadwal diperbarui', color: '#241c80', subject: 'Perubahan jadwal PTI', title: 'Jadwal PTI Anda diperbarui', lead: 'Sekolah memperbarui jadwal Parent-Teacher Interview Anda. Berikut jadwal terbaru.' },
  batal: { tag: 'Dibatalkan', color: '#b3261e', subject: 'Pembatalan PTI', title: 'Jadwal PTI dibatalkan', lead: 'Jadwal Parent-Teacher Interview berikut dibatalkan oleh sekolah.' },
  pengingat: { tag: 'Pengingat', color: '#c98a00', subject: 'Pengingat PTI', title: 'Jangan lupa jadwal PTI Anda', lead: 'Kami mengingatkan jadwal Parent-Teacher Interview Anda.' },
  minta: { tag: 'Menunggu admin', color: '#c98a00', subject: 'Permintaan pindah jadwal PTI', title: 'Permintaan pindah jadwal diterima', lead: 'Permintaan pindah jadwal Anda sedang menunggu persetujuan admin. Sampai disetujui, jadwal lama di bawah ini tetap berlaku.' },
  setuju: { tag: 'Pindah disetujui', color: '#1e9e5a', subject: 'Pindah jadwal PTI disetujui', title: 'Pindah jadwal disetujui', lead: 'Permintaan pindah jadwal Anda disetujui. Berikut jadwal terbaru Anda.' },
  tunggu: { tag: 'Ada jam kosong', color: '#1e9e5a', subject: 'Ada jam kosong untuk PTI', title: 'Ada jam kosong untuk Anda', lead: 'Ada jadwal yang baru saja dibatalkan, jadi sekarang ada jam kosong.' },
  tolak: { tag: 'Pindah ditolak', color: '#b3261e', subject: 'Pindah jadwal PTI belum dapat diproses', title: 'Permintaan pindah belum dapat disetujui', lead: 'Mohon maaf, permintaan pindah jadwal Anda belum dapat disetujui. Jadwal Anda tetap seperti di bawah ini.' }
};

function h_(v) { return String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function appUrl_() {
  const pub = getSettings_().publicUrl;
  if (pub) return pub.replace(/[?#].*$/, '');
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}
function adminLink_() { const u = appUrl_(); return u ? (getSettings_().publicUrl ? u + '#admin' : u + '?page=admin') : ''; }
function gcal_(b) {
  const d = b.date.replace(/-/g, '');
  return 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' + encodeURIComponent('PTI dengan ' + b.teacherName) +
    '&dates=' + d + 'T' + b.time.replace(':', '') + '00/' + d + 'T' + b.end.replace(':', '') + '00&ctz=Asia/Jakarta' +
    '&details=' + encodeURIComponent('Kode booking: ' + b.code + '\nAnak: ' + b.studentName + ' (' + b.studentClass + ')\nMode: ' + b.mode) +
    '&location=' + encodeURIComponent(b.mode === 'Online' ? 'Online' : (b.room || 'Sekolah'));
}
function btn_(href, label, solid) {
  return '<a href="' + h_(href) + '" style="display:inline-block;margin:4px 8px 4px 0;padding:12px 20px;border-radius:10px;font-weight:700;font-size:14px;text-decoration:none;' +
    (solid ? 'background:#241c80;color:#ffffff;' : 'background:#ffffff;color:#241c80;border:1px solid #c9c6ee;') + '">' + h_(label) + '</a>';
}
function rowsHtml_(rows) {
  return '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;font-size:15px">' +
    rows.filter(r => r[1]).map(r => '<tr><td style="padding:9px 0;border-bottom:1px solid #ecebf5;color:#6b6e85;width:120px;vertical-align:top">' + h_(r[0]) +
      '</td><td style="padding:9px 0;border-bottom:1px solid #ecebf5;color:#16172a;font-weight:600">' + (r[2] ? r[1] : h_(r[1])) + '</td></tr>').join('') + '</table>';
}
/** Kerangka email: header ungu Binekas, label status berwarna, isi, footer. */
function shell_(s, tag, color, title, inner, internal) {
  return '<!DOCTYPE html><html><body style="margin:0;padding:0;background:#f1f1f7">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f1f1f7"><tr><td align="center" style="padding:24px 12px">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;background:#ffffff;border-radius:16px;overflow:hidden;font-family:Segoe UI,Helvetica,Arial,sans-serif">' +
    '<tr><td style="background:#241c80;padding:26px 28px;color:#ffffff">' + logoHtml_() +
    '<div style="font-size:12px;letter-spacing:.5px;opacity:.85;font-weight:600">' + h_(s.subtitle || 'Sekolah Binekas') + '</div>' +
    '<div style="font-size:22px;font-weight:800;margin-top:4px">' + h_(s.title || 'PTI') + '</div></td></tr>' +
    '<tr><td style="height:5px;background:' + color + '"></td></tr>' +
    '<tr><td style="padding:26px 28px 8px">' +
    '<span style="display:inline-block;background:' + color + ';color:#ffffff;font-size:12px;font-weight:700;padding:4px 12px;border-radius:999px">' + h_(tag) + '</span>' +
    '<h1 style="font-size:22px;line-height:1.25;margin:12px 0 6px;color:#16172a">' + h_(title) + '</h1>' + inner + '</td></tr>' +
    '<tr><td style="padding:18px 28px 26px;color:#8a8ca3;font-size:12px;line-height:1.5;border-top:1px solid #ecebf5">' +
    (s.contact && !internal ? 'Butuh bantuan? Hubungi admin: <b style="color:#16172a">' + h_(s.contact) + '</b><br>' : '') +
    'Email ini dikirim otomatis oleh sistem pendaftaran PTI ' + h_(s.subtitle || '') + '.</td></tr>' +
    '</table></td></tr></table></body></html>';
}

function mailParent_(b, s, kind, note) {
  if (!b || !b.email) return false;
  const k = MAIL[kind] || MAIL.baru, url = appUrl_();
  const cekUrl = url ? url + '?view=cek&code=' + encodeURIComponent(b.code) : '';
  const meet = meetOf_(b);
  const tempat = b.mode === 'Online' ? (meet ? 'Online (Google Meet)' : (catOf_(tObj_(b)) === 'bidang' ? 'Online (link Google Meet dikirim guru)' : 'Online (video call WhatsApp, guru yang menghubungi Anda)')) : (b.room || 'Di sekolah');
  let inner = '<p style="font-size:15px;line-height:1.55;color:#3d3f55;margin:0 0 18px">Halo <b>' + h_(b.parentName) + '</b>,<br>' + h_(k.lead) + '</p>';
  if (kind !== 'batal') {
    inner += '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f4f3fc;border-radius:14px;margin:0 0 18px"><tr><td style="padding:18px 20px">' +
      '<div style="font-size:12px;color:#6b6e85;font-weight:600">KODE BOOKING</div>' +
      '<div style="font-size:30px;font-weight:800;letter-spacing:2px;color:#241c80">' + h_(b.code) + '</div>' +
      '<div style="font-size:17px;font-weight:700;color:#16172a;margin-top:10px">' + h_(tgl_(b.date)) + '</div>' +
      '<div style="font-size:15px;color:#16172a">' + h_(b.time + '–' + b.end) + ' WIB · ' + h_(b.teacherName) + '</div></td></tr></table>';
  }
  if (kind === 'minta' && b.reqDate) {
    inner += '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#fff7e0;border:1px solid #f3d27a;border-radius:12px;margin:0 0 18px"><tr><td style="padding:14px 18px;font-size:14px;color:#5c4300">' +
      '<b>Jam yang Anda minta:</b> ' + h_(tgl_(b.reqDate) + ', ' + b.reqTime + '–' + b.reqEnd + ' WIB') + (b.reqNote ? '<br>Alasan: ' + h_(b.reqNote) : '') + '</td></tr></table>';
  }
  if (kind === 'tolak' && b._asked) {
    inner += '<p style="font-size:14px;color:#6b6e85;margin:0 0 14px">Jam yang diminta sebelumnya: ' + h_(tgl_(b._asked.date) + ', ' + b._asked.time) + '</p>';
  }
  if (note) inner += '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f4f3fc;border-left:4px solid #241c80;margin:0 0 18px"><tr><td style="padding:12px 16px;font-size:14px;color:#16172a"><b>Catatan admin:</b> ' + h_(note) + '</td></tr></table>';
  inner += rowsHtml_([['Guru', b.teacherName], ['Hari', tgl_(b.date)], ['Jam', b.time + '–' + b.end + ' WIB'], ['Tempat', tempat],
    ['Anak', b.studentName + ' · ' + b.studentClass], ['Orang tua', b.parentName], ['Topik', b.topic]]);
  if (s.info && kind !== 'batal') inner += '<p style="font-size:14px;line-height:1.55;color:#3d3f55;background:#f7f7fb;border-radius:10px;padding:12px 14px;margin:18px 0 0">' + h_(s.info).replace(/\n/g, '<br>') + '</p>';
  inner += '<div style="margin:20px 0 10px">';
  if (kind === 'batal') inner += url ? btn_(url, 'Pilih jadwal baru', true) : '';
  else {
    if (meet) inner += btn_(meet, 'Buka Google Meet', true);
    inner += btn_(gcal_(b), 'Tambah ke Google Calendar', !meet);
    if (cekUrl) inner += btn_(cekUrl, kind === 'minta' ? 'Lihat status permintaan' : 'Cek / ubah jadwal', false);
  }
  inner += '</div>';

  const text = 'Halo ' + b.parentName + ',\n\n' + k.lead + '\n\n' + detail_(b) +
    (kind === 'minta' && b.reqDate ? '\nDiminta pindah ke: ' + tgl_(b.reqDate) + ', ' + b.reqTime + '–' + b.reqEnd + ' WIB' : '') +
    (meet ? '\n\nLink Google Meet: ' + meet : '') + (note ? '\n\nCatatan admin: ' + note : '') + (s.info && kind !== 'batal' ? '\n\n' + s.info : '') +
    (cekUrl ? '\n\nCek atau ubah jadwal: ' + cekUrl : '') + (s.contact ? '\n\nKontak admin: ' + s.contact : '') + '\n\nTerima kasih.';
  try {
    send_({ to: b.email, name: s.title || 'PTI', subject: k.subject + ' ' + b.code + ' — ' + tgl_(b.date) + ' ' + b.time,
      body: text, htmlBody: shell_(s, k.tag, k.color, k.title, inner) });
    return true;
  } catch (err) { console.warn('Email gagal: ' + err); return false; }
}

/** Kirim email; Reply-To diarahkan ke email panitia (notifyEmail) bila diisi. */
function send_(opt) {
  const n = String(getSettings_().notifyEmail || '').trim();
  if (n && !opt.replyTo) opt.replyTo = n;
  MailApp.sendEmail(opt);
}

/** Notifikasi ke email panitia: ada orang tua yang mendaftar / membatalkan. */
function mailSchool_(b, s, kind) {
  const to = String(s.notifyEmail || '').trim();
  if (!to || !b) return;
  const baru = kind === 'baru', url = adminLink_();
  const inner = '<p style="font-size:15px;line-height:1.55;color:#3d3f55;margin:0 0 18px"><b>' + h_(b.parentName) + '</b> ' + (baru ? 'mendaftar PTI.' : 'membatalkan jadwal PTI.') + '</p>' +
    rowsHtml_([['Kode', b.code], ['Guru', b.teacherName], ['Hari', tgl_(b.date)], ['Jam', b.time + '–' + b.end + ' WIB'], ['Mode', b.mode],
      ['Anak', b.studentName + ' · ' + b.studentClass], ['Email', b.email], ['Topik', b.topic]]) +
    (url ? '<div style="margin:20px 0 10px">' + btn_(url, 'Buka halaman admin', true) + '</div>' : '');
  try {
    send_({ to: to, name: s.title || 'PTI', subject: (baru ? 'Booking PTI baru: ' : 'Booking PTI dibatalkan: ') + b.studentName + ' (' + b.code + ')',
      body: b.parentName + (baru ? ' mendaftar PTI.\n\n' : ' membatalkan jadwal PTI.\n\n') + detail_(b) + '\nEmail orang tua : ' + b.email + (url ? '\n\nHalaman admin: ' + url : ''),
      htmlBody: shell_(s, baru ? 'Booking baru' : 'Dibatalkan', baru ? '#1e9e5a' : '#c0392b', baru ? 'Booking PTI baru' : 'Jadwal dibatalkan', inner, true) });
  } catch (err) { console.warn('Email panitia gagal: ' + err); }
}

function mailAdmins_(b, s) {
  const to = String(s.notifyEmail || '').trim() || Object.keys(getAdmins_()).join(',');
  if (!to) return;
  const url = appUrl_();
  const inner = '<p style="font-size:15px;line-height:1.55;color:#3d3f55;margin:0 0 18px"><b>' + h_(b.parentName) + '</b> meminta pindah jadwal PTI. Jam baru sudah ditahan sampai admin memutuskan.</p>' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:0 0 18px;border-collapse:separate;border-spacing:0"><tr>' +
    '<td style="background:#f4f3fc;border-radius:12px;padding:14px 16px;width:50%;vertical-align:top"><div style="font-size:12px;color:#6b6e85;font-weight:600">DARI</div><div style="font-weight:700;color:#16172a">' + h_(tgl_(b.date)) + '</div><div style="color:#16172a">' + h_(b.time + '–' + b.end) + '</div></td>' +
    '<td style="width:12px;font-size:0;line-height:0">&nbsp;</td>' +
    '<td style="background:#fff7e0;border-radius:12px;padding:14px 16px;width:50%;vertical-align:top"><div style="font-size:12px;color:#5c4300;font-weight:600">KE</div><div style="font-weight:700;color:#16172a">' + h_(tgl_(b.reqDate)) + '</div><div style="color:#16172a">' + h_(b.reqTime + '–' + b.reqEnd) + '</div></td></tr></table>' +
    rowsHtml_([['Kode', b.code], ['Guru', b.teacherName], ['Anak', b.studentName + ' · ' + b.studentClass], ['Email', b.email], ['Alasan', b.reqNote]]) +
    '<div style="margin:20px 0 10px">' + (url ? btn_(adminLink_(), 'Setujui / tolak di halaman admin', true) : '') + '</div>';
  try {
    send_({ to: to, name: s.title || 'PTI', subject: 'Permintaan pindah jadwal PTI: ' + b.studentName + ' (' + b.code + ')',
      body: b.parentName + ' meminta pindah jadwal PTI.\n\nDari : ' + tgl_(b.date) + ', ' + b.time + '\nKe   : ' + tgl_(b.reqDate) + ', ' + b.reqTime +
        '\nGuru : ' + b.teacherName + '\nAnak : ' + b.studentName + ' · ' + b.studentClass + (b.reqNote ? '\nAlasan: ' + b.reqNote : '') + (url ? '\n\nHalaman admin: ' + adminLink_() : ''),
      htmlBody: shell_(s, 'Perlu persetujuan', '#c98a00', 'Permintaan pindah jadwal', inner, true) });
  } catch (err) { console.warn('Email admin gagal: ' + err); }
}

function mailTeacher_(b, t, s) {
  const inner = '<p style="font-size:15px;line-height:1.55;color:#3d3f55;margin:0 0 18px">Halo <b>' + h_(t.name) + '</b>, ada orang tua yang mendaftar PTI dengan Anda.</p>' +
    rowsHtml_([['Hari', tgl_(b.date)], ['Jam', b.time + '–' + b.end + ' WIB'], ['Mode', b.mode], ['Anak', b.studentName + ' · ' + b.studentClass],
      ['Orang tua', b.parentName], ['Email', b.email], ['Topik', b.topic], ['Kode', b.code]]) +
    '<div style="margin:20px 0 10px">' + btn_(gcal_(b), 'Tambah ke Google Calendar', true) + '</div>';
  try {
    send_({ to: t.email, name: s.title || 'PTI', subject: 'Booking PTI baru: ' + b.studentName + ' — ' + tgl_(b.date) + ' ' + b.time,
      body: 'Ada booking PTI baru untuk Anda:\n\n' + detail_(b) + '\nEmail orang tua : ' + b.email, htmlBody: shell_(s, 'Booking baru', '#1e9e5a', 'Booking PTI baru', inner, true) });
  } catch (err) { console.warn('Email guru gagal: ' + err); }
}

/**
 * Jalankan SEKALI dari editor (pilih fungsi ini lalu Run) untuk memasang alur baru:
 *  - semua guru kelas + tasmi diaktifkan (tasmi 10 menit = bagian munaqosyah)
 *  - email panitia (notifyEmail) = pti.sdbinekas@gmail.com, teks info 3 baris
 *  - menambah akun admin; password acak ditulis di Execution log, segera minta dibagikan lalu diganti.
 */
function siapkanAlurBaru() {
  setup();
  rows_(SH.T, T_COLS).forEach(t => {
    const cat = catOf_(t);
    if (cat === 'bidang') return;
    t.active = 'true';
    if (cat === 'tasmi') t.duration = '10';
    if (cat === 'kelas') t.duration = '30';
    update_(SH.T, T_COLS, t);
  });
  const cur = getSettings_();
  cur.notifyEmail = 'pti.sdbinekas@gmail.com';
  cur.info = DEFAULT_SETTINGS.info;
  const sh = sheet_(SH.S, ['key', 'value']);
  const rows = Object.keys(cur).map(k => [k, safe_(cur[k])]);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  sh.getRange(2, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
  const admins = getAdmins_();
  ['pti.sdbinekas@gmail.com', 'fkrisabesal22@gmail.com', 'lantangyoga10@gmail.com'].forEach(e => {
    if (admins[e]) { console.log('Sudah admin: ' + e); return; }
    const pw = 'PTI-' + Utilities.getUuid().slice(0, 8);
    admins[e] = hashPw_(pw);
    console.log('ADMIN BARU: ' + e + ' / password awal: ' + pw);
  });
  saveAdmins_(admins);
  console.log('Selesai. Admin sekarang: ' + Object.keys(admins).join(', '));
}


/* ================= Logo, daftar tunggu, kehadiran, ringkasan guru, jadwal otomatis ================= */

/** Logo sekolah di header email. Berkas logo.png harus ada di folder yang sama dengan halaman (GitHub Pages). */
function logoHtml_() {
  const u = appUrl_();
  if (!u || !getSettings_().publicUrl) return '';
  return '<img src="' + h_(u.replace(/\/?$/, '/') + 'logo.png') + '" alt="Sekolah Dasar Binekas" width="120" style="display:block;width:120px;height:auto;background:#ffffff;border-radius:10px;padding:6px;margin:0 0 14px">';
}

/** Orang tua mendaftar tunggu untuk guru yang jamnya penuh. */
function joinWaitlist(p) {
  p = p || {};
  const t = rows_(SH.T, T_COLS).find(x => x.id === p.teacherId && isOn_(x.active));
  if (!t) throw new Error('Guru tidak ditemukan.');
  const e = clean_(p.email, 120).toLowerCase(), pn = clean_(p.parentName, 80), sn = clean_(p.studentName, 80), sc = clean_(p.studentClass, 60);
  if (!pn || !sn || !sc) throw new Error('Nama orang tua, nama anak, dan kelas wajib diisi.');
  if (!/^\S+@\S+\.\S+$/.test(e)) throw new Error('Email belum benar.');
  if (!teachesC_(t, sc)) throw new Error('Guru ini tidak mengajar kelas ' + sc + '.');
  return withLock_(() => {
    const all = rows_(SH.W, W_COLS);
    if (all.some(w => w.status === 'Menunggu' && w.teacherId === t.id && w.email === e && w.studentName.toLowerCase() === sn.toLowerCase())) return { ok: true, already: true };
    append_(SH.W, W_COLS, { id: 'W' + Date.now().toString(36).toUpperCase(), teacherId: t.id, teacherName: t.name, studentClass: sc, parentName: pn, studentName: sn, email: e, createdAt: now_(), status: 'Menunggu' });
    return { ok: true };
  });
}

/** Dipanggil setelah ada jam yang kosong lagi: email 2 orang pertama yang menunggu guru tersebut. */
function notifyWaitlist_(teacherId) {
  try {
    const waiting = rows_(SH.W, W_COLS).filter(w => w.teacherId === teacherId && w.status === 'Menunggu');
    if (!waiting.length) return 0;
    const s = getSettings_(), url = appUrl_();
    let n = 0;
    waiting.slice(0, 2).forEach(w => {
      const inner = '<p style="font-size:15px;line-height:1.55;color:#3d3f55;margin:0 0 18px">Halo <b>' + h_(w.parentName) + '</b>,<br>Ada jam kosong untuk <b>' + h_(w.teacherName) + '</b> (anak: ' + h_(w.studentName) + ', ' + h_(w.studentClass) + '). Jam yang kosong bisa diambil siapa saja, jadi segera pilih sebelum penuh lagi.</p>' +
        '<div style="margin:20px 0 10px">' + (url ? btn_(url, 'Pilih jadwal sekarang', true) : '') + '</div>';
      try {
        send_({ to: w.email, name: s.title || 'PTI', subject: 'Ada jam kosong untuk ' + w.teacherName + ' — PTI',
          body: 'Halo ' + w.parentName + ', ada jam kosong untuk ' + w.teacherName + '. Segera pilih jadwal: ' + url, htmlBody: shell_(s, 'Ada jam kosong', '#1e9e5a', 'Ada jam kosong untuk Anda', inner) });
        w.status = 'Diberi tahu'; update_(SH.W, W_COLS, w); n++;
      } catch (err) { console.warn('Email tunggu gagal: ' + err); }
    });
    return n;
  } catch (err) { console.warn('notifyWaitlist_: ' + err); return 0; }
}

/** Admin menandai kehadiran: '', 'Hadir', atau 'Tidak hadir'. */
function adminSetAttend(token, code, val) {
  auth_(token);
  if (['', 'Hadir', 'Tidak hadir'].indexOf(val) < 0) throw new Error('Nilai kehadiran tidak dikenal.');
  return withLock_(() => {
    const x = rows_(SH.B, B_COLS).find(r => r.code === code);
    if (!x) throw new Error('Booking tidak ditemukan.');
    x.attend = val; update_(SH.B, B_COLS, x);
    return true;
  });
}

/** Ringkasan jadwal sehari untuk tiap guru (hanya guru yang punya email). */
function sendTeacherSummary_(date) {
  const s = getSettings_(), all = rows_(SH.B, B_COLS).filter(b => b.status === 'Aktif' && b.date === date);
  let n = 0;
  rows_(SH.T, T_COLS).forEach(t => {
    if (!t.email) return;
    const mine = all.filter(b => b.teacherId === t.id).sort((a, b) => a.time.localeCompare(b.time));
    if (!mine.length) return;
    const rows = mine.map(b => '<tr><td style="padding:8px 6px;border-bottom:1px solid #ecebf5;font-weight:700;white-space:nowrap">' + h_(b.time + '–' + b.end) + '</td>' +
      '<td style="padding:8px 6px;border-bottom:1px solid #ecebf5">' + h_(b.studentName) + ' <span style="color:#6b6e85">(' + h_(b.studentClass) + ')</span><br><span style="color:#6b6e85;font-size:13px">' + h_(b.parentName) + ' · ' + h_(b.mode) + (b.topic ? ' · ' + h_(b.topic) : '') + '</span></td></tr>').join('');
    const inner = '<p style="font-size:15px;line-height:1.55;color:#3d3f55;margin:0 0 14px">Halo <b>' + h_(t.name) + '</b>, berikut jadwal PTI Anda pada <b>' + h_(tgl_(date)) + '</b>: ' + mine.length + ' sesi.</p>' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;font-size:14px">' + rows + '</table>';
    try {
      send_({ to: t.email, name: s.title || 'PTI', subject: 'Jadwal PTI Anda ' + tgl_(date) + ' (' + mine.length + ' sesi)',
        body: 'Jadwal PTI ' + t.name + ' ' + tgl_(date) + ':\n\n' + mine.map(b => b.time + '–' + b.end + '  ' + b.studentName + ' (' + b.studentClass + ') — ' + b.parentName + ' · ' + b.mode).join('\n'),
        htmlBody: shell_(s, 'Jadwal besok', '#241c80', 'Jadwal PTI Anda', inner, true) });
      n++;
    } catch (err) { console.warn('Ringkasan guru gagal: ' + err); }
  });
  return n;
}
function adminSendTeacherSummary(token, date) {
  auth_(token);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date || ''))) throw new Error('Pilih satu tanggal dulu.');
  return sendTeacherSummary_(date);
}

function besok_() { return Utilities.formatDate(new Date(Date.now() + 24 * 3600 * 1000), 'Asia/Jakarta', 'yyyy-MM-dd'); }

/** Pengingat otomatis H-1 ke orang tua (sekali per booking). */
function kirimPengingatOtomatis() {
  const d = besok_(), props = PropertiesService.getScriptProperties();
  let sent = {}; try { sent = JSON.parse(props.getProperty('REM') || '{}'); } catch (e) {}
  const s = getSettings_();
  let n = 0;
  rows_(SH.B, B_COLS).filter(b => b.status === 'Aktif' && b.date === d && !b.pair && b.email && !sent[b.code]).forEach(b => {
    if (mailParent_(b, s, 'pengingat')) { sent[b.code] = d; n++; }
  });
  props.setProperty('REM', JSON.stringify(sent));
  return n;
}

/** Salinan Sheet ke folder Drive "Cadangan PTI Binekas"; simpan 7 terakhir. */
function cadanganHarian() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const it = DriveApp.getFoldersByName('Cadangan PTI Binekas');
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder('Cadangan PTI Binekas');
  DriveApp.getFileById(ss.getId()).makeCopy('Cadangan PTI ' + Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH.mm'), folder);
  const files = []; const fi = folder.getFiles();
  while (fi.hasNext()) files.push(fi.next());
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated()).slice(7).forEach(f => f.setTrashed(true));
}

/** Dijalankan otomatis tiap sore: pengingat H-1, ringkasan guru, cadangan. */
function jalankanHarian() {
  try { kirimPengingatOtomatis(); } catch (e) { console.warn('Pengingat: ' + e); }
  try { sendTeacherSummary_(besok_()); } catch (e) { console.warn('Ringkasan: ' + e); }
  try { cadanganHarian(); } catch (e) { console.warn('Cadangan: ' + e); }
}

/** Jalankan SEKALI dari editor: memasang jadwal otomatis harian pukul 16.00 WIB. Aman dijalankan ulang. */
function pasangJadwalOtomatis() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'jalankanHarian').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('jalankanHarian').timeBased().everyDays(1).atHour(16).inTimezone('Asia/Jakarta').create();
  console.log('Terpasang: pengingat H-1, ringkasan guru, dan cadangan tiap hari sekitar pukul 16.00 WIB.');
}

/* ================= Akun admin ================= */

function getAdmins_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('ADMINS') || '{}'); } catch (e) { return {}; }
}
function saveAdmins_(a) { PropertiesService.getScriptProperties().setProperty('ADMINS', JSON.stringify(a)); }
function hashPw_(pw, salt) {
  salt = salt || Utilities.getUuid();
  let h = salt + '|' + pw;
  for (let i = 0; i < 200; i++) {
    h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h, Utilities.Charset.UTF_8)
      .map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
  }
  return { salt: salt, hash: h };
}
function auth_(token) {
  const email = token ? CacheService.getScriptCache().get('tok_' + token) : null;
  if (!email || !getAdmins_()[email]) throw new Error('SESI_HABIS: Sesi admin berakhir. Silakan masuk lagi.');
  CacheService.getScriptCache().put('tok_' + token, email, SESSION_SECONDS); // perpanjang sesi
  return email;
}

/* ================= Sheet helper ================= */

function sheet_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), cols.length).setNumberFormat('@'); // simpan semua sebagai teks
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else {
    if (sh.getMaxColumns() < cols.length) sh.insertColumnsAfter(sh.getMaxColumns(), cols.length - sh.getMaxColumns());
    if (String(sh.getRange(1, cols.length).getValue()) !== cols[cols.length - 1]) {
      sh.getRange(1, 1, 1, cols.length).setNumberFormat('@').setValues([cols]).setFontWeight('bold'); // tambah kolom baru di header
    }
  }
  return sh;
}
function rows_(name, cols) {
  const v = sheet_(name, cols).getDataRange().getDisplayValues();
  return v.slice(1).filter(r => r[0] !== '').map(r => { const o = {}; cols.forEach((c, i) => o[c] = r[i] || ''); return o; });
}
function append_(name, cols, obj) {
  const sh = sheet_(name, cols), r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, cols.length).setNumberFormat('@').setValues([cols.map(c => safe_(obj[c]))]);
}
function update_(name, cols, obj) {
  const sh = sheet_(name, cols), r = rowIndex_(sh, obj[cols[0]]);
  if (r < 0) return false;
  sh.getRange(r, 1, 1, cols.length).setNumberFormat('@').setValues([cols.map(c => safe_(obj[c]))]);
  return true;
}
function rowIndex_(sh, id) {
  const v = sh.getRange(1, 1, Math.max(1, sh.getLastRow()), 1).getDisplayValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === id) return i + 1;
  return -1;
}
function getSettings_() {
  const o = Object.assign({}, DEFAULT_SETTINGS);
  rows_(SH.S, ['key', 'value']).forEach(r => o[r.key] = r.value);
  return o;
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(45000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ================= Util ================= */

function now_() { return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyy-MM-dd HH:mm'); }
function clean_(v, max) { return String(v == null ? '' : v).replace(/[\u0000-\u0008\u000B-\u001F]/g, '').trim().slice(0, max || 200); }
/** Cegah isian form terbaca sebagai rumus di Sheet. */
function safe_(v) { v = v == null ? '' : String(v); return /^[=+@]/.test(v) ? "'" + v : v; }
function isOn_(v) { return String(v) !== 'false'; }
function toMin_(t) { const a = String(t).split(':').map(Number); return a[0] * 60 + (a[1] || 0); }
function fromMin_(m) { return ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2); }


/** Jalankan sekali dari editor: buat baris munaqosyah (15 menit setelah homeroom) untuk semua booking wali kelas yang belum punya. */
function siapkanMunaqosyah() {
  withLock_(() => {
    const T = rows_(SH.T, T_COLS), all = rows_(SH.B, B_COLS), log = [];
    all.filter(b => b.status === 'Aktif' && !b.pair).forEach(b => {
      const t = T.find(x => x.id === b.teacherId);
      if (!t || catOf_(t) !== 'kelas') return;
      if (all.some(x => x.pair === b.code && x.status === 'Aktif')) return;
      const m = T.find(x => catOf_(x) === 'tasmi' && isOn_(x.active) && clsList_(x).indexOf(b.studentClass) >= 0);
      if (!m) { log.push('TIDAK ADA guru munaqosyah: ' + b.studentClass + ' / ' + b.studentName); return; }
      const ms = b.end, me = fromMin_(toMin_(b.end) + MUN);
      if (clash_(all, m.id, b.date, ms, me, '')) { log.push('BENTROK: ' + b.studentName + ' ' + b.date + ' ' + ms); return; }
      const pb = Object.assign({}, b, { code: newCode_(all), teacherId: m.id, teacherName: m.name, room: m.room || '', time: ms, end: me,
        topic: 'Munaqosyah (bagian dari sesi ' + t.name + ')', pair: b.code, ppi: '', munTime: '', munName: '', reqDate: '', reqTime: '', reqEnd: '', reqNote: '', reqAt: '', attend: '' });
      b.munTime = ms; b.munName = m.name;
      update_(SH.B, B_COLS, b);
      append_(SH.B, B_COLS, pb);
      all.push(pb);
      log.push('OK: ' + b.studentName + ' (' + b.studentClass + ') -> ' + m.name + ' ' + ms + '-' + me);
    });
    Logger.log(log.length + ' baris\n' + log.join('\n'));
  });
}

/* ================= Sheet "Rekap": tabel live yang bisa diedit di Google Sheet ================= */
const REKAP = 'Rekap';
const REK_COLS = ['Tanggal', 'Jam', 'Selesai', 'Guru', 'Orang tua', 'Anak', 'Kelas', 'Email', 'Mode', 'Topik', 'Kode', 'Status', 'Dibuat', 'PPI'];

/** Isi Rekap = semua booking (termasuk Munaqosyah) urut tanggal, jam, guru. Baris baru yang belum lengkap dipertahankan di bawah. */
function rekapRefresh_(force) {
  const ss = SpreadsheetApp.getActive();
  const B = rows_(SH.B, B_COLS);
  const sig = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(B) + JSON.stringify(rows_(SH.T, T_COLS).map(t => [t.id, t.name, t.dates, t.start, t.end, t.classes, t.active])) + JSON.stringify(classCfg_())));
  const props = PropertiesService.getScriptProperties();
  let sh = ss.getSheetByName(REKAP);
  if (!force && sh && props.getProperty('REKAP_SIG') === sig) return false;
  const first = !sh;
  if (!sh) sh = ss.insertSheet(REKAP, 0);
  const n = REK_COLS.length;
  // baris yang sedang diketik (belum punya kode) dipertahankan
  let pending = [];
  if (!first && sh.getLastRow() > 1) {
    pending = sh.getRange(2, 1, sh.getLastRow() - 1, n).getDisplayValues().filter(r => !r[10] && r.some(v => String(v).trim() !== ''));
  }
  const list = B.slice().sort((a, b) => (a.date + a.time + a.teacherName).localeCompare(b.date + b.time + b.teacherName));
  const data = list.map(b => [b.date, b.time, b.end, b.teacherName, b.parentName, b.studentName, b.studentClass, b.email, b.mode, b.topic, b.code, b.status, b.createdAt, b.ppi === 'Ya' ? 'Ya' : '']).concat(pending);
  sh.getRange(1, 1, 1, n).setValues([REK_COLS]).setFontWeight('bold').setBackground('#e8e8f5');
  sh.setFrozenRows(1);
  const maxRows = Math.max(sh.getMaxRows(), data.length + 200);
  if (sh.getMaxRows() < maxRows) sh.insertRowsAfter(sh.getMaxRows(), maxRows - sh.getMaxRows());
  sh.getRange(2, 1, sh.getMaxRows() - 1, n).clearContent().clearNote().setBackground(null).setFontColor(null);
  sh.getRange(2, 1, sh.getMaxRows() - 1, n).setNumberFormat('@');
  if (data.length) sh.getRange(2, 1, data.length, n).setValues(data);
  // Munaqosyah (ikut homeroom) diberi warna abu: jangan diedit langsung
  const pair = list.map(b => !!b.pair), gray = [];
  pair.forEach((p, i) => { if (p) sh.getRange(i + 2, 1, 1, n).setFontColor('#888888').setBackground('#f3f3f3'); });
  list.forEach((b, i) => { if (b.status !== 'Aktif') sh.getRange(i + 2, 1, 1, n).setFontColor('#aa5555'); });
  sh.getRange(2, 11, sh.getMaxRows() - 1, 1).setFontColor('#777777');
  // pilihan (dropdown)
  const T = rows_(SH.T, T_COLS);
  const rule = (vals) => SpreadsheetApp.newDataValidation().requireValueInList(vals, true).setAllowInvalid(false).build();
  const rng = (c) => sh.getRange(2, c, sh.getMaxRows() - 1, 1);
  rng(4).setDataValidation(rule(T.map(t => t.name)));
  rng(9).setDataValidation(rule(['Tatap muka', 'Online']));
  rng(12).setDataValidation(rule(['Aktif', 'Dibatalkan']));
  rng(14).setDataValidation(rule(['Ya']));
  [95, 60, 60, 150, 170, 190, 90, 190, 90, 220, 90, 85, 125, 45].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  if (sh.getFilter()) sh.getFilter().remove();
  sh.getRange(1, 1, Math.max(2, data.length + 1), n).createFilter();
  sh.getRange('P1').setValue('Cara pakai: ubah sel langsung (otomatis tersimpan ke aplikasi), atau isi baris kosong di bawah untuk booking baru (wajib: Tanggal 2026-12-21, Jam 08:30, Guru, Anak, Kelas). Batalkan lewat Status = Dibatalkan. Baris abu-abu = Munaqosyah, ikut homeroom. Jangan ubah kolom Kode.').setWrap(true).setFontColor('#555555');
  sh.setColumnWidth(16, 320);
  rekapTeacherTabs_(ss, T);
  props.setProperty('REKAP_SIG', sig);
  return true;
}

/** Satu tab per guru seperti di file xlsx: per hari, semua jam (terisi & "— kosong —"). Ditulis ulang otomatis bila ada perubahan. */
function rekapTeacherTabs_(ss, T) {
  const props = PropertiesService.getScriptProperties();
  const old = JSON.parse(props.getProperty('REKAP_TABS') || '[]');
  const sigs = JSON.parse(props.getProperty('REKAP_TSIG') || '{}');
  const names = T.map(t => t.name);
  old.filter(x => names.indexOf(x) < 0).forEach(x => { const s = ss.getSheetByName(x); if (s) ss.deleteSheet(s); delete sigs[x]; });
  const act = rows_(SH.B, B_COLS).filter(b => b.status === 'Aktif');
  const gr = groups_(T, act, null, true), st = getSettings_();
  const W = ['Jam', 'Orang tua', 'Anak', 'Kelas', 'Email', 'Mode', 'Topik', 'Kode', 'Hadir', 'Catatan'], pad = n => Array(W.length - n).fill('');
  T.forEach(t => {
    const name = t.name, mine = gr.filter(g => g.t.id === t.id);
    const v = [], dates = [], heads = [], empties = [];
    v.push([name + ' \u2014 ' + [t.unit, t.kelas].filter(String).join(' \u00b7 ')].concat(pad(1)));
    v.push(['Otomatis dari tab Rekap (jadwal terbaru). Ubah/tambah booking di tab Rekap.'].concat(pad(1)));
    if (!mine.length) { v.push(Array(W.length).fill('')); v.push(['Belum ada jadwal'].concat(pad(1))); }
    mine.forEach(g => {
      v.push(Array(W.length).fill(''));
      dates.push(v.length + 1); v.push([tgl_(g.date)].concat(pad(1)));
      heads.push(v.length + 1); v.push(W);
      g.rows.forEach(r => {
        if (r.empty) { empties.push(v.length + 1); v.push([r.time + '\u2013' + r.end, '\u2014 kosong \u2014'].concat(pad(2))); }
        else v.push([r.time + '\u2013' + r.end, r.parentName, r.studentName, r.studentClass, r.email, r.mode, r.topic, r.code, '', '']);
      });
    });
    const sig = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(v))).slice(0, 12);
    let s = ss.getSheetByName(name);
    if (!s) s = ss.insertSheet(name);
    else if (sigs[name] === sig) return;
    s.clear();
    if (s.getMaxColumns() < W.length) s.insertColumnsAfter(s.getMaxColumns(), W.length - s.getMaxColumns());
    if (s.getMaxRows() < v.length + 5) s.insertRowsAfter(s.getMaxRows(), v.length + 5 - s.getMaxRows());
    s.getRange(1, 1, v.length, W.length).setNumberFormat('@').setValues(v);
    s.getRange(1, 1).setFontSize(14).setFontWeight('bold');
    s.getRange(2, 1).setFontColor('#777777');
    if (dates.length) s.getRangeList(dates.map(r => 'A' + r)).setFontWeight('bold').setFontSize(12);
    if (heads.length) s.getRangeList(heads.map(r => 'A' + r + ':J' + r)).setFontWeight('bold').setBackground('#241c80').setFontColor('#ffffff');
    if (empties.length) s.getRangeList(empties.map(r => 'A' + r + ':J' + r)).setFontColor('#999999');
    s.setColumnWidths(1, W.length, 110); s.setColumnWidth(2, 150); s.setColumnWidth(5, 190); s.setColumnWidth(7, 220); s.setColumnWidth(9, 60); s.setColumnWidth(10, 160);
    s.setTabColor(catOf_(t) === 'kelas' ? '#4a4ac0' : catOf_(t) === 'tasmi' ? '#2e9b5f' : '#e08a00');
    sigs[name] = sig;
  });
  props.setProperty('REKAP_TABS', JSON.stringify(names));
  props.setProperty('REKAP_TSIG', JSON.stringify(sigs));
}

/** Dipanggil trigger edit: ubahan di tab Rekap diteruskan ke aplikasi (dengan pemeriksaan). */
function rekapOnEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  if (sh.getName() !== REKAP) return;
  const r1 = e.range.getRow(), r2 = r1 + e.range.getNumRows() - 1, c1 = e.range.getColumn(), c2 = c1 + e.range.getNumColumns() - 1;
  if (r2 < 2 || c1 >= 15) return;
  const ss = SpreadsheetApp.getActive();
  try {
    withLock_(() => {
      const T = rows_(SH.T, T_COLS), all = rows_(SH.B, B_COLS);
      const vals = sh.getRange(Math.max(2, r1), 1, r2 - Math.max(2, r1) + 1, REK_COLS.length).getDisplayValues();
      const send = [], errs = [], touched = [];
      vals.forEach((v, i) => {
        const rowNo = Math.max(2, r1) + i, code = String(v[10] || '').trim().toUpperCase();
        if (v.every(x => String(x).trim() === '')) return;
        const old = code ? all.find(x => x.code === code) : null;
        if (code && !old) { errs.push('Baris ' + rowNo + ': kode ' + code + ' tidak dikenal (jangan ubah kolom Kode).'); touched.push(1); return; }
        if (old && old.pair) { errs.push('Baris ' + rowNo + ': Munaqosyah ikut sesi homeroom, ubah di baris homeroom-nya.'); touched.push(1); return; }
        if (!old && !(v[0] && v[1] && v[3] && v[5] && v[6])) return; // baris baru belum lengkap: tunggu
        const tn = String(v[3]).trim(), tm = T.filter(x => x.name === tn);
        if (tm.length !== 1) { errs.push('Baris ' + rowNo + ': guru "' + tn + '" ' + (tm.length ? 'namanya ganda' : 'tidak ditemukan') + '.'); touched.push(1); return; }
        const row = { code: code, date: String(v[0]).trim(), time: v[1], end: v[2], teacherId: tm[0].id, parentName: v[4], studentName: v[5], studentClass: v[6], email: v[7], mode: v[8], topic: v[9], status: v[11] || 'Aktif', ppi: String(v[13]).trim() === 'Ya' };
        const single = e.range.getNumRows() === 1 && e.range.getNumColumns() === 1;
        if (old && single && c1 === 2) { row.end = fromMin_(toMin_(String(v[1]).replace('.', ':')) + (toMin_(old.end) - toMin_(old.time))); }
        if (old && single && c1 === 14 && catOf_(tm[0]) === 'kelas') { row.end = fromMin_(toMin_(String(v[1]).replace('.', ':')) + (row.ppi ? 30 : 15)); }
        if (!old && !row.end) row.end = '';
        send.push({ row: row, rowNo: rowNo });
      });
      let msg = errs.slice();
      if (send.length) {
        const res = gridApply_(send.map(x => x.row), false);
        res.errors.forEach(x => msg.push('Baris ' + send[x.row].rowNo + ': ' + x.msg.replace(/^Baris \d+[^:]*: /, '')));
        touched.push(res.saved);
      }
      if (send.length || touched.length) rekapRefresh_(true);
      if (msg.length) ss.toast(msg.join('\n').slice(0, 900), 'Tidak tersimpan', 25);
      else if (send.length) ss.toast('Tersimpan ke aplikasi.', 'Rekap', 3);
    });
  } catch (err) { ss.toast(String(err.message || err), 'Gagal menyimpan', 20); }
}

/** Trigger tiap menit: perubahan dari aplikasi (orang tua daftar, admin ubah) muncul di Rekap. */
function rekapTick() {
  try { withLock_(() => rekapRefresh_(false)); } catch (e) {}
}

/** Jalankan sekali dari editor: membuat tab Rekap + tab per guru dan memasang trigger. */
function pasangRekap() {
  const ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().filter(t => ['rekapOnEdit', 'rekapTick'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('rekapOnEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('rekapTick').timeBased().everyMinutes(1).create();
  withLock_(() => rekapRefresh_(true));
  Logger.log('Rekap siap: ' + ss.getSheetByName(REKAP).getLastRow() + ' baris, tab guru ' + JSON.parse(PropertiesService.getScriptProperties().getProperty('REKAP_TABS') || '[]').length);
}
