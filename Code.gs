// ============================================================================
// CODE.GS - JURNAL LIBURAN DIGITAL (Google Apps Script - Final Forensic v3)
// ============================================================================
const PROP = PropertiesService.getScriptProperties();
const DATES = makeDates_();
const WIB_TZ = 'Asia/Jakarta';

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Jurnal Liburan Digital')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Jalankan sekali dari editor Apps Script untuk membuat/merapikan database Google Sheets.
function setup() {
  let id = PROP.getProperty('SPREADSHEET_ID');
  let ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('Database Jurnal Liburan Digital 2026-2027');
    id = ss.getId();
    PROP.setProperty('SPREADSHEET_ID', id);
  }

  const oldTz = ss.getSpreadsheetTimeZone() || WIB_TZ;
  const shJ = ensureSheet_(ss, 'Journals', [
    'email', 'name', 'date', 'prayers_json', 'tilawah_json',
    'service_tasks_json', 'learning_tasks_json', 'general_note', 'updated_at'
  ]);

  // Normalisasi tanggal lama (Date object -> teks YYYY-MM-DD) sebelum mengunci format Plain Text (@)
  const lastRow = shJ.getLastRow();
  if (lastRow >= 2) {
    const colC = shJ.getRange(2, 3, lastRow - 1, 1).getValues();
    const normalized = colC.map(r => [dateString_(r[0], oldTz)]);
    shJ.getRange(2, 3, lastRow - 1, 1).setNumberFormat('@').setValues(normalized);
  }
  shJ.getRange('C:C').setNumberFormat('@');

  ss.setSpreadsheetTimeZone(WIB_TZ);
  ensureSheet_(ss, 'Users', ['email', 'name', 'role', 'first_seen']);

  Logger.log('Database siap: ' + ss.getUrl());
  return ss.getUrl();
}

// Jalankan sekali (atau setiap kali mengubah daftar email guru) dari editor Apps Script.
function setConfiguration() {
  PROP.setProperty('GOOGLE_CLIENT_ID', '546966712137-tajd1omt267vlr26aratqddi4mojp0ai.apps.googleusercontent.com');

  // Ganti daftar email guru di bawah ini (pisahkan dengan koma):
  const teacherEmails = 'guru1@gmail.com,guru2@gmail.com';
  const existingTeachers = PROP.getProperty('TEACHER_EMAILS') || '';
  if (teacherEmails !== 'guru1@gmail.com,guru2@gmail.com' || !existingTeachers) {
    PROP.setProperty('TEACHER_EMAILS', teacherEmails);
  }
  Logger.log('Konfigurasi tersimpan. TEACHER_EMAILS = ' + PROP.getProperty('TEACHER_EMAILS'));
}

function getPublicConfig() {
  return {
    clientId: PROP.getProperty('GOOGLE_CLIENT_ID') || '',
    todayWib: getTodayWib_()
  };
}

function loginWithGoogle(idToken) {
  const identity = verifyGoogleToken_(idToken);
  const role = getRole_(identity.email);
  upsertUser_(identity.email, identity.name, role);
  return {
    email: identity.email,
    name: identity.name,
    role: role,
    todayWib: getTodayWib_()
  };
}

// Verifikasi token Google + Cache maksimal 10 menit agar hemat kuota UrlFetchApp harian
function verifyGoogleToken_(token) {
  if (!token) throw new Error('TOKEN_EXPIRED: Silakan masuk dengan akun Google.');

  const clientId = PROP.getProperty('GOOGLE_CLIENT_ID');
  if (!clientId) throw new Error('GOOGLE_CLIENT_ID belum dikonfigurasi. Jalankan setConfiguration().');

  const cache = CacheService.getScriptCache();
  const cacheKey = 'gtok_' + hashToken_(token);
  const cached = cache.get(cacheKey);
  if (cached) {
    try {
      const obj = JSON.parse(cached);
      if (obj.exp && obj.exp * 1000 > Date.now() + 15000) {
        return { email: obj.email, name: obj.name };
      }
    } catch (e) {}
  }

  const url = 'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token);
  let response;
  try {
    response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  } catch (e) {
    throw new Error('Koneksi ke server verifikasi Google sedang terganggu. Coba lagi sebentar.');
  }

  const code = response.getResponseCode();
  if (code === 400 || code === 401) {
    throw new Error('TOKEN_EXPIRED: Sesi login Google sudah habis. Silakan login kembali.');
  }
  if (code !== 200) {
    throw new Error('Server Google sedang sibuk (HTTP ' + code + '). Coba lagi sebentar.');
  }

  let data;
  try {
    data = JSON.parse(response.getContentText());
  } catch (e) {
    throw new Error('Gagal membaca respon verifikasi Google. Coba lagi.');
  }

  if (data.aud !== clientId) {
    throw new Error('Client ID tidak cocok.');
  }
  if (String(data.email_verified) !== 'true' || !data.email) {
    throw new Error('Email Google belum terverifikasi.');
  }

  const identity = {
    email: String(data.email).toLowerCase().trim(),
    name: String(data.name || data.email.split('@')[0]).trim().slice(0, 120),
    exp: Number(data.exp || 0)
  };

  const remainingSec = identity.exp ? Math.floor((identity.exp * 1000 - Date.now()) / 1000) - 30 : 600;
  const ttl = Math.max(30, Math.min(600, remainingSec));
  if (remainingSec > 30) {
    try { cache.put(cacheKey, JSON.stringify(identity), ttl); } catch (e) {}
  }

  return { email: identity.email, name: identity.name };
}

function getMyJournals(idToken) {
  const identity = verifyGoogleToken_(idToken);
  const ctx = getSpreadsheetContext_();
  const sh = getSheetFrom_(ctx.ss, 'Journals');
  const values = sh.getDataRange().getValues();

  // Deduplikasi per tanggal valid (simpan baris paling bawah jika ada duplikat lama)
  const byDate = {};
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0] || '').toLowerCase().trim() === identity.email) {
      const item = rowToJournal_(values[i], ctx.tz);
      if (DATES.includes(item.date)) byDate[item.date] = item;
    }
  }
  return Object.keys(byDate)
    .sort((a, b) => a.localeCompare(b))
    .map(d => byDate[d]);
}

function saveJournal(idToken, payload) {
  const identity = verifyGoogleToken_(idToken);
  if (!payload || !DATES.includes(payload.date)) {
    throw new Error('Tanggal di luar periode jurnal (21 Des 2026 – 4 Jan 2027).');
  }

  const prayers = payload.prayers || {};
  const allowed = ['Subuh', 'Dzuhur', 'Ashar', 'Maghrib', 'Isya'];
  const cleanPrayers = {};
  allowed.forEach(p => { cleanPrayers[p] = prayers[p] === true; });

  const cleanTilawah = cleanTilawah_(payload.tilawah);
  const cleanServices = cleanTasks_(payload.serviceTasks, false);
  const cleanLearning = cleanTasks_(payload.learningTasks, true);
  const cleanNote = String(payload.generalNote || '').trim().slice(0, 2000);

  // safeSheetText_ mencegah teks awalan =, +, -, @ berubah jadi #NAME? di Google Sheets
  const row = [
    identity.email,
    safeSheetText_(identity.name),
    payload.date,
    JSON.stringify(cleanPrayers),
    JSON.stringify(cleanTilawah),
    JSON.stringify(cleanServices),
    JSON.stringify(cleanLearning),
    safeSheetText_(cleanNote),
    new Date()
  ];

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('Server sedang ramai. Tunggu sebentar lalu klik Simpan lagi.');
  }
  try {
    const ctx = getSpreadsheetContext_();
    const sh = getSheetFrom_(ctx.ss, 'Journals');
    const last = sh.getLastRow();
    let target = 0;
    if (last >= 2) {
      const data = sh.getRange(2, 1, last - 1, 3).getValues();
      // Cari dari baris PALING BAWAH agar konsisten dengan deduplikasi getMyJournals & getTeacherDashboard
      for (let i = data.length - 1; i >= 0; i--) {
        if (String(data[i][0] || '').toLowerCase().trim() === identity.email &&
            dateString_(data[i][2], ctx.tz) === payload.date) {
          target = i + 2;
          break;
        }
      }
    }
    if (!target) target = sh.getLastRow() + 1;
    sh.getRange(target, 3).setNumberFormat('@');
    sh.getRange(target, 1, 1, row.length).setValues([row]);
  } finally {
    lock.releaseLock();
  }

  return {
    ok: true,
    updatedAt: new Date().toISOString(),
    journal: {
      email: identity.email,
      name: identity.name,
      date: payload.date,
      prayers: cleanPrayers,
      tilawah: cleanTilawah,
      serviceTasks: cleanServices,
      learningTasks: cleanLearning,
      generalNote: cleanNote
    }
  };
}

function getTeacherDashboard(idToken) {
  const identity = verifyGoogleToken_(idToken);
  const teacherSet = getTeacherSet_();
  if (!teacherSet.has(identity.email)) {
    throw new Error('Akses khusus guru.');
  }

  const ctx = getSpreadsheetContext_();
  const journalRows = getSheetFrom_(ctx.ss, 'Journals').getDataRange().getValues();
  const userRows = getSheetFrom_(ctx.ss, 'Users').getDataRange().getValues();

  // Deduplikasi per (email, date valid) dan kecualikan baris milik guru dari statistik siswa
  const uniqueMap = {};
  for (let i = 1; i < journalRows.length; i++) {
    if (!journalRows[i][0]) continue;
    const j = rowToJournal_(journalRows[i], ctx.tz);
    if (!j.email || !DATES.includes(j.date) || teacherSet.has(j.email)) continue;
    uniqueMap[j.email + '|' + j.date] = j;
  }
  const journals = Object.keys(uniqueMap).map(k => uniqueMap[k]);

  const byEmail = {};
  for (let i = 1; i < userRows.length; i++) {
    const email = String(userRows[i][0] || '').toLowerCase().trim();
    if (email && !teacherSet.has(email)) {
      byEmail[email] = {
        email: email,
        name: String(userRows[i][1] || email),
        count: 0,
        prayerDone: 0,
        prayerTotal: 0,
        tilawah: 0
      };
    }
  }

  journals.forEach(j => {
    const key = j.email;
    if (!byEmail[key]) {
      byEmail[key] = {
        email: key,
        name: j.name || key,
        count: 0,
        prayerDone: 0,
        prayerTotal: 0,
        tilawah: 0
      };
    }
    const s = byEmail[key];
    s.count++;
    ['Subuh', 'Dzuhur', 'Ashar', 'Maghrib', 'Isya'].forEach(p => {
      s.prayerTotal++;
      if (j.prayers && j.prayers[p]) s.prayerDone++;
    });
    if (j.tilawah && j.tilawah.done) s.tilawah++;
  });

  const students = Object.keys(byEmail)
    .map(k => byEmail[k])
    .sort((a, b) => a.name.localeCompare(b.name));

  return { students: students, journals: journals };
}

function getTeacherSet_() {
  return new Set(
    (PROP.getProperty('TEACHER_EMAILS') || '')
      .split(',')
      .map(x => x.trim().toLowerCase())
      .filter(Boolean)
  );
}

function getRole_(email) {
  return getTeacherSet_().has(String(email || '').toLowerCase().trim()) ? 'teacher' : 'student';
}

function upsertUser_(email, name, role) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;
  try {
    const ctx = getSpreadsheetContext_();
    const sh = getSheetFrom_(ctx.ss, 'Users');
    const values = sh.getDataRange().getValues();
    // Cari dari baris paling bawah agar konsisten jika ada duplikat lama
    for (let i = values.length - 1; i >= 1; i--) {
      if (String(values[i][0] || '').toLowerCase().trim() === email) {
        sh.getRange(i + 1, 2, 1, 2).setValues([[safeSheetText_(name), role]]);
        return;
      }
    }
    sh.appendRow([email, safeSheetText_(name), role, new Date()]);
  } finally {
    lock.releaseLock();
  }
}

function getSpreadsheetContext_() {
  const id = PROP.getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Database belum dibuat. Jalankan setup() di Apps Script.');
  const ss = SpreadsheetApp.openById(id);
  return { ss: ss, tz: ss.getSpreadsheetTimeZone() || WIB_TZ };
}

function getSheetFrom_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error('Sheet ' + name + ' tidak ditemukan. Jalankan setup().');
  return sh;
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.appendRow(headers);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#0c6b50')
    .setFontColor('#ffffff');
  return sh;
}

function safeSheetText_(str) {
  const s = String(str || '');
  if (/^[=+\-@']/.test(s)) return "'" + s;
  return s;
}

function cleanTilawah_(t) {
  if (!t || typeof t !== 'object') {
    return { done: false, surah: '', ayah_start: null, ayah_end: null, pages: 0, duration: 0, note: '' };
  }
  const startRaw = Number(t.ayah_start);
  const endRaw = Number(t.ayah_end);
  const ayahStart = startRaw > 0 ? Math.min(500, Math.floor(startRaw)) : null;
  let ayahEnd = endRaw > 0 ? Math.min(500, Math.floor(endRaw)) : null;
  if (ayahStart && ayahEnd && ayahEnd < ayahStart) ayahEnd = ayahStart;

  return {
    done: t.done === true,
    surah: String(t.surah || '').trim().slice(0, 150),
    ayah_start: ayahStart,
    ayah_end: ayahEnd,
    pages: Math.max(0, Math.min(604, Number(t.pages) || 0)),
    duration: Math.max(0, Math.min(1440, Math.floor(Number(t.duration) || 0))),
    note: String(t.note || '').trim().slice(0, 1000)
  };
}

function cleanTasks_(arr, learning) {
  if (!Array.isArray(arr)) return [];
  return arr.slice(0, 30).map(x => ({
    name: String((x && x.name) || '').trim().slice(0, 250),
    ...(learning
      ? { topic: String((x && x.topic) || '').trim().slice(0, 500) }
      : { time: String((x && x.time) || '').trim().slice(0, 10) }),
    duration: Math.max(0, Math.min(1440, Math.floor(Number(x && x.duration) || 0)))
  })).filter(x => x.name);
}

function rowToJournal_(r, tz) {
  return {
    email: String(r[0] || '').toLowerCase().trim(),
    name: String(r[1] || ''),
    date: dateString_(r[2], tz),
    prayers: parseJson_(r[3], {}),
    tilawah: parseJson_(r[4], {}),
    serviceTasks: parseJson_(r[5], []),
    learningTasks: parseJson_(r[6], []),
    generalNote: String(r[7] || '')
  };
}

// Validasi tipe hasil JSON.parse agar null/primitif tidak memicu error .map() di browser
function parseJson_(v, fallback) {
  try {
    const parsed = JSON.parse(v || '');
    if (Array.isArray(fallback)) {
      return Array.isArray(parsed) ? parsed : fallback;
    }
    if (fallback && typeof fallback === 'object') {
      return (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) ? parsed : fallback;
    }
    return parsed ?? fallback;
  } catch (e) {
    return fallback;
  }
}

function dateString_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz || WIB_TZ, 'yyyy-MM-dd');
  return String(v || '').trim().slice(0, 10);
}

function getTodayWib_() {
  return Utilities.formatDate(new Date(), WIB_TZ, 'yyyy-MM-dd');
}

function makeDates_() {
  const out = [];
  const d = new Date(Date.UTC(2026, 11, 21));
  for (let i = 0; i < 15; i++) {
    out.push(Utilities.formatDate(new Date(d.getTime() + i * 86400000), 'UTC', 'yyyy-MM-dd'));
  }
  return out;
}

function hashToken_(str) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(str));
  return digest.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('').slice(0, 32);
}
