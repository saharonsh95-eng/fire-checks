/**
 * טפסי בדיקה – מילוי בטלפון ויצירת קובץ Word מלא
 *
 * התבניות והגדרות הטפסים נמצאות בקובץ fire_templates.zip בדרייב של החשבון הייעודי.
 * קבצי ה-Word המלאים נשמרים בתיקייה "טפסים – בדיקות רכבים" / <שם התחנה>.
 */

const TEMPLATES_ZIP = 'fire_templates.zip';
const FILES_ROOT = 'טפסים – בדיקות רכבים';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

// איזה טופס שבועי לכל רכב (נגררים: טופס נגרר; בדיקה יומית: טופס יומי לכל הרכבים)
const WEEKLY_TEMPLATE = {
  '401': 'w_full', '406': 'w_full', '475': 'w_full', '499': 'w_full', '472': 'w_full',
  '440': 'w_full', '404': 'w_full', '462': 'w_full', '407': 'w_full', '468': 'w_full',
  '480': 'w_480', '360': 'w_360', '370': 'w_mnp', '41': 'w_mnp',
  '495': 'w_basic', '491': 'w_basic', 'חוף 10': 'w_basic',
  'חוף 84': 'w_84',
  'משאית לוגיסטיקה': 'truck',
};

// השם הרשמי שנכתב בראש הטופס (כשהוא שונה מהשם באפליקציה)
const OFFICIAL_NAME = {
  'משאית לוגיסטיקה': 'חוף 85',
  'נגרר משאבות': '11 משאבות',
  'נגרר דוחף עשן': '15 . נגרר דוחף עשן מנהרות',
  'נגרר חפ"ק': 'נגרר חפ"ק מחוז',
  'נגרר אימונים': 'נגרר חומ"ס (7)',
};

/* ---------------- פונקציות שהאתר קורא להן ---------------- */

function apiForm(code, vehicle, type) {
  const a = auth_(code);
  if (a.role !== 'station') throw new Error('אין הרשאה');
  const tpl = templateFor_(a.station, String(vehicle || '').trim(), type);
  const form = forms_()[tpl];
  if (!form) throw new Error('לא נמצא טופס עבור ' + vehicle);
  return { vehicle: vehicle, type: type, tpl: tpl, kind: form.kind, title: form.title, topics: form.topics };
}

function apiSubmit(code, vehicle, type, name, notes) {
  const a = auth_(code);
  if (a.role !== 'station') throw new Error('רק תחנה יכולה לשלוח טופס');
  vehicle = String(vehicle || '').trim();
  const t = TYPES[type];
  if (!t) throw new Error('סוג טופס לא תקין');
  const tpl = templateFor_(a.station, vehicle, type);
  name = safeText_(name).slice(0, 40);
  if (!name) throw new Error('יש להזין שם');

  const form = forms_()[tpl];
  const lines = {};
  form.topics.forEach(function (tp) {
    tp.lines.forEach(function (l) { lines[l.k] = { topic: tp.name, equip: !!tp.equip, text: l.t }; });
  });
  const clean = {};
  (notes || []).forEach(function (n) {
    const k = String(n && n.k || '');
    const text = String(n && n.text || '').trim().slice(0, 300);
    if (lines[k] && text) clean[k] = { text: text, lapid: !!n.lapid };
  });

  const now = new Date();
  const dateKey = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  const values = formValues_(form, clean, lines, {
    VEH: OFFICIAL_NAME[vehicle] || vehicle,
    DATE: Utilities.formatDate(now, TZ, 'dd/MM/yyyy'),
    NAME: name,
  });
  const fileName = dateKey + ' ' + vehicle + ' – ' + (type === 'daily' ? 'בדיקה יומית' : 'טיפול שבועי') + '.docx';
  const blob = fillTemplate_(tpl, values, fileName);
  const summary = Object.keys(clean).map(function (k) {
    return lines[k].topic + ': ' + clean[k].text + (form.kind === 'daily' ? (clean[k].lapid ? ' (הועבר ללפיד)' : '') : '');
  }).join(' | ');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const file = stationFolder_(a.station.name).createFile(blob);
    ensureLogColumns_(a.cfg.ss);
    a.cfg.ss.getSheetByName(SHEET_LOG).appendRow([
      Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm'), dateKey,
      a.station.name, vehicle, t, name, safeText_(summary), file.getId(), '',
    ]);
  } finally {
    lock.releaseLock();
  }
  return stationStatus_(a.cfg, a.station);
}

function apiFiles(code) {
  const a = auth_(code);
  if (a.role !== 'station') throw new Error('אין הרשאה');
  const since = addDays_(todayKey_(), -13);
  return readLog_(a.cfg.ss, since)
    .filter(function (e) { return e.station === a.station.name && e.fileId; })
    .reverse()
    .map(function (e) {
      return {
        fileId: e.fileId, date: e.date, time: e.ts.slice(11, 16), vehicle: e.vehicle,
        type: e.type, name: e.name, faults: e.faults, downloaded: e.downloaded,
      };
    });
}

function apiDownload(code, fileId) {
  const a = auth_(code);
  if (a.role !== 'station') throw new Error('אין הרשאה');
  fileId = String(fileId || '');
  const log = readLog_(a.cfg.ss, addDays_(todayKey_(), -60));
  const e = log.filter(function (x) { return x.fileId === fileId && x.station === a.station.name; })[0];
  if (!e) throw new Error('הקובץ לא נמצא');
  const file = DriveApp.getFileById(fileId);
  a.cfg.ss.getSheetByName(SHEET_LOG).getRange(e.row, 9)
    .setValue(Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'));
  return { name: file.getName(), b64: Utilities.base64Encode(file.getBlob().getBytes()) };
}

/* ---------------- עזר ---------------- */

function templateFor_(station, vehicle, type) {
  if (station.vehicles.indexOf(vehicle) < 0) throw new Error('הרכב לא שייך לתחנה');
  const trailer = station.trailers.indexOf(vehicle) >= 0;
  if (type === 'daily') {
    if (trailer) throw new Error('לנגררים יש רק טיפול שבועי');
    return 'daily';
  }
  if (type !== 'weekly') throw new Error('סוג טופס לא תקין');
  return trailer ? 'trailer' : (WEEKLY_TEMPLATE[vehicle] || 'w_basic');
}

function templatesFile_() {
  const it = DriveApp.getFilesByName(TEMPLATES_ZIP);
  if (!it.hasNext()) throw new Error('קובץ התבניות ' + TEMPLATES_ZIP + ' לא נמצא בדרייב');
  return it.next();
}

function templateParts_() {
  return Utilities.unzip(templatesFile_().getBlob().setContentType('application/zip'));
}

function forms_() {
  const file = templatesFile_();
  const key = 'forms_' + file.getId() + '_' + file.getLastUpdated().getTime();
  const cache = CacheService.getScriptCache();
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const b = Utilities.unzip(file.getBlob().setContentType('application/zip'))
    .filter(function (x) { return x.getName() === 'forms.json'; })[0];
  if (!b) throw new Error('forms.json חסר בקובץ התבניות');
  const s = b.getDataAsString('UTF-8');
  try { cache.put(key, s, 21600); } catch (e) {}
  return JSON.parse(s);
}

function formValues_(form, notes, lines, base) {
  const v = Object.assign({}, base);
  const all = [];
  form.topics.forEach(function (tp) {
    tp.lines.forEach(function (l) {
      const k = l.k, n = notes[k];
      if (form.kind === 'daily') {
        v[k + '_OK'] = n ? '' : 'V';
        v[k + '_NOK'] = n ? 'X' : '';
        if (n) { v[k + '_F'] = n.text; v[k + (n.lapid ? '_LY' : '_LN')] = 'V'; }
      } else if (form.kind === 'weekly') {
        v[k + '_S'] = n ? 'לא תקין' : 'תקין';
        if (n) all.push((tp.equip ? tp.name + ': ' : '') + n.text);
      } else {
        v[k + '_OK'] = n ? '' : 'V';
        v[k + '_NOK'] = n ? 'X' : '';
        if (n) v[k + '_N'] = n.text;
      }
    });
  });
  v.NOTES = all.join('; ');
  return v;
}

function xmlEsc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function fillTemplate_(tpl, values, fileName) {
  const docx = templateParts_().filter(function (b) { return b.getName() === tpl + '.docx'; })[0];
  if (!docx) throw new Error('התבנית ' + tpl + ' לא נמצאה');
  const parts = Utilities.unzip(docx.setContentType('application/zip')).map(function (p) {
    const n = p.getName();
    if (!/^word\/.*\.xml$/.test(n)) return p;
    const xml = p.getDataAsString('UTF-8').replace(/\[\[([A-Z0-9_]+)\]\]/g, function (m, k) {
      return xmlEsc_(values[k] || '');
    });
    return Utilities.newBlob(xml, 'application/xml', n);
  });
  parts.sort(function (x, y) {
    return (x.getName() === '[Content_Types].xml' ? 0 : 1) - (y.getName() === '[Content_Types].xml' ? 0 : 1);
  });
  return Utilities.zip(parts, fileName).setContentType(DOCX_MIME).setName(fileName);
}

function stationFolder_(stationName) {
  const root = getOrCreateFolder_(DriveApp.getRootFolder(), FILES_ROOT);
  return getOrCreateFolder_(root, stationName);
}

function getOrCreateFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function ensureLogColumns_(ss) {
  const sh = ss.getSheetByName(SHEET_LOG);
  if (String(sh.getRange(1, 8).getValue()) !== 'קובץ') {
    sh.getRange(1, 8, 1, 2).setValues([['קובץ', 'הורד']]).setFontWeight('bold');
    sh.getRange('H:I').setNumberFormat('@');
  }
}

// בדיקה עצמית: יוצר טופס לדוגמה בתיקייה "בדיקה" (להרצה מהעורך)
function testForms() {
  const f = forms_();
  Logger.log('טפסים: ' + Object.keys(f).join(', '));
  const blob = fillTemplate_('daily', formValues_(f.daily, {}, {}, { VEH: '401', DATE: 'בדיקה', NAME: 'בדיקה' }), 'בדיקה.docx');
  const file = stationFolder_('בדיקה').createFile(blob);
  Logger.log('✅ נוצר קובץ לדוגמה: ' + file.getUrl());
}
