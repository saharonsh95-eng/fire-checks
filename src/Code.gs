/**
 * מעקב בדיקות רכבים – כבאות
 * גרסה 2.0: מילוי טפסים ויצירת Word, נגררים (שבועי בלבד), בחירת תחנה מתפריט, תאריך התחלה, סימון "מילאנו" לבדיקה יומית / טיפול שבועי + לוח מעקב למנהל + תזכורת במייל
 *
 * הפעלה ראשונה: להריץ את הפונקציה setup (פעם אחת בלבד).
 * תזכורת יומית במייל (לא חובה): להריץ את installReminder.
 */

const TZ = 'Asia/Jerusalem';

const DEFAULT_STATIONS = [
  { name: 'תחנת חלץ',       vehicles: ['401', '406', '475', '480', '499', '370', '495', '472', '360', '41', 'חוף 84', 'חוף 10', 'משאית לוגיסטיקה'] },
  { name: 'תחנת מערב',      vehicles: ['440'] },
  { name: 'תחנת כרמל',      vehicles: ['404'] },
  { name: 'תחנת פארק',      vehicles: ['462', '491'] },
  { name: 'תחנת טירת כרמל', vehicles: ['407'] },
  { name: 'תחנת עוספיה',    vehicles: ['468'] },
];

const SHEET_STATIONS = 'תחנות';
const SHEET_SETTINGS = 'הגדרות';
const SHEET_LOG = 'רישומים';
const TYPES = { daily: 'יומי', weekly: 'שבועי' };

/* ------------------------------------------------------------------ */
/* הקמה                                                                */
/* ------------------------------------------------------------------ */

function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss;
  const id = props.getProperty('SS_ID');
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('מעקב בדיקות רכבים – כבאות');
    props.setProperty('SS_ID', ss.getId());
  }
  ss.setSpreadsheetTimeZone(TZ);

  // לשונית תחנות: שם, קוד כניסה, רכבים
  let st = ss.getSheetByName(SHEET_STATIONS);
  if (!st) {
    st = ss.insertSheet(SHEET_STATIONS);
    st.getRange('A:D').setNumberFormat('@');
    const used = {};
    const rows = [['תחנה', 'קוד כניסה', 'רכבים (מופרדים בפסיק)', 'נגררים (מופרדים בפסיק)']];
    DEFAULT_STATIONS.forEach(function (s) {
      rows.push([s.name, newCode_(used, 6), s.vehicles.join(', '), '']);
    });
    st.getRange(1, 1, rows.length, 4).setValues(rows);
    st.getRange(1, 1, 1, 4).setFontWeight('bold');
    st.setFrozenRows(1);
    st.setRightToLeft(true);
    st.autoResizeColumns(1, 4);
  }

  // לשונית הגדרות
  let se = ss.getSheetByName(SHEET_SETTINGS);
  if (!se) {
    se = ss.insertSheet(SHEET_SETTINGS);
    se.getRange('A:B').setNumberFormat('@');
    se.getRange(1, 1, 3, 2).setValues([
      ['קוד מנהל', newCode_({}, 8)],
      ['מייל לתזכורות', Session.getEffectiveUser().getEmail()],
      ['שעת תזכורת יומית (0-23)', '20'],
    ]);
    se.getRange('A1:A3').setFontWeight('bold');
    se.setRightToLeft(true);
    se.autoResizeColumns(1, 2);
  }

  // לשונית רישומים
  let lg = ss.getSheetByName(SHEET_LOG);
  if (!lg) {
    lg = ss.insertSheet(SHEET_LOG);
    lg.getRange('A:G').setNumberFormat('@');
    lg.getRange(1, 1, 1, 7)
      .setValues([['חותמת זמן', 'תאריך', 'תחנה', 'רכב', 'סוג', 'שם הממלא', 'הערה']])
      .setFontWeight('bold');
    lg.setFrozenRows(1);
    lg.setRightToLeft(true);
  }

  // מחיקת הגיליון הריק שנוצר אוטומטית
  ['Sheet1', 'גיליון1'].forEach(function (n) {
    const sh = ss.getSheetByName(n);
    if (sh && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });

  Logger.log('✅ ההקמה הסתיימה. קישור לגיליון: ' + ss.getUrl());
  Logger.log('קודי התחנות נמצאים בלשונית "תחנות", קוד המנהל בלשונית "הגדרות".');
}

function newCode_(used, len) {
  let c;
  do {
    c = String(Math.floor(Math.random() * 9) + 1);
    while (c.length < len) c += Math.floor(Math.random() * 10);
  } while (used[c]);
  used[c] = true;
  return c;
}

/* ------------------------------------------------------------------ */
/* אתר                                                                 */
/* ------------------------------------------------------------------ */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('בדיקות רכבים – כבאות')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ------------------------------------------------------------------ */
/* פונקציות שהאתר קורא להן                                             */
/* ------------------------------------------------------------------ */

function apiLogin(code) {
  const a = auth_(code);
  if (a.role === 'admin') return { role: 'admin', dashboard: dashboard_(a.cfg) };
  return { role: 'station', status: stationStatus_(a.cfg, a.station) };
}

function apiStations() {
  return config_().stations.map(function (s) { return s.name; });
}

function apiDashboard(code) {
  const a = auth_(code);
  if (a.role !== 'admin') throw new Error('אין הרשאה');
  return dashboard_(a.cfg);
}

function apiStatus(code) {
  const a = auth_(code);
  if (a.role !== 'station') throw new Error('אין הרשאה');
  return stationStatus_(a.cfg, a.station);
}

function apiMark(code, vehicle, type, name) {
  const a = auth_(code);
  if (a.role !== 'station') throw new Error('רק תחנה יכולה לסמן');
  vehicle = String(vehicle || '').trim();
  if (a.station.vehicles.indexOf(vehicle) < 0) throw new Error('הרכב לא שייך לתחנה');
  const t = TYPES[type];
  if (!t) throw new Error('סוג טופס לא תקין');
  if (type === 'daily' && a.station.trailers.indexOf(vehicle) >= 0) throw new Error('לנגררים יש רק טיפול שבועי');
  name = safeText_(name).slice(0, 40);
  if (!name) throw new Error('יש להזין שם');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const now = new Date();
    a.cfg.ss.getSheetByName(SHEET_LOG).appendRow([
      Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm'),
      Utilities.formatDate(now, TZ, 'yyyy-MM-dd'),
      a.station.name, vehicle, t, name, '',
    ]);
  } finally {
    lock.releaseLock();
  }
  return stationStatus_(a.cfg, a.station);
}

function apiUndo(code, vehicle, type) {
  const a = auth_(code);
  if (a.role !== 'station') throw new Error('רק תחנה יכולה לבטל');
  vehicle = String(vehicle || '').trim();
  const t = TYPES[type];
  if (!t) throw new Error('סוג טופס לא תקין');
  const today = todayKey_();
  const from = type === 'daily' ? today : weekStart_(today);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const log = readLog_(a.cfg.ss, from);
    for (let i = log.length - 1; i >= 0; i--) {
      const e = log[i];
      if (e.station === a.station.name && e.vehicle === vehicle && e.type === t) {
        if (e.fileId) {
          try { DriveApp.getFileById(e.fileId).setTrashed(true); } catch (err) {}
        }
        a.cfg.ss.getSheetByName(SHEET_LOG).deleteRow(e.row);
        break;
      }
    }
  } finally {
    lock.releaseLock();
  }
  return stationStatus_(a.cfg, a.station);
}

/* ------------------------------------------------------------------ */
/* תזכורת יומית במייל                                                  */
/* ------------------------------------------------------------------ */

function installReminder() {
  ScriptApp.getProjectTriggers()
    .filter(function (t) { return t.getHandlerFunction() === 'sendReminder'; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
  const cfg = config_();
  ScriptApp.newTrigger('sendReminder')
    .timeBased().everyDays(1).atHour(cfg.settings.hour).inTimezone(TZ).create();
  Logger.log('✅ תזכורת יומית הוגדרה לשעה ' + cfg.settings.hour + ':00, למייל ' + cfg.settings.email);
}

function sendReminder() {
  const cfg = config_();
  const missingDaily = [];
  const missingWeekly = [];
  cfg.stations.forEach(function (s) {
    const st = stationStatus_(cfg, s);
    st.vehicles.forEach(function (v) {
      if (!v.daily && !v.trailer) missingDaily.push(s.name + ' – ' + unitLabel_(v.vehicle));
      if (!v.weekly) missingWeekly.push(s.name + ' – ' + unitLabel_(v.vehicle));
    });
  });
  if (!missingDaily.length || !cfg.settings.email) return;

  const body =
    'בדיקה יומית – טרם סומנה היום:\n' + missingDaily.map(function (x) { return '• ' + x; }).join('\n') +
    (missingWeekly.length
      ? '\n\nטיפול שבועי – טרם סומן השבוע:\n' + missingWeekly.map(function (x) { return '• ' + x; }).join('\n')
      : '');
  MailApp.sendEmail({
    to: cfg.settings.email,
    subject: 'בדיקות רכבים – חסרים ' + missingDaily.length + ' סימונים היום',
    body: body,
  });
}

/* ------------------------------------------------------------------ */
/* עזר                                                                 */
/* ------------------------------------------------------------------ */

// רשימה מופרדת בפסיקים (שם יכול להכיל רווח, למשל "חוף 84")
function splitList_(v) {
  return String(v == null ? '' : v).split(/[,،;\n]+/).map(function (x) { return x.trim(); }).filter(Boolean);
}

function unitLabel_(v) {
  return /^\d+$/.test(v) ? 'רכב ' + v : v;
}

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  if (!id) throw new Error('המערכת עוד לא הוקמה – יש להריץ setup');
  return SpreadsheetApp.openById(id);
}

function config_() {
  const ss = ss_();
  const stations = ss.getSheetByName(SHEET_STATIONS).getDataRange().getValues().slice(1)
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) {
      return {
        name: String(r[0]).trim(),
        code: String(r[1]).trim(),
        cars: splitList_(r[2]),
        trailers: splitList_(r[3]),
      };
    })
    .map(function (s) {
      s.vehicles = s.cars.concat(s.trailers);
      return s;
    });
  const seSheet = ss.getSheetByName(SHEET_SETTINGS);
  const se = seSheet.getDataRange().getValues();
  const hour = Number(se[2] && se[2][1]);
  let start = se[3] ? dateCell_(se[3][1]) : '';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(start)) {
    start = todayKey_();
    seSheet.getRange(4, 1, 1, 2).setNumberFormat('@')
      .setValues([['תאריך התחלה (yyyy-MM-dd)', start]]);
    seSheet.getRange(4, 1).setFontWeight('bold');
  }
  return {
    ss: ss,
    stations: stations,
    settings: {
      adminCode: String(se[0][1]).trim(),
      email: String((se[1] && se[1][1]) || '').trim(),
      hour: hour >= 0 && hour <= 23 ? Math.floor(hour) : 20,
      start: start,
    },
  };
}

function auth_(code) {
  code = String(code || '').trim();
  if (!code) throw new Error('יש להזין קוד');
  const cfg = config_();
  if (code === cfg.settings.adminCode) return { cfg: cfg, role: 'admin' };
  // כניסת תחנה: לפי שם התחנה (בחירה מהתפריט) או לפי הקוד הישן
  const station = cfg.stations.find(function (s) { return s.name === code || s.code === code; });
  if (!station) throw new Error('קוד שגוי');
  return { cfg: cfg, role: 'station', station: station };
}

function safeText_(s) {
  s = String(s || '').trim();
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function todayKey_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function addDays_(key, n) {
  const d = new Date(key + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd');
}

// שבוע מתחיל ביום ראשון
function weekStart_(key) {
  return addDays_(key, -new Date(key + 'T12:00:00Z').getUTCDay());
}

function dateCell_(v) {
  return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v).trim();
}

function tsCell_(v) {
  return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm') : String(v).trim();
}

function readLog_(ss, sinceKey) {
  const sh = ss.getSheetByName(SHEET_LOG);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const n = Math.min(last - 1, 5000);
  const startRow = last - n + 1;
  const vals = sh.getRange(startRow, 1, n, Math.min(9, sh.getMaxColumns())).getValues();
  const out = [];
  vals.forEach(function (r, i) {
    const date = dateCell_(r[1]);
    if (sinceKey && date < sinceKey) return;
    out.push({
      row: startRow + i,
      ts: tsCell_(r[0]),
      date: date,
      station: String(r[2]).trim(),
      vehicle: String(r[3]).trim(),
      type: String(r[4]).trim(),
      name: String(r[5]).replace(/^'/, ''),
      notes: String(r[6] || '').replace(/^'/, ''),
      faults: String(r[6] || '').trim() ? String(r[6]).split(' | ').length : 0,
      fileId: String(r[7] || '').trim(),
      downloaded: String(r[8] || '').trim(),
    });
  });
  return out;
}

function brief_(e) {
  return e ? { date: e.date, time: e.ts.slice(11, 16), name: e.name, faults: e.faults || 0, notes: e.notes || '' } : null;
}

function stationStatus_(cfg, station) {
  const today = todayKey_();
  const ws = weekStart_(today);
  const log = readLog_(cfg.ss, ws).filter(function (e) { return e.station === station.name; });
  const lastOf = function (fn) {
    for (let i = log.length - 1; i >= 0; i--) if (fn(log[i])) return brief_(log[i]);
    return null;
  };
  return {
    station: station.name,
    today: today,
    weekStart: ws,
    vehicles: station.vehicles.map(function (v) {
      return {
        vehicle: v,
        trailer: station.trailers.indexOf(v) >= 0,
        daily: lastOf(function (e) { return e.vehicle === v && e.type === TYPES.daily && e.date === today; }),
        weekly: lastOf(function (e) { return e.vehicle === v && e.type === TYPES.weekly; }),
      };
    }),
  };
}

function dashboard_(cfg) {
  const today = todayKey_();
  const days = [];
  for (let i = 0; i < 7; i++) days.push(addDays_(today, -i)); // היום ראשון
  const ws = weekStart_(today);
  const prevWs = addDays_(ws, -7);
  const since = days[6] < prevWs ? days[6] : prevWs;
  const log = readLog_(cfg.ss, since);

  const daily = {};
  log.forEach(function (e) {
    if (e.type === TYPES.daily) daily[e.station + '|' + e.vehicle + '|' + e.date] = e;
  });
  const weekly = function (s, v, from, to) {
    let found = null;
    log.forEach(function (e) {
      if (e.station === s && e.vehicle === v && e.type === TYPES.weekly && e.date >= from && e.date <= to) found = e;
    });
    return brief_(found);
  };

  return {
    today: today,
    days: days,
    start: cfg.settings.start,
    prevWeekEnd: addDays_(ws, -1),
    stations: cfg.stations.map(function (s) {
      return {
        name: s.name,
        vehicles: s.vehicles.map(function (v) {
          return {
            vehicle: v,
            trailer: s.trailers.indexOf(v) >= 0,
            days: days.map(function (d) { return brief_(daily[s.name + '|' + v + '|' + d]); }),
            weekThis: weekly(s.name, v, ws, today),
            weekPrev: weekly(s.name, v, prevWs, addDays_(ws, -1)),
          };
        }),
      };
    }),
  };
}
