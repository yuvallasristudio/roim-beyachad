/**
 * @OnlyCurrentDoc  – the script may only access this one spreadsheet
 */

/**
 * רואים ביחד – ניהול מלאי בגוגל שיטס
 * ------------------------------------
 * מקבל את הטפסים מהאתר (doPost), שומר אותם בגיליונות, ושולח התראה במייל.
 * הוראות התקנה: apps-script/SETUP.md
 */

const CFG = {
  NOTIFY_EMAIL: true,            // לשלוח מייל על כל טופס חדש לבעלי הגיליון
  EXPIRY_WARN_DAYS: 60,          // התראה על עדשות / נוזלים שתוקפם קרוב
};

const SHEETS = {
  donations: 'תרומות',
  inventory: 'מלאי',
  requests: 'בקשות',
  volunteers: 'מתנדבים',
  dash: 'לוח בקרה',
  match: 'חיפוש התאמה',
};

const INV_HEADERS = [
  'מזהה', 'תאריך קליטה', 'מזהה תרומה', 'תורם', 'טלפון', 'עיר', 'סוג פריט', 'תיאור',
  'ימין ספרה', 'ימין צילינדר', 'ימין ציר', 'ימין תוספת',
  'שמאל ספרה', 'שמאל צילינדר', 'שמאל ציר', 'שמאל תוספת',
  'PD', 'BC ימין', 'BC שמאל', 'DIA ימין', 'DIA שמאל',
  'כמות', 'תוקף', 'מצב', 'פרטים נוספים', 'סטטוס', 'מיקום אחסון', 'הותאם לבקשה', 'הערות',
];
const DON_HEADERS = ['מזהה תרומה', 'תאריך', 'שם', 'טלפון', 'אימייל', 'עיר', 'דרך יצירת קשר', 'אופן מסירה', 'מספר פריטים', 'הערות התורם', 'סטטוס', 'הערות פנימיות'];
const REQ_HEADERS = ['מזהה בקשה', 'תאריך', 'שם', 'טלפון', 'עיר', 'עבור', 'סוג', 'מרשם', 'הערות', 'סטטוס', 'פריט שהותאם', 'הערות פנימיות'];

const INV_STATUS = ['ממתין לאיסוף', 'התקבל – לבדיקה', 'במלאי', 'שמור לבקשה', 'נמסר', 'לא תקין'];
const DON_STATUS = ['חדש', 'תואם איסוף', 'התקבל', 'בוטל'];
const REQ_STATUS = ['חדש', 'בבדיקה', 'נמצאה התאמה', 'נמסר', 'אין התאמה כרגע'];
const VOL_HEADERS = ['מזהה מתנדב', 'תאריך', 'שם', 'טלפון', 'אימייל', 'עיר / אזור', 'תחומי עזרה', 'רכב', 'זמינות', 'מקצוע / רישיון', 'הערות', 'סטטוס', 'הערות פנימיות'];
const VOL_STATUS = ['חדש', 'שוחחנו', 'פעיל', 'לא פעיל'];
const ITEM_TYPES = ['משקפי ראייה (כולל שמש עם מרשם)', 'משקפי קריאה', 'עדשות מגע', 'מסגרת בלבד', 'נוזל לעדשות / אביזרים', 'אחר'];

// תוויות השדות באתר → עמודות בגיליון המלאי
const LABEL_MAP = {
  'ימין SPH': 'ימין ספרה', 'ימין PWR': 'ימין ספרה', 'ימין CYL': 'ימין צילינדר',
  'ימין AXIS': 'ימין ציר', 'ימין AX': 'ימין ציר', 'ימין ADD': 'ימין תוספת',
  'שמאל SPH': 'שמאל ספרה', 'שמאל PWR': 'שמאל ספרה', 'שמאל CYL': 'שמאל צילינדר',
  'שמאל AXIS': 'שמאל ציר', 'שמאל AX': 'שמאל ציר', 'שמאל ADD': 'שמאל תוספת',
  'PD': 'PD', 'ימין BC': 'BC ימין', 'שמאל BC': 'BC שמאל', 'ימין DIA': 'DIA ימין', 'שמאל DIA': 'DIA שמאל',
  'כמות': 'כמות', 'מספר קופסאות': 'כמות', 'תוקף': 'תוקף', 'מצב': 'מצב',
};
const DESC_LABELS = ['סוג משקפיים', 'תדירות החלפה', 'סוג עדשה', 'מותג ודגם', 'תיאור'];
const NUMERIC_COLS = ['ימין ספרה', 'ימין צילינדר', 'ימין ציר', 'ימין תוספת', 'שמאל ספרה', 'שמאל צילינדר', 'שמאל ציר', 'שמאל תוספת',
  'PD', 'BC ימין', 'BC שמאל', 'DIA ימין', 'DIA שמאל', 'כמות'];

// ===================== web endpoint =====================

function doGet() {
  return ContentService.createTextOutput('רואים ביחד – השרת פועל ✓');
}

// ===================== security limits =====================
const LIMITS = {
  MAX_BODY_CHARS: 20000,   // reject anything bigger before parsing
  MAX_ITEMS: 20,           // items per donation
  MAX_ITEM_FIELDS: 40,     // fields per item
  PER_HOUR: 30,            // total submissions per hour (all forms) – flood protection
  MAIL_PER_DAY: 80,        // stop alert emails after this (Gmail quota is 100/day)
  MIN_FILL_MS: 3000,       // a human needs at least ~3s to fill a form
  DUP_WINDOW_SEC: 120,     // identical re-submits within 2 minutes are ignored
};

// allowed values – must match the <option>/<input value> texts in index.html
const CONTACT_PREFS = ['וואטסאפ', 'שיחת טלפון', 'אימייל'];
const DELIVERY_PREFS = ['איסוף ממני', 'אמסור בנקודה מוסכמת', 'אשלח בדואר', 'נתאם בהמשך'];
const REQ_FOR = ['עבורי', 'עבור מישהו שאני מכיר/ה'];
const REQ_TYPES = ['משקפי ראייה לרחוק', 'משקפי קריאה', 'מולטיפוקל', 'עדשות מגע', 'לא בטוח/ה'];
const VOL_AREAS = ['איסוף ציוד מתורמים', 'מסירת ציוד למקבלים', 'אחסון ציוד אצלי', 'נקודת איסוף בעסק / חנות',
  'מיון וקטלוג ציוד', 'הפצה ברשתות ופרסום', 'בדיקת ציוד – אופטומטריסט/אופטיקאי', 'אחר'];
const VOL_CAR = ['כן', 'לא', 'לפעמים'];
const VOL_AVAIL = ['לפי הצורך, מדי פעם', 'פעם בחודש', 'כמה פעמים בחודש', 'כל שבוע'];

// every field an item may carry, with its rule
const num_ = (min, max) => ({ kind: 'num', min: min, max: max });
const txt_ = (max) => ({ kind: 'text', max: max });
const ITEM_FIELDS = {
  'סוג משקפיים': txt_(60), 'מספרים ידועים': txt_(60), 'סגנון': txt_(30), 'מצב': txt_(30),
  'מידת מסגרת': txt_(30), 'צבע / חומר': txt_(60), 'תדירות החלפה': txt_(30), 'סוג עדשה': txt_(40),
  'מותג ודגם': txt_(80), 'תיאור': txt_(300), 'אריזה סגורה': txt_(5),
  'ימין SPH': num_(-25, 25), 'שמאל SPH': num_(-25, 25), 'ימין PWR': num_(-25, 25), 'שמאל PWR': num_(-25, 25),
  'ימין CYL': num_(-10, 10), 'שמאל CYL': num_(-10, 10),
  'ימין AXIS': num_(0, 180), 'שמאל AXIS': num_(0, 180), 'ימין AX': num_(0, 180), 'שמאל AX': num_(0, 180),
  'ימין ADD': num_(0, 5), 'שמאל ADD': num_(0, 5), 'חוזק': num_(0, 8),
  'PD': num_(30, 90), 'ימין BC': num_(6, 11), 'שמאל BC': num_(6, 11), 'ימין DIA': num_(10, 17), 'שמאל DIA': num_(10, 17),
  'כמות': num_(1, 100), 'מספר קופסאות': num_(1, 100), 'עדשות בקופסה': num_(1, 200), 'גיל (שנים)': num_(0, 60),
  'תוקף': { kind: 'month' },
};


function doPost(e) {
  const raw = (e && e.postData && e.postData.contents) || '';
  if (raw.length > LIMITS.MAX_BODY_CHARS) return json_({ ok: false, error: 'too_large' });

  let input;
  try { input = JSON.parse(raw); } catch (err) { return json_({ ok: false, error: 'bad_request' }); }
  if (!input || typeof input !== 'object' || Array.isArray(input)) return json_({ ok: false, error: 'bad_request' });

  // bots: honeypot filled, or submitted faster than a human could – pretend success, store nothing
  if (input.honey) return json_({ ok: true });
  if (typeof input.elapsed === 'number' && input.elapsed < LIMITS.MIN_FILL_MS) return json_({ ok: true });

  let data;
  try {
    data = validate_(input);
  } catch (err) {
    if (err && err.field !== undefined) return json_({ ok: false, error: 'invalid', field: err.field });
    return json_({ ok: false, error: 'bad_request' });
  }

  const lock = LockService.getScriptLock();
  let id;
  try {
    lock.waitLock(20000);
    if (!allowRate_()) return json_({ ok: false, error: 'busy' });
    if (isDuplicate_(data)) return json_({ ok: true });
    id = data.form === 'request' ? saveRequest_(data)
      : data.form === 'volunteer' ? saveVolunteer_(data)
      : saveDonation_(data);
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'server' });   // never leak internals to the caller
  } finally {
    lock.releaseLock();
  }
  try { if (CFG.NOTIFY_EMAIL && allowMail_()) notify_(data, id); } catch (err) { console.error('notify failed', err); }
  return json_({ ok: true, id: id });
}

// ===================== validation =====================

function invalid_(field) { const e = new Error('invalid'); e.field = field; return e; }

/** Strip control / invisible / bidi-override characters, normalise, enforce length. */
function text_(v, max, field, opts) {
  opts = opts || {};
  if (v === undefined || v === null) v = '';
  if (typeof v !== 'string' && typeof v !== 'number') throw invalid_(field);
  let s = String(v).normalize('NFC')
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F-\u009F​-‏‪-‮⁠-⁩﻿]/g, '')
    .replace(/\r\n?/g, '\n');
  s = opts.multiline ? s.replace(/\n{3,}/g, '\n\n') : s.replace(/\s*\n\s*/g, ' ');
  s = s.replace(/[ \t]{2,}/g, ' ').trim();
  if (s.length > max) throw invalid_(field);
  if (opts.required && !s) throw invalid_(field);
  return s;
}

function enum_(v, list, field, required) {
  const s = text_(v, 100, field, { required: required });
  if (s && list.indexOf(s) < 0) throw invalid_(field);
  return s;
}

function phone_(v, field) {
  const s = text_(v, 20, field, { required: true });
  const digits = s.replace(/\D/g, '');
  if (!/^[0-9+\-\s().]+$/.test(s) || digits.length < 9 || digits.length > 15) throw invalid_(field);
  return s;
}

function email_(v, field) {
  const s = text_(v, 100, field);
  if (s && !/^[^\s@<>()",;:]+@[^\s@<>()",;:]+\.[A-Za-z]{2,}$/.test(s)) throw invalid_(field);
  return s;
}

function consent_(v) {
  if (v !== 'כן') throw invalid_('הסכמה');
  return 'כן';
}

function number_(v, rule, field) {
  const s = text_(v, 12, field).replace('−', '-').replace(/^\+/, '');
  if (!s) return '';
  if (!/^-?\d{1,3}(\.\d{1,2})?$/.test(s)) throw invalid_(field);
  const n = parseFloat(s);
  if (n < rule.min || n > rule.max) throw invalid_(field);
  return String(n);
}

function month_(v, field) {
  const s = text_(v, 7, field);
  if (!s) return '';
  const m = /^(\d{4})-(\d{2})$/.exec(s);
  if (!m || Number(m[2]) < 1 || Number(m[2]) > 12 || Number(m[1]) < 2000 || Number(m[1]) > 2100) throw invalid_(field);
  return s;
}

/** Whitelist-validate a submission. Unknown fields are dropped; bad values reject the whole submission. */
function validate_(input) {
  const form = input.form;
  if (form === 'donation') {
    const d = input.donor && typeof input.donor === 'object' ? input.donor : {};
    const donor = {
      'שם': text_(d['שם'], 80, 'שם', { required: true }),
      'טלפון': phone_(d['טלפון'], 'טלפון'),
      'אימייל': email_(d['אימייל'], 'אימייל'),
      'עיר': text_(d['עיר'], 60, 'עיר', { required: true }),
      'דרך יצירת קשר': enum_(d['דרך יצירת קשר'], CONTACT_PREFS, 'דרך יצירת קשר'),
      'אופן מסירה': enum_(d['אופן מסירה'], DELIVERY_PREFS, 'אופן מסירה'),
      'הערות': text_(d['הערות'], 1000, 'הערות', { multiline: true }),
      'הסכמה': consent_(d['הסכמה']),
    };
    const rawItems = Array.isArray(input.items) ? input.items : [];
    if (rawItems.length < 1 || rawItems.length > LIMITS.MAX_ITEMS) throw invalid_('פריטים');
    const items = rawItems.map((it, i) => {
      if (!it || typeof it !== 'object') throw invalid_(`פריט ${i + 1}`);
      const type = enum_(it.type, ITEM_TYPES, `פריט ${i + 1} · סוג`, true);
      const rawFields = Array.isArray(it.fields) ? it.fields : [];
      if (rawFields.length > LIMITS.MAX_ITEM_FIELDS) throw invalid_(`פריט ${i + 1}`);
      const seen = {};
      const fields = [];
      rawFields.forEach((pair) => {
        if (!Array.isArray(pair) || pair.length !== 2) throw invalid_(`פריט ${i + 1}`);
        const label = typeof pair[0] === 'string' ? pair[0] : '';
        const rule = ITEM_FIELDS.hasOwnProperty(label) ? ITEM_FIELDS[label] : null;
        if (!rule || seen[label]) return;                      // unknown or repeated field → ignore
        seen[label] = true;
        const where = `פריט ${i + 1} · ${label}`;
        const value = rule.kind === 'num' ? number_(pair[1], rule, where)
          : rule.kind === 'month' ? month_(pair[1], where)
          : text_(pair[1], rule.max, where);
        if (value !== '') fields.push([label, value]);
      });
      return { type: type, fields: fields };
    });
    return { form: form, donor: donor, items: items };
  }

  if (form === 'request') {
    const f = input.fields && typeof input.fields === 'object' ? input.fields : {};
    return { form: form, fields: {
      'שם': text_(f['שם'], 80, 'שם', { required: true }),
      'טלפון': phone_(f['טלפון'], 'טלפון'),
      'עיר': text_(f['עיר'], 60, 'עיר'),
      'עבור': enum_(f['עבור'], REQ_FOR, 'עבור'),
      'סוג': enum_(f['סוג'], REQ_TYPES, 'סוג'),
      'מרשם': text_(f['מרשם'], 300, 'מרשם', { multiline: true }),
      'הערות': text_(f['הערות'], 1000, 'הערות', { multiline: true }),
      'הסכמה': consent_(f['הסכמה']),
    } };
  }

  if (form === 'volunteer') {
    const f = input.fields && typeof input.fields === 'object' ? input.fields : {};
    const areasRaw = text_(f['תחומי עזרה'], 400, 'תחומי עזרה', { required: true });
    const areas = areasRaw.split(/\s*,\s*/).filter(Boolean);
    if (!areas.length || areas.some((a) => VOL_AREAS.indexOf(a) < 0)) throw invalid_('תחומי עזרה');
    return { form: form, fields: {
      'שם': text_(f['שם'], 80, 'שם', { required: true }),
      'טלפון': phone_(f['טלפון'], 'טלפון'),
      'אימייל': email_(f['אימייל'], 'אימייל'),
      'עיר / אזור': text_(f['עיר / אזור'], 80, 'עיר / אזור', { required: true }),
      'תחומי עזרה': areas.join(', '),
      'רכב': enum_(f['רכב'], VOL_CAR, 'רכב'),
      'זמינות': enum_(f['זמינות'], VOL_AVAIL, 'זמינות'),
      'מקצוע / רישיון': text_(f['מקצוע / רישיון'], 100, 'מקצוע / רישיון'),
      'הערות': text_(f['הערות'], 1000, 'הערות', { multiline: true }),
      'הסכמה': consent_(f['הסכמה']),
    } };
  }

  throw new Error('unknown form');
}

// ===================== abuse protection =====================

function allowRate_() {
  const cache = CacheService.getScriptCache();
  const key = 'rate_' + Math.floor(Date.now() / 3600000);
  const n = Number(cache.get(key) || 0) + 1;
  cache.put(key, String(n), 3700);
  return n <= LIMITS.PER_HOUR;
}

function isDuplicate_(data) {
  const who = data.form === 'donation' ? data.donor : data.fields;
  const fingerprint = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,
    JSON.stringify([data.form, who['שם'], who['טלפון'], data.items || null]), Utilities.Charset.UTF_8)
    .map((b) => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
  const cache = CacheService.getScriptCache();
  if (cache.get('dup_' + fingerprint)) return true;
  cache.put('dup_' + fingerprint, '1', LIMITS.DUP_WINDOW_SEC);
  return false;
}

function allowMail_() {
  const props = PropertiesService.getScriptProperties();
  const key = 'mail_' + Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd');
  const n = Number(props.getProperty(key) || 0) + 1;
  props.setProperty(key, String(n));
  return n <= LIMITS.MAIL_PER_DAY && MailApp.getRemainingDailyQuota() > 5;
}

/** Text that a spreadsheet would treat as a formula is stored as plain text. */
function guard_(v) {
  return typeof v === 'string' && /^[=+\-@\t\r]/.test(v) ? "'" + v : v;
}
function guardRow_(row) { return row.map(guard_); }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ===================== saving =====================

function saveDonation_(data) {
  const d = data.donor || {};
  const items = Array.isArray(data.items) ? data.items : [];
  const id = nextId_('T');
  const now = new Date();

  sheet_(SHEETS.donations).appendRow(guardRow_([
    id, now, d['שם'] || '', d['טלפון'] || '', d['אימייל'] || '', d['עיר'] || '',
    d['דרך יצירת קשר'] || '', d['אופן מסירה'] || '', items.length, d['הערות'] || '', 'חדש', '',
  ]));

  if (items.length) {
    const rows = items.map((item, i) => guardRow_(buildInventoryRow_(item, `${id}-${i + 1}`, id, now, d)));
    const inv = sheet_(SHEETS.inventory);
    inv.getRange(inv.getLastRow() + 1, 1, rows.length, INV_HEADERS.length).setValues(rows);
  }
  return id;
}

function buildInventoryRow_(item, itemId, donationId, now, donor) {
  const row = {
    'מזהה': itemId, 'תאריך קליטה': now, 'מזהה תרומה': donationId,
    'תורם': donor['שם'] || '', 'טלפון': donor['טלפון'] || '', 'עיר': donor['עיר'] || '',
    'סוג פריט': item.type || '', 'סטטוס': 'ממתין לאיסוף',
  };
  const desc = [], extra = [];
  (item.fields || []).forEach(([label, value]) => {
    if (value === '' || value == null) return;
    if (label === 'חוזק') {            // משקפי קריאה: אותו חוזק בשתי העיניים
      row['ימין ספרה'] = row['שמאל ספרה'] = toNumber_(value);
    } else if (LABEL_MAP[label]) {
      const col = LABEL_MAP[label];
      if (col === 'תוקף') row[col] = toMonthEnd_(value);
      else row[col] = NUMERIC_COLS.indexOf(col) >= 0 ? toNumber_(value) : value;
    } else if (DESC_LABELS.indexOf(label) >= 0) {
      desc.push(value);
    } else {
      extra.push(`${label}: ${value}`);
    }
  });
  row['תיאור'] = desc.join(' · ');
  row['פרטים נוספים'] = extra.join(' | ');
  return INV_HEADERS.map((h) => (row[h] === undefined ? '' : row[h]));
}

function saveRequest_(data) {
  const f = data.fields || {};
  const id = nextId_('B');
  sheet_(SHEETS.requests).appendRow(guardRow_([
    id, new Date(), f['שם'] || '', f['טלפון'] || '', f['עיר'] || '', f['עבור'] || '',
    f['סוג'] || '', f['מרשם'] || '', f['הערות'] || '', 'חדש', '', '',
  ]));
  return id;
}

function saveVolunteer_(data) {
  const f = data.fields || {};
  const id = nextId_('V');
  sheet_(SHEETS.volunteers).appendRow(guardRow_([
    id, new Date(), f['שם'] || '', f['טלפון'] || '', f['אימייל'] || '', f['עיר / אזור'] || '',
    f['תחומי עזרה'] || '', f['רכב'] || '', f['זמינות'] || '', f['מקצוע / רישיון'] || '', f['הערות'] || '', 'חדש', '',
  ]));
  return id;
}

function toNumber_(v) {
  const s = String(v).replace(/^'/, '').replace('−', '-').replace('+', '').trim();
  return /^-?\d+(\.\d+)?$/.test(s) ? parseFloat(s) : v;
}

function toMonthEnd_(v) {            // "2027-05" → 31/05/2027
  const m = /^(\d{4})-(\d{2})/.exec(String(v));
  return m ? new Date(Number(m[1]), Number(m[2]), 0) : v;
}

function nextId_(prefix) {
  const props = PropertiesService.getScriptProperties();
  const n = Number(props.getProperty('seq_' + prefix) || 0) + 1;
  props.setProperty('seq_' + prefix, String(n));
  return prefix + String(n).padStart(4, '0');
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error(`הגיליון "${name}" לא נמצא. הריצו setup()`);
  return sh;
}

// ===================== email =====================

function notify_(data, id) {
  const ss = SpreadsheetApp.getActive();
  const to = Session.getEffectiveUser().getEmail();
  const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const table = (obj) => '<table style="border-collapse:collapse" dir="rtl">' +
    Object.keys(obj).filter((k) => obj[k]).map((k) =>
      `<tr><td style="padding:4px 10px;background:#f3f6f8;font-weight:bold">${esc(k)}</td><td style="padding:4px 10px">${esc(obj[k])}</td></tr>`).join('') +
    '</table>';

  let subject, html, replyTo;
  if (data.form === 'request') {
    const f = data.fields || {};
    subject = `👓 בקשת משקפיים חדשה ${id} – ${f['שם'] || ''}`;
    html = table(f);
  } else if (data.form === 'volunteer') {
    const f = data.fields || {};
    replyTo = f['אימייל'];
    subject = `🙋 מתנדב/ת חדש/ה ${id} – ${f['שם'] || ''} (${f['עיר / אזור'] || ''})`;
    html = table(f);
  } else {
    const d = data.donor || {};
    replyTo = d['אימייל'];
    subject = `💙 תרומה חדשה ${id} – ${d['שם'] || ''} (${d['עיר'] || ''})`;
    html = table(d) + (data.items || []).map((it, i) => {
      const o = { 'סוג': it.type };
      (it.fields || []).forEach(([k, v]) => { o[k] = v; });
      return `<h3 style="margin:18px 0 6px">פריט ${i + 1}</h3>` + table(o);
    }).join('');
  }
  html = `<div dir="rtl" style="font-family:Arial,sans-serif">${html}<p><a href="${ss.getUrl()}">פתיחת גיליון הניהול</a></p></div>`;
  const msg = { to: to, subject: subject, htmlBody: html, name: 'רואים ביחד' };
  if (replyTo && /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(replyTo)) msg.replyTo = replyTo;
  MailApp.sendEmail(msg);
}

// ===================== menu =====================

function onOpen() {
  SpreadsheetApp.getUi().createMenu('רואים ביחד')
    .addItem('הגדרה ראשונית / תיקון עיצוב', 'setup')
    .addItem('מתן מזהה לפריטים שהוזנו ידנית', 'fillMissingIds')
    .addToUi();
}

/** פריט שהוזן ידנית במלאי בלי מזהה יקבל מזהה M0001, M0002… */
function fillMissingIds() {
  const sh = sheet_(SHEETS.inventory);
  const last = sh.getLastRow();
  if (last < 2) return;
  const all = sh.getRange(2, 1, last - 1, INV_HEADERS.length).getValues();
  const idRange = sh.getRange(2, 1, last - 1, 2);
  const ids = idRange.getValues();
  let changed = 0;
  all.forEach((r, i) => {
    const hasContent = r.slice(2).some((v) => v !== '');
    if (!r[0] && hasContent) {
      ids[i][0] = nextId_('M');
      if (!ids[i][1]) ids[i][1] = new Date();
      changed++;
    }
  });
  if (changed) idRange.setValues(ids);
  SpreadsheetApp.getActive().toast(`נוספו ${changed} מזהים`);
}

// ===================== setup =====================

function setup() {
  const ss = SpreadsheetApp.getActive();
  const inv = prepSheet_(ss, SHEETS.inventory, INV_HEADERS, '#1F8A8A');
  const don = prepSheet_(ss, SHEETS.donations, DON_HEADERS, '#F2994A');
  const req = prepSheet_(ss, SHEETS.requests, REQ_HEADERS, '#3E7CB1');

  const col = (h) => INV_HEADERS.indexOf(h) + 1;
  const L = (h) => colLetter_(col(h));

  // number formats
  ['ימין ספרה', 'ימין צילינדר', 'ימין תוספת', 'שמאל ספרה', 'שמאל צילינדר', 'שמאל תוספת']
    .forEach((h) => inv.getRange(2, col(h), inv.getMaxRows() - 1).setNumberFormat('+0.00;-0.00;0.00'));
  inv.getRange(2, col('תאריך קליטה'), inv.getMaxRows() - 1).setNumberFormat('dd/mm/yyyy');
  inv.getRange(2, col('תוקף'), inv.getMaxRows() - 1).setNumberFormat('mm/yyyy');
  inv.getRange(2, col('טלפון'), inv.getMaxRows() - 1).setNumberFormat('@');
  don.getRange(2, 2, don.getMaxRows() - 1).setNumberFormat('dd/mm/yyyy HH:mm');
  don.getRange(2, 4, don.getMaxRows() - 1).setNumberFormat('@');
  req.getRange(2, 2, req.getMaxRows() - 1).setNumberFormat('dd/mm/yyyy HH:mm');
  req.getRange(2, 4, req.getMaxRows() - 1).setNumberFormat('@');

  // dropdowns
  setList_(inv, col('סטטוס'), INV_STATUS);
  setList_(inv, col('סוג פריט'), ITEM_TYPES);
  setList_(don, DON_HEADERS.indexOf('סטטוס') + 1, DON_STATUS);
  setList_(req, REQ_HEADERS.indexOf('סטטוס') + 1, REQ_STATUS);

  const vol = prepSheet_(ss, SHEETS.volunteers, VOL_HEADERS, '#7B5EA7');
  vol.getRange(2, 2, vol.getMaxRows() - 1).setNumberFormat('dd/mm/yyyy HH:mm');
  vol.getRange(2, 4, vol.getMaxRows() - 1).setNumberFormat('@');
  setList_(vol, VOL_HEADERS.indexOf('סטטוס') + 1, VOL_STATUS);

  // colour rows by status
  const S = L('סטטוס');
  const invRange = inv.getRange(2, 1, inv.getMaxRows() - 1, INV_HEADERS.length);
  const rules = [
    ['במלאי', '#E3F4E8'], ['ממתין לאיסוף', '#FFF6D6'], ['התקבל – לבדיקה', '#FDEBD9'],
    ['שמור לבקשה', '#E1ECF7'], ['נמסר', '#EEEEEE'], ['לא תקין', '#FBE3E3'],
  ].map(([status, color]) => SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=$${S}2="${status}"`).setBackground(color).setRanges([invRange]).build());
  const W = L('תוקף');
  rules.unshift(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=AND($${W}2<>"",$${W}2<=TODAY()+${CFG.EXPIRY_WARN_DAYS})`)
    .setFontColor('#C62828').setBold(true).setRanges([inv.getRange(2, col('תוקף'), inv.getMaxRows() - 1)]).build());
  inv.setConditionalFormatRules(rules);

  buildDashboard_(ss, L);
  buildMatch_(ss, L);

  // remove the empty default sheet
  ['Sheet1', 'גיליון1', 'גיליון 1'].forEach((n) => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });
  ss.setActiveSheet(ss.getSheetByName(SHEETS.dash));
  ss.toast('הגיליון מוכן ✓');
}

function prepSheet_(ss, name, headers, color) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.setRightToLeft(true);
  sh.getRange(1, 1, 1, headers.length).setValues([headers])
    .setFontWeight('bold').setFontColor('#FFFFFF').setBackground(color).setWrap(true).setVerticalAlignment('middle');
  sh.setFrozenRows(1);
  sh.setFrozenColumns(1);
  sh.setRowHeight(1, 36);
  sh.autoResizeColumns(1, headers.length);
  return sh;
}

function setList_(sh, column, list) {
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build();
  sh.getRange(2, column, sh.getMaxRows() - 1).setDataValidation(rule);
}

function colLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function buildDashboard_(ss, L) {
  const sh = ss.getSheetByName(SHEETS.dash) || ss.insertSheet(SHEETS.dash, 0);
  sh.clear();
  sh.setRightToLeft(true);
  const inv = `'${SHEETS.inventory}'!`, don = `'${SHEETS.donations}'!`, req = `'${SHEETS.requests}'!`, vol = `'${SHEETS.volunteers}'!`;
  const vs = colLetter_(VOL_HEADERS.indexOf('סטטוס') + 1), volSt = `${vol}${vs}:${vs}`;
  const st = `${inv}${L('סטטוס')}:${L('סטטוס')}`, qty = `${inv}${L('כמות')}:${L('כמות')}`;
  const type = `${inv}${L('סוג פריט')}:${L('סוג פריט')}`, exp = `${inv}${L('תוקף')}:${L('תוקף')}`;

  const rows = [['לוח בקרה – רואים ביחד', '', ''], ['', '', ''],
    ['תמונת מצב', '', ''],
    ['פריטים שנמסרו למי שצריך 💙', `=SUMIF(${st},"נמסר",${qty})`, ''],
    ['תרומות שממתינות לטיפול', `=COUNTIF(${don}K:K,"חדש")+COUNTIF(${don}K:K,"תואם איסוף")`, ''],
    ['בקשות פתוחות', `=COUNTIF(${req}J:J,"חדש")+COUNTIF(${req}J:J,"בבדיקה")`, ''],
    [`פריטים במלאי שתוקפם פג בתוך ${CFG.EXPIRY_WARN_DAYS} יום`, `=COUNTIFS(${st},"במלאי",${exp},"<="&(TODAY()+${CFG.EXPIRY_WARN_DAYS}),${exp},"<>")`, ''],
    ['מתנדבים חדשים שממתינים לשיחה', `=COUNTIF(${volSt},"חדש")`, ''],
    ['מתנדבים פעילים', `=COUNTIF(${volSt},"פעיל")`, '']];
  const summaryCount = rows.length - 3;
  const headerRows = [3];
  rows.push(['', '', '']);
  headerRows.push(rows.length + 1);
  rows.push(['מלאי לפי סטטוס', 'שורות', 'יחידות']);
  INV_STATUS.forEach((s) => rows.push([s, `=COUNTIF(${st},"${s}")`, `=SUMIF(${st},"${s}",${qty})`]));
  rows.push(['', '', '']);
  headerRows.push(rows.length + 1);
  rows.push(['במלאי עכשיו, לפי סוג', 'שורות', 'יחידות']);
  ITEM_TYPES.forEach((t) => rows.push([t, `=COUNTIFS(${type},"${t}",${st},"במלאי")`, `=SUMIFS(${qty},${type},"${t}",${st},"במלאי")`]));

  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  sh.getRange('A1').setFontSize(18).setFontWeight('bold').setFontColor('#1F8A8A');
  headerRows.forEach((r) => sh.getRange(r, 1, 1, 3).setFontWeight('bold').setBackground('#FFF8EE'));
  sh.getRange(4, 2, summaryCount, 1).setFontWeight('bold').setFontSize(14);
  sh.setColumnWidth(1, 300); sh.setColumnWidth(2, 90); sh.setColumnWidth(3, 90);
}

function buildMatch_(ss, L) {
  const sh = ss.getSheetByName(SHEETS.match) || ss.insertSheet(SHEETS.match, 1);
  sh.clear();
  sh.setRightToLeft(true);
  const inv = `'${SHEETS.inventory}'!`;
  const lastCol = colLetter_(INV_HEADERS.length);
  const R = L('ימין ספרה'), Lf = L('שמאל ספרה'), T = L('סוג פריט'), S = L('סטטוס');

  sh.getRange('A1').setValue('חיפוש התאמה במלאי').setFontSize(16).setFontWeight('bold').setFontColor('#1F8A8A');
  sh.getRange('A2').setValue('מלאו את המספרים של מי שצריך. שדה ריק = לא מסננים לפיו. מוצגים רק פריטים בסטטוס „במלאי”.').setFontColor('#5B6B7B');
  sh.getRange('A3:B6').setValues([['ספרה ימין', ''], ['ספרה שמאל', ''], ['סטייה מותרת (±)', 0.25], ['סוג פריט', '']]);
  sh.getRange('A3:A6').setFontWeight('bold');
  sh.getRange('B3:B6').setBackground('#DFF3F1');
  sh.getRange('B6').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ITEM_TYPES, true).build());

  sh.getRange('A8').setFormula(`={${inv}A1:${lastCol}1}`);
  sh.getRange(8, 1, 1, INV_HEADERS.length).setFontWeight('bold').setBackground('#1F8A8A').setFontColor('#FFFFFF');
  const rng = (c) => `${inv}${c}2:${c}`;
  sh.getRange('A9').setFormula(
    `=IFERROR(FILTER(${inv}A2:${lastCol},` +
    `${rng(S)}="במלאי",` +
    `(B3="")+(${rng(R)}<>"")*(ABS(${rng(R)}-N(B3))<=B5)>0,` +
    `(B4="")+(${rng(Lf)}<>"")*(ABS(${rng(Lf)}-N(B4))<=B5)>0,` +
    `(B6="")+(${rng(T)}=B6)>0),"אין כרגע התאמה במלאי")`);
  sh.setColumnWidth(1, 160);
}
