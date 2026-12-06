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

function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad request' }); }
  if (!data || typeof data !== 'object') return json_({ ok: false, error: 'bad request' });
  if (data.honey) return json_({ ok: true }); // bot
  data = clean_(data);

  const lock = LockService.getScriptLock();
  let id;
  try {
    lock.waitLock(20000);
    id = data.form === 'request' ? saveRequest_(data)
      : data.form === 'volunteer' ? saveVolunteer_(data)
      : saveDonation_(data);
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
  try { if (CFG.NOTIFY_EMAIL) notify_(data, id); } catch (err) { console.error('notify failed', err); }
  return json_({ ok: true, id: id });
}

/**
 * Sanitise everything that came from the internet:
 * - text starting with = + - @ is stored as plain text (no formula injection)
 * - long strings are truncated, item count is capped
 */
function clean_(v, depth) {
  depth = depth || 0;
  if (depth > 5) return '';
  if (typeof v === 'string') {
    const s = v.slice(0, 1000);
    return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
  }
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  if (Array.isArray(v)) return v.slice(0, 30).map((x) => clean_(x, depth + 1));
  if (v && typeof v === 'object') {
    const o = {};
    Object.keys(v).slice(0, 60).forEach((k) => { o[String(k).slice(0, 100)] = clean_(v[k], depth + 1); });
    return o;
  }
  return '';
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ===================== saving =====================

function saveDonation_(data) {
  const d = data.donor || {};
  const items = Array.isArray(data.items) ? data.items : [];
  const id = nextId_('T');
  const now = new Date();

  sheet_(SHEETS.donations).appendRow([
    id, now, d['שם'] || '', d['טלפון'] || '', d['אימייל'] || '', d['עיר'] || '',
    d['דרך יצירת קשר'] || '', d['אופן מסירה'] || '', items.length, d['הערות'] || '', 'חדש', '',
  ]);

  if (items.length) {
    const rows = items.map((item, i) => buildInventoryRow_(item, `${id}-${i + 1}`, id, now, d));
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
  sheet_(SHEETS.requests).appendRow([
    id, new Date(), f['שם'] || '', f['טלפון'] || '', f['עיר'] || '', f['עבור'] || '',
    f['סוג'] || '', f['מרשם'] || '', f['הערות'] || '', 'חדש', '', '',
  ]);
  return id;
}

function saveVolunteer_(data) {
  const f = data.fields || {};
  const id = nextId_('V');
  sheet_(SHEETS.volunteers).appendRow([
    id, new Date(), f['שם'] || '', f['טלפון'] || '', f['אימייל'] || '', f['עיר / אזור'] || '',
    f['תחומי עזרה'] || '', f['רכב'] || '', f['זמינות'] || '', f['מקצוע / רישיון'] || '', f['הערות'] || '', 'חדש', '',
  ]);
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
