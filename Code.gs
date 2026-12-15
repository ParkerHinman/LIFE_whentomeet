/**
 * LIFE availability: stores everyone's answers in this Google Sheet.
 * The website (index.html on GitHub Pages) talks to this script.
 * It creates two tabs by itself: "Settings" (edit freely) and "Responses".
 */

const DEFAULTS = [
  ['Title', 'LIFE program availability', 'Shown at the top of the page'],
  ['Days', 'Mon to Sun', 'Weekdays (Mon to Fri) or dates (1/11/2027 to 1/17/2027). Commas work too.'],
  ['Earliest time', '8:00 AM', 'First time people can pick'],
  ['Latest time', '10:00 PM', 'When the last slot ends'],
  ['Slot minutes', '30', '15, 30 or 60'],
  ['Meeting length (minutes)', '60', 'The best time found will be at least this long'],
  ['Time zone label', 'Central Time', 'Only a label, so everyone reads the times the same way'],
];
const CODE = 'Link code';
const CODE_HELP = 'Goes after the # in the link you send out. Change it to lock out old links; blank lets anyone in.';
const WEEK = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
  'September', 'October', 'November', 'December'];

/** Opening the script's own link just confirms that it is running, and creates the tabs. */
function doGet() {
  readSettings_();
  responsesSheet_();
  return ContentService.createTextOutput('LIFE availability is running. Paste this page\'s address into config.js.');
}

/** The website sends {action, code, ...} and gets back {ok} or {error}. */
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents), code = readSettings_().code;
    if (code && q.code !== code) throw new Error('This link is incomplete. Open the full link you were sent, including the part after the #.');
    if (q.action === 'getState') out = { ok: getState() };
    else if (q.action === 'saveAnswer') out = { ok: saveAnswer(q.name, q.slots, q.replace === true) };
    else throw new Error('Unknown request.');
  } catch (err) {
    out = { error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Called by the page: settings plus everyone's answers. */
function getState() {
  const state = readSettings_();
  delete state.code;
  state.people = responsesSheet_().getDataRange().getDisplayValues().slice(1)
    .filter(r => r[0])
    .map(r => ({ name: r[0], slots: r[2] ? r[2].split(',') : [] }));
  return state;
}

/**
 * Called by the page to save one person's answer.
 * Returns {conflict:true} if the name is taken and replace is false.
 */
function saveAnswer(name, slots, replace) {
  // Leading = + - @ ' would make Sheets treat the name as something other than text.
  name = String(name || '').replace(/\s+/g, ' ').trim().replace(/^[=+\-@'\s]+/, '').slice(0, 60);
  if (!name) throw new Error('Please enter your name.');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const valid = validKeys_(readSettings_());
    const clean = (Array.isArray(slots) ? slots : []).filter(k => valid.has(k));
    const sheet = responsesSheet_();
    const names = sheet.getDataRange().getDisplayValues().map(r => r[0].toLowerCase());
    const at = names.indexOf(name.toLowerCase(), 1);
    if (at > 0 && !replace) return { conflict: true, state: getState() };
    const row = at > 0 ? at + 1 : sheet.getLastRow() + 1;
    sheet.getRange(row, 1, 1, 3).setValues([[name, new Date(), [...new Set(clean)].join(',')]]);
    SpreadsheetApp.flush();
    return { conflict: false, name: name, state: getState() };
  } finally {
    lock.releaseLock();
  }
}

// ---------- helpers ----------

function tab_(name, build) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = book.getSheetByName(name);
  if (!sheet) {
    sheet = book.insertSheet(name);
    build(sheet);
    SpreadsheetApp.flush();
  }
  return sheet;
}

function settingsSheet_() {
  return tab_('Settings', s => {
    s.getRange('A:C').setNumberFormat('@');
    const rows = [['Setting', 'Value', 'What it does']].concat(DEFAULTS, [[CODE, Utilities.getUuid().slice(0, 8), CODE_HELP]]);
    s.getRange(1, 1, rows.length, 3).setValues(rows);
    s.getRange('A1:C1').setFontWeight('bold');
    s.setColumnWidth(1, 200).setColumnWidth(2, 240).setColumnWidth(3, 480).setFrozenRows(1);
  });
}

function responsesSheet_() {
  return tab_('Responses', s => {
    s.getRange('A:A').setNumberFormat('@');
    s.getRange('C:C').setNumberFormat('@');
    s.getRange('A1:C1').setValues([['Name', 'Last saved', 'Free slots (day|minutes after midnight)']])
      .setFontWeight('bold');
    s.setColumnWidth(1, 200).setColumnWidth(2, 160).setColumnWidth(3, 480).setFrozenRows(1);
  });
}

function readSettings_() {
  const got = {};
  settingsSheet_().getDataRange().getDisplayValues().forEach(r => { got[r[0].trim()] = r[1].trim(); });
  const val = k => got[k] || DEFAULTS.find(d => d[0] === k)[1];

  const start = parseTime_(val('Earliest time'));
  let end = parseTime_(val('Latest time'));
  if (end <= start) end += 1440; // runs to or past midnight
  const step = Number(val('Slot minutes'));
  if ([15, 30, 60].indexOf(step) < 0) throw new Error('Settings tab: "Slot minutes" must be 15, 30 or 60.');
  const length = Number(val('Meeting length (minutes)'));
  if (!(length > 0)) throw new Error('Settings tab: "Meeting length (minutes)" must be a number.');
  return {
    title: val('Title'), zone: val('Time zone label'), days: parseDays_(val('Days')),
    start: start, end: end, step: step, length: length, code: got[CODE] || '',
  };
}

function validKeys_(s) {
  const keys = new Set();
  s.days.forEach(d => { for (let m = s.start; m + s.step <= s.end; m += s.step) keys.add(d.key + '|' + m); });
  return keys;
}

function parseTime_(text) {
  const m = /^(\d{1,2})(?::(\d{2}))?\s*([ap])?\.?m?\.?$/i.exec(text.trim());
  let h = m ? Number(m[1]) : 99;
  const min = m && m[2] ? Number(m[2]) : 0;
  if (m && m[3]) h = (h > 12 || h < 1) ? 99 : (h % 12) + (m[3].toLowerCase() === 'p' ? 12 : 0);
  if (h > 24 || min > 59) throw new Error('Settings tab: can\'t read the time "' + text + '". Try 6:00 PM.');
  return h * 60 + min;
}

function parseDay_(text) {
  const t = text.trim();
  const w = /^[a-z]{3,}$/i.test(t) ? WEEK.findIndex(d => d.slice(0, 3).toLowerCase() === t.slice(0, 3).toLowerCase()) : -1;
  if (w >= 0) return { week: w };
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t), y, mo, d;
  if (m) { y = +m[1]; mo = +m[2]; d = +m[3]; }
  else if ((m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t))) { mo = +m[1]; d = +m[2]; y = +m[3]; }
  const date = m && new Date(Date.UTC(y, mo - 1, d));
  if (!date || date.getUTCMonth() !== mo - 1) {
    throw new Error('Settings tab: can\'t read the day "' + t + '". Try Mon or 1/11/2027.');
  }
  return { time: date.getTime() };
}

function parseDays_(text) {
  const out = [], seen = new Set();
  const add = x => {
    let day;
    if (x.week !== undefined) {
      day = { key: WEEK[x.week].slice(0, 3), short: WEEK[x.week].slice(0, 3), sub: '', long: WEEK[x.week] };
    } else {
      const d = new Date(x.time), w = WEEK[d.getUTCDay()], mo = MONTHS[d.getUTCMonth()];
      day = {
        key: d.toISOString().slice(0, 10), short: w.slice(0, 3),
        sub: mo.slice(0, 3) + ' ' + d.getUTCDate(), long: w + ', ' + mo + ' ' + d.getUTCDate(),
      };
    }
    if (!seen.has(day.key)) { seen.add(day.key); out.push(day); }
  };
  text.split(/[,;\n]+/).filter(t => t.trim()).forEach(part => {
    const ends = part.split(/\s+to\s+/i).map(parseDay_);
    if (ends.length === 1) return add(ends[0]);
    const a = ends[0], b = ends[1];
    if (a.week !== undefined && b.week !== undefined) {
      for (let i = 0, n = (b.week - a.week + 7) % 7; i <= n; i++) add({ week: (a.week + i) % 7 });
    } else if (a.time !== undefined && b.time >= a.time && b.time - a.time < 62 * 864e5) {
      for (let t = a.time; t <= b.time; t += 864e5) add({ time: t });
    } else {
      throw new Error('Settings tab: can\'t read the range "' + part.trim() + '" (62 days at most).');
    }
  });
  return out;
}
