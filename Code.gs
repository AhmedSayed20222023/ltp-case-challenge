/** LTP Case Challenge – Set A
 *  Paste this in the Apps Script editor of a new Google Sheet.
 *  Add an HTML file named "index" and paste index.html in it. */

const SHEET = 'Answers';
const QUESTIONS = [3, 4, 4, 4];               // questions per case
const COL = { started: 1, name: 2, sid: 3, device: 4, status: 5, finished: 6, points: 7, away: 8, first: 9 };
/* ====== SET THE OPENING TIME HERE (Cairo time, +02:00) ====== */
const OPEN_AT  = new Date('2026-12-01T21:00:00+02:00').getTime();
const CLOSE_AT = new Date('2026-12-01T22:00:00+02:00').getTime();   // nobody can START after this
const FINISH_GRACE_MIN = 45;                                       // people who started may still send until CLOSE_AT + this
/* ====== ROSTER: only these student IDs may register ====== */
const ROSTER = {}   // paste { "ID": "Name", ... } here (kept out of GitHub for privacy);
const STARTED = 'Started', SUBMITTED = 'Submitted', LEFT = 'LEFT PAGE (cheating)';

function getStatus() {
  const now = Date.now();
  return { state: now < OPEN_AT ? 'before' : now > CLOSE_AT ? 'closed' : 'open', now: now, opensAt: OPEN_AT, closesAt: CLOSE_AT };
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle("LTP Case Challenge · Let's Think Pathology")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  // lets the page hosted on GitHub Pages talk to this script (same functions the Apps Script page uses)
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const fns = { getStatus: () => getStatus(), checkId: a => checkId(a), startAttempt: a => startAttempt(a), submitAnswers: a => submitAnswers(a), reportLeft: a => reportLeft(a) };
    if (!fns[req.fn]) throw new Error('unknown');
    out = fns[req.fn](req.arg);
  } catch (err) {
    out = { ok: false, msg: 'Server error. Try again.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    const head = ['Started', 'Name', 'Student ID', 'Device', 'Status', 'Finished', 'Points answered', 'Away log'];
    QUESTIONS.forEach((n, c) => { for (let q = 1; q <= n; q++) head.push('Case ' + (c + 1) + ' · Q' + q); });
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#1F1A3D').setFontColor('#ffffff');
  }
  return sh;
}

function clean_(v, max) {
  let s = String(v == null ? '' : v).slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s;          // stop formulas being run in the sheet
  return s;
}

function key_(v) {
  // trims, lowercases and turns Arabic-Indic digits into 0-9
  return String(v == null ? '' : v).trim().toLowerCase().replace(/[\u0660-\u0669]/g, d => String(d.charCodeAt(0) - 0x0660)).replace(/[\u06F0-\u06F9]/g, d => String(d.charCodeAt(0) - 0x06F0));
}

function findRow_(sh, col, value) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  const vals = sh.getRange(2, col, n, 1).getValues();
  const k = key_(value);
  for (let i = 0; i < vals.length; i++) if (key_(vals[i][0]) === k) return i + 2;
  return 0;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function checkId(sid) {
  // tells the page whether this ID is on the list (the list itself never leaves the server)
  const gs = getStatus();
  if (gs.state !== 'open') return { ok: false, msg: gs.state === 'before' ? 'The challenge has not opened yet.' : 'The challenge is closed.' };
  if (!ROSTER[key_(sid)]) return { ok: false, msg: 'This ID is not registered for the challenge. Check your ID or contact Dr. Ahmed Sayed.' };
  if (findRow_(sheet_(), COL.sid, sid)) return { ok: false, msg: 'This student ID has already been used. Each ID can enter once only.' };
  return { ok: true, name: ROSTER[key_(sid)] };
}

function startAttempt(p) {
  if (!p || !p.sid || !p.name || !p.device) return { ok: false, msg: 'Please write your name and student ID.' };
  const gs = getStatus();
  if (gs.state !== 'open') return { ok: false, msg: gs.state === 'before' ? 'The challenge has not opened yet.' : 'The challenge is closed.' };
  return withLock_(() => {
    const sh = sheet_();
    const rosterName = ROSTER[key_(p.sid)];
    if (!rosterName) return { ok: false, msg: 'This ID is not registered for the challenge. Check your ID or contact Dr. Ahmed Sayed.' };
    if (findRow_(sh, COL.sid, p.sid)) return { ok: false, msg: 'This student ID has already been used. Each ID can enter once only.' };
    if (findRow_(sh, COL.device, p.device)) return { ok: false, msg: 'This phone has already been used for the challenge. Each phone can enter once only.' };
    sh.appendRow([new Date(), rosterName, key_(p.sid), clean_(p.device, 40), STARTED]);
    sh.getRange(sh.getLastRow(), COL.sid).setNumberFormat('@').setValue(key_(p.sid));
    return { ok: true };
  });
}

function writeAnswers_(sh, row, p, status, color) {
  const ans = [];
  QUESTIONS.forEach((n, c) => { for (let q = 0; q < n; q++) ans.push(clean_(((p.ans && p.ans[c]) || [])[q] || '', 3000)); });
  sh.getRange(row, COL.status, 1, 4).setValues([[status, new Date(), Number(p.points) || 0, clean_(p.away || '', 200)]]);
  sh.getRange(row, COL.first, 1, ans.length).setValues([ans]);
  if (color) sh.getRange(row, 1, 1, COL.first - 1 + ans.length).setBackground(color);
}

function submitAnswers(p) {
  if (!p || !p.sid) return { ok: false, msg: 'Missing student ID.' };
  if (Date.now() > CLOSE_AT + FINISH_GRACE_MIN * 60000) return { ok: false, msg: 'Time is over. Answers can no longer be sent.' };
  return withLock_(() => {
    const sh = sheet_();
    const row = findRow_(sh, COL.sid, p.sid);
    if (!row) return { ok: false, msg: 'This attempt was not found. Ask Dr. Ahmed Sayed.' };
    const status = sh.getRange(row, COL.status).getValue();
    if (status === SUBMITTED) return { ok: true };                       // already saved, e.g. a retry
    if (status !== STARTED) return { ok: false, msg: 'This attempt was closed because you left the page.' };
    writeAnswers_(sh, row, p, SUBMITTED, null);
    return { ok: true };
  });
}

function reportLeft(p) {
  if (!p || !p.sid) return { ok: false };
  return withLock_(() => {
    const sh = sheet_();
    const row = findRow_(sh, COL.sid, p.sid);
    if (!row || sh.getRange(row, COL.status).getValue() !== STARTED) return { ok: true };
    writeAnswers_(sh, row, p, LEFT, '#F9D6DE');
    return { ok: true };
  });
}
