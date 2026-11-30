/** LTP Case Challenge – Set A
 *  Paste this in the Apps Script editor of a new Google Sheet.
 *  Add an HTML file named "index" and paste index.html in it. */

const SHEET = 'Answers';
const QUESTIONS = [3, 4, 4, 4];               // questions per case
const COL = { started: 1, name: 2, sid: 3, device: 4, status: 5, finished: 6, points: 7, away: 8, first: 9, email: 24 };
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
    head.push('Email');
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
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(p.email || '').trim())) return { ok: false, msg: 'Please write a valid email. Your results will be sent to it.' };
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
    if (!sh.getRange(1, COL.email).getValue()) sh.getRange(1, COL.email).setValue('Email').setFontWeight('bold').setBackground('#1F1A3D').setFontColor('#ffffff');
    sh.getRange(sh.getLastRow(), COL.email).setValue(clean_(p.email, 120));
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

/* ====== RESULTS BY EMAIL ======
   After marking, the scores go into the "Grades" tab (one row per student) and this menu sends each student
   his own answers, the score of every question, what was missing, and the total. Run it from  LTP ▸ Send graded results. */
const MAXP = [2, 2, 2,  2, 3, 3, 4,  3, 4, 3, 4,  4, 5, 5, 4];     // points per question, Case 1 to Case 4
const G = { sid: 1, name: 2, email: 3, total: 4, sent: 5, score: 6 };  // Grades columns; scores in 6-20, notes in 21-35
const NQ_ = MAXP.length;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('LTP').addItem('Send graded results by email', 'sendResults').addToUi();
}

function gradesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Grades');
  if (!sh) {
    sh = ss.insertSheet('Grades');
    const head = ['Student ID', 'Name', 'Email', 'Total /50', 'Email sent'];
    for (let i = 1; i <= NQ_; i++) head.push('Score Q' + i);
    for (let i = 1; i <= NQ_; i++) head.push('Missing Q' + i);
    sh.appendRow(head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#1F1A3D').setFontColor('#ffffff');
  }
  return sh;
}

function esc_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>'); }

function mailBody_(name, answers, scores, notes, total) {
  const cases = [3, 4, 4, 4]; let k = 0, rows = '';
  cases.forEach((n, c) => {
    rows += '<tr><td colspan="4" style="background:#1B1440;color:#fff;padding:8px 10px;font-weight:700">Case ' + (c + 1) + '</td></tr>';
    for (let q = 1; q <= n; q++, k++) {
      const s = Number(scores[k]), full = s >= MAXP[k];
      rows += '<tr style="vertical-align:top">'
        + '<td style="padding:8px 10px;border-bottom:1px solid #e6e1f2">Q' + q + '</td>'
        + '<td style="padding:8px 10px;border-bottom:1px solid #e6e1f2;color:#444">' + (esc_(answers[k]).slice(0, 700) || '<i>(no answer)</i>') + '</td>'
        + '<td style="padding:8px 10px;border-bottom:1px solid #e6e1f2;white-space:nowrap;font-weight:700;color:' + (full ? '#1E8E5A' : '#C0392B') + '">' + s + ' / ' + MAXP[k] + '</td>'
        + '<td style="padding:8px 10px;border-bottom:1px solid #e6e1f2;color:#444">' + (full ? '✓ Full mark' : esc_(notes[k]) || 'Compare with the model answer.') + '</td></tr>';
    }
  });
  return '<div style="font-family:Arial,Helvetica,sans-serif;max-width:720px;margin:auto;color:#1B1440">'
    + '<h2 style="margin:0 0 4px">Let\'s Think <span style="color:#E94F7B">Pathology</span></h2>'
    + '<p style="margin:0 0 14px;color:#6b6690">LTP Case Challenge · Set A · your results</p>'
    + '<p>Hello ' + esc_(name) + ',</p>'
    + '<p>Your total score is <b style="font-size:20px">' + total + ' / 50</b>. Below are your answers, the mark for each question, and what was missing where you did not get the full mark.</p>'
    + '<table style="width:100%;border-collapse:collapse;font-size:14px"><tr style="background:#F1EDF7"><th align="left" style="padding:8px 10px">#</th><th align="left" style="padding:8px 10px">Your answer</th><th align="left" style="padding:8px 10px">Score</th><th align="left" style="padding:8px 10px">What was missing</th></tr>' + rows + '</table>'
    + '<p style="margin-top:18px;color:#6b6690;font-size:13px">Dr. Ahmed Sayed · Let\'s Think Pathology · WhatsApp 01559070818 · letsthinkpathology@gmail.com</p></div>';
}

function sendResults() {
  const gs = gradesSheet_(), ans = sheet_();
  const gv = gs.getDataRange().getValues();
  const answers = {};
  ans.getDataRange().getValues().slice(1).forEach(r => { answers[key_(r[COL.sid - 1])] = r.slice(COL.first - 1, COL.first - 1 + NQ_); });
  let sent = 0, skipped = 0;
  for (let i = 1; i < gv.length; i++) {
    const r = gv[i], row = i + 1;
    if (!r[G.sid - 1] || r[G.sent - 1]) continue;                                  // empty row or already sent
    const scores = r.slice(G.score - 1, G.score - 1 + NQ_), notes = r.slice(G.score - 1 + NQ_, G.score - 1 + 2 * NQ_);
    const email = String(r[G.email - 1] || '').trim();
    if (scores.some(s => s === '' || isNaN(Number(s))) || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) { skipped++; continue; }   // not marked yet, or no valid email
    if (MailApp.getRemainingDailyQuota() < 1) break;
    const total = scores.reduce((a, b) => a + Number(b), 0);
    try {
      MailApp.sendEmail({ to: email, subject: 'Your LTP Case Challenge results · ' + total + '/50', htmlBody: mailBody_(r[G.name - 1], answers[key_(r[G.sid - 1])] || [], scores, notes, total), name: "Let's Think Pathology" });
      gs.getRange(row, G.total).setValue(total);
      gs.getRange(row, G.sent).setValue(new Date());
      sent++;
    } catch (err) { gs.getRange(row, G.sent).setValue('ERROR: ' + err.message); }
  }
  SpreadsheetApp.getActiveSpreadsheet().toast('Sent ' + sent + ' email(s). Skipped ' + skipped + ' (not marked or no email).', 'LTP', 8);
}
