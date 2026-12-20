/**
 * Tanglaw Toastmasters Club · voting backend (Google Apps Script)
 *
 * Set-up, once, by the Vote Counter:
 *  1. Create a new Google Sheet. Open Extensions > Apps Script.
 *  2. Replace everything in Code.gs with this file and click Save.
 *  3. Choose the function "setup" in the toolbar and click Run.
 *     Allow the permissions Google asks for. This creates three tabs:
 *       Ballot  - the voting switch, the categories and the nominees
 *       Votes   - one row per category per ballot (filled in by the page)
 *       Results - a live count of the votes
 *     If you made the script at script.google.com instead of from a Sheet,
 *     setup makes a Sheet called "Tanglaw voting · The Vibe Coders" in your
 *     Drive and prints its link in the Execution log. Use that Sheet.
 *     Running setup again is safe: it keeps your categories and votes.
 *  4. Click Deploy > New deployment > Select type: Web app.
 *       Execute as: Me
 *       Who has access: Anyone
 *     Click Deploy and copy the Web app link (it ends in /exec).
 *  5. Paste that link into API_URL at the top of the script in index.html.
 *
 * During the meeting, voting goes one segment at a time. Use the dropdown
 * in Ballot!B1:
 *   No vote open        -> phones wait for the next vote
 *   (a category's name) -> phones show the ballot for that category only
 *   All voting closed   -> phones show "Voting is closed"
 * Opening the next category closes the one before it. Votes already cast
 * in earlier categories are kept.
 * Add or remove nominees in the Ballot tab at any time; open phones pick up
 * the change within a few seconds. Write a nominee as
 * "Name · Role" to show the role under the name on the ballot.
 *
 * Vote Counter page: counter.html on the voting site shows the live results
 * and opens each ballot. It asks for a PIN: setup prints it in the Execution
 * log. Run showPin() to see it again, or newPin() to change it.
 *
 * Timer: timer.html sends each time to the Times tab, and timer-report.html
 * shows them. Both use the Timer PIN, which is separate from the Vote
 * Counter's: setup prints it too. Run showTimerPin() to see it again, or
 * newTimerPin() to change it.
 *
 * If you change this code later, use Deploy > Manage deployments > Edit >
 * Version: New version, so the /exec link stays the same.
 */

const BALLOT = 'Ballot', VOTES = 'Votes', RESULTS = 'Results', LISTS = 'Lists', TIMES = 'Times';
const NONE = 'No vote open', END = 'All voting closed';
const FIRST_CATEGORY_ROW = 4;
const ID_RE = /^[a-z0-9-]{8,40}$/i;

const STARTER = [
  ['Best Table Topics Speaker'],
  ['Best Speaker', 'TM Andrija · Speaker 1', 'DTM² Saleh Ba-khutma · Speaker 2'],
  ['Best Evaluator', 'TM Hala Hfaiedh · Evaluator, Speaker 1', 'TM Riyadh Alsayed · Evaluator, Speaker 2'],
  ['Best Role Player', 'Sultan Anwar · General Evaluator', 'Shahad Almutairi · Timer',
    'Bashaier Awal · Ah-Counter', 'Amani Algahmdi · Table Topics Master'],
];

/* ---------- web app ---------- */

function doGet(e) {
  return safely(() => {
    const p = (e && e.parameter) || {};
    if (p.api === 'results') return results(p.pin);
    if (p.api !== 'ballot') return { ok: false, msg: 'Unknown request.' };
    const id = validId(p.id);
    const setup = readBallot();
    return { ok: true, state: { phase: setup.phase, categories: setup.open, mine: id ? readMine(id) : null } };
  });
}

function doPost(e) {
  return safely(() => {
    let body;
    try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
    catch (err) { return { ok: false, msg: 'The vote could not be read. Tap Submit again.' }; }
    if (body.api === 'phase') return setPhaseByPin(body.pin, body.value);
    if (body.api === 'nominee') return nomineeByPin(body.pin, body.category, body.name, body.remove === true);
    if (body.api === 'clear') return clearByPin(body.pin);
    if (body.api === 'timesave') return timeSave(body.pin, body.entries);
    if (body.api === 'times') return timesByPin(body.pin);
    if (body.api === 'timedel') return timeDel(body.pin, body.id);
    if (body.api === 'timeclear') return timeClear(body.pin);
    if (body.api !== 'vote') return { ok: false, msg: 'Unknown request.' };
    const id = validId(body.id);
    if (!id) return { ok: false, msg: 'This phone’s ballot could not be identified. Reload the page and try again.' };

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const setup = readBallot();
      if (setup.phase === 'closed') return { ok: false, closed: true, msg: 'Voting is closed.' };
      if (setup.phase !== 'open') return { ok: false, changed: true, msg: 'That vote has closed. The next one appears here when it opens.' };

      const picks = body.picks && typeof body.picks === 'object' ? body.picks : {};
      const rows = [], now = new Date();
      for (const c of setup.open) {
        const pick = picks[c.name];
        if (pick == null || pick === '') continue;
        if (c.nominees.indexOf(String(pick)) < 0) {
          return { ok: false, changed: true, msg: 'The names in “' + c.name + '” just changed. Check your choice and tap Submit again.' };
        }
        rows.push([now, id, c.name, String(pick)]);
      }
      if (!rows.length) {
        return { ok: false, changed: true, msg: 'The vote now open is “' + setup.open.map(c => c.name).join('”, “') + '”. Make your pick and tap Submit.' };
      }

      // One vote per phone per category: replace this phone's earlier vote in
      // these categories, keep its votes in other categories.
      const cats = rows.map(r => r[2]);
      const sh = sheet(VOTES);
      const last = sh.getLastRow();
      const kept = last > 1
        ? sh.getRange(2, 1, last - 1, 4).getValues().filter(r => !(r[1] === id && cats.indexOf(r[2]) >= 0))
        : [];
      const all = kept.concat(rows);
      if (last > 1) sh.getRange(2, 1, last - 1, 4).clearContent();
      sh.getRange(2, 1, all.length, 4).setValues(all);
      SpreadsheetApp.flush();

      return { ok: true, mine: readMine(id) };
    } finally {
      lock.releaseLock();
    }
  });
}

function safely(fn) {
  let out;
  try { out = fn(); }
  catch (err) { out = { ok: false, msg: 'The ballot box had a problem. Try again in a moment.' }; console.error(err); }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function validId(id) {
  id = String(id || '');
  return ID_RE.test(id) ? id : null;
}

/* ---------- reading the sheet ---------- */

function readBallot() {
  const sh = sheet(BALLOT);
  const lastRow = sh.getLastRow(), lastCol = Math.max(sh.getLastColumn(), 2);
  const categories = [];
  if (lastRow >= FIRST_CATEGORY_ROW) {
    const rows = sh.getRange(FIRST_CATEGORY_ROW, 1, lastRow - FIRST_CATEGORY_ROW + 1, lastCol).getDisplayValues();
    for (const r of rows) {
      const name = String(r[0]).trim();
      if (!name || categories.some(c => c.name === name)) continue;
      const nominees = [];
      for (const v of r.slice(1)) {
        const n = String(v).trim();
        if (n && nominees.indexOf(n) < 0) nominees.push(n);
      }
      categories.push({ name, nominees });
    }
  }

  const word = String(sh.getRange('B1').getDisplayValue()).trim().toLowerCase();
  if (word === END.toLowerCase() || word === 'closed') return { phase: 'closed', categories, open: [] };
  const open = categories.filter(c => c.name.toLowerCase() === word);
  return { phase: open.length ? 'open' : 'before', categories, open };
}

function readMine(id) {
  const sh = sheet(VOTES), last = sh.getLastRow();
  if (last < 2) return null;
  const found = sh.getRange(2, 2, last - 1, 1).createTextFinder(id).matchEntireCell(true).findAll();
  if (!found.length) return null;
  const mine = {};
  for (const cell of found) {
    const [cat, nominee] = sh.getRange(cell.getRow(), 3, 1, 2).getDisplayValues()[0];
    if (cat) mine[cat] = nominee;
  }
  return Object.keys(mine).length ? mine : null;
}

// The Sheet this script uses: the one it is attached to (made from
// Extensions > Apps Script), or else the one setup created for it.
function book() {
  const active = SpreadsheetApp.getActive();
  if (active) return active;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  throw new Error('No Sheet yet. Run setup first.');
}

function toast(text) {
  try { book().toast(text, 'Voting', 6); } catch (e) { /* no open Sheet to show it in */ }
}

function sheet(name) {
  const sh = book().getSheetByName(name);
  if (!sh) throw new Error('Missing tab "' + name + '". Run setup first.');
  return sh;
}

/* ---------- Vote Counter page (counter.html), guarded by a PIN ---------- */

// The PIN lives in Script Properties, never in this file. setup() makes one and
// prints it in the Execution log; run showPin() to see it, newPin() to change it.
function pinOk(pin, which) {
  const prop = which === 'timer' ? 'TIMER_PIN' : 'ADMIN_PIN';
  const cache = CacheService.getScriptCache(), key = prop + 'Fails';
  const fails = +(cache.get(key) || 0);
  if (fails >= 20) return { ok: false, msg: 'Too many wrong PINs. Try again in 10 minutes.' };
  const real = PropertiesService.getScriptProperties().getProperty(prop);
  if (real && String(pin || '') === real) return null;
  cache.put(key, String(fails + 1), 600);
  return { ok: false, badPin: true, msg: 'Wrong PIN.' };
}

function results(pin) {
  const bad = pinOk(pin);
  if (bad) return bad;
  const setup = readBallot();
  const sh = sheet(VOTES), last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 2, last - 1, 3).getDisplayValues() : [];
  const phones = {};
  const cats = setup.categories.map(c => {
    const counts = {}, voters = {};
    c.nominees.forEach(n => counts[n] = 0);
    for (const [id, cat, nominee] of rows) {
      if (cat !== c.name || !id) continue;
      counts[nominee] = (counts[nominee] || 0) + 1;
      voters[id] = phones[id] = 1;
    }
    return { name: c.name, open: setup.open.some(o => o.name === c.name), votes: Object.keys(voters).length,
      counts: Object.keys(counts).map(n => ({ nominee: n, votes: counts[n] })).sort((a, b) => b.votes - a.votes) };
  });
  return { ok: true, phase: setup.phase, current: String(sheet(BALLOT).getRange('B1').getDisplayValue()),
    options: [NONE].concat(setup.categories.map(c => c.name), [END]), categories: cats, phones: Object.keys(phones).length };
}

function setPhaseByPin(pin, value) {
  const bad = pinOk(pin);
  if (bad) return bad;
  const names = readBallot().categories.map(c => c.name);
  if ([NONE, END].concat(names).indexOf(String(value)) < 0) return { ok: false, msg: 'Unknown choice.' };
  sheet(BALLOT).getRange('B1').setValue(String(value));
  SpreadsheetApp.flush();
  return results(pin);
}

// Add a name to a category (or remove one), from the Vote Counter page.
function nomineeByPin(pin, category, name, remove) {
  const bad = pinOk(pin);
  if (bad) return bad;
  name = String(name || '').replace(/\s+/g, ' ').trim();
  if (!name || name.length > 80) return { ok: false, msg: 'Type a name first (up to 80 letters).' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet(BALLOT), last = sh.getLastRow();
    if (last < FIRST_CATEGORY_ROW) return { ok: false, msg: 'Unknown category.' };
    const cats = sh.getRange(FIRST_CATEGORY_ROW, 1, last - FIRST_CATEGORY_ROW + 1, 1).getDisplayValues().map(x => String(x[0]).trim());
    const i = cats.indexOf(String(category || ''));
    if (i < 0) return { ok: false, msg: 'Unknown category.' };
    const row = FIRST_CATEGORY_ROW + i, width = Math.max(sh.getLastColumn(), 2);
    const names = sh.getRange(row, 2, 1, width - 1).getDisplayValues()[0].map(x => String(x).trim()).filter(Boolean);
    const at = names.findIndex(n => n.toLowerCase() === name.toLowerCase());
    if (remove) {
      if (at < 0) return { ok: false, msg: 'That name is not on the ballot.' };
      names.splice(at, 1);
    } else {
      if (at >= 0) return { ok: false, msg: name + ' is already on the ballot.' };
      names.push(name);
    }
    sh.getRange(row, 2, 1, width - 1).clearContent();
    if (names.length) sh.getRange(row, 2, 1, names.length).setValues([names]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return results(pin);
}

// Delete every vote, from the Vote Counter page (for test runs).
function clearByPin(pin) {
  const bad = pinOk(pin);
  if (bad) return bad;
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet(VOTES), last = sh.getLastRow();
    if (last > 1) sh.getRange(2, 1, last - 1, 4).clearContent();
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return results(pin);
}

function showPin() {
  console.log('Vote Counter PIN: ' + PropertiesService.getScriptProperties().getProperty('ADMIN_PIN'));
}

function newPin() {
  const pin = String(Math.floor(100000 + Math.random() * 900000));
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', pin);
  console.log('New Vote Counter PIN: ' + pin);
}

/* ---------- Timer (timer.html and timer-report.html), guarded by the Timer PIN ---------- */

const TIME_COLS = ['Timed at', 'Entry id', 'Group', 'Name', 'Role', 'Seconds', 'Time',
  'Green (s)', 'Yellow (s)', 'Red (s)', 'Signal reached', 'Eligible for votes'];
const GROUPS = ['speech', 'eval', 'tt', 'role', 'other'];
const REACHED = ['none', 'green', 'yellow', 'red'];

function timesSheet() {
  const ss = book();
  let t = ss.getSheetByName(TIMES);
  if (!t) {
    t = ss.insertSheet(TIMES);
    t.getRange(1, 1, 1, TIME_COLS.length).setValues([TIME_COLS])
      .setFontWeight('bold').setBackground('#004165').setFontColor('#ffffff');
    t.setFrozenRows(1);
    t.setColumnWidths(1, TIME_COLS.length, 130);
    t.setColumnWidth(4, 220);
  }
  return t;
}

const clip = (v, n) => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n);
const secs = v => { v = Number(v); return isFinite(v) && v >= 0 && v <= 14400 ? Math.round(v) : null; };
const mmss = s => Math.floor(s / 60) + ':' + ('0' + (s % 60)).slice(-2);

// Save times sent by the Timer page. Each has its own id, so a time sent
// twice (after a dropped connection) is saved once.
function timeSave(pin, entries) {
  const bad = pinOk(pin, 'timer');
  if (bad) return bad;
  if (!Array.isArray(entries) || entries.length > 100) return { ok: false, msg: 'Nothing to save.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  const saved = [];
  try {
    const t = timesSheet(), last = t.getLastRow();
    const have = last > 1 ? t.getRange(2, 2, last - 1, 1).getDisplayValues().map(r => r[0]) : [];
    const rows = [];
    for (const x of entries) {
      const id = validId(x && x.id);
      if (!id) continue;
      saved.push(id);
      if (have.indexOf(id) >= 0 || rows.some(r => r[1] === id)) continue;
      const s = secs(x.s), g = secs(x.g), y = secs(x.y), r = secs(x.r);
      if (s == null || g == null || y == null || r == null) continue;
      const at = new Date(Number(x.at) || Date.now());
      rows.push([isNaN(at) ? new Date() : at, id, GROUPS.indexOf(x.group) >= 0 ? x.group : 'other',
        clip(x.name, 80) || 'Speaker', clip(x.role, 60), s, mmss(s), g, y, r,
        REACHED.indexOf(x.c) >= 0 ? x.c : 'none', x.q === true ? 'Yes' : 'No']);
    }
    if (rows.length) t.getRange(t.getLastRow() + 1, 1, rows.length, TIME_COLS.length).setValues(rows);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return { ok: true, saved };
}

function timesByPin(pin) {
  const bad = pinOk(pin, 'timer');
  if (bad) return bad;
  const t = timesSheet(), last = t.getLastRow();
  const rows = last > 1 ? t.getRange(2, 1, last - 1, TIME_COLS.length).getValues() : [];
  const entries = rows.filter(r => r[1]).map(r => ({
    at: r[0] instanceof Date ? r[0].getTime() : Date.parse(r[0]) || 0, id: String(r[1]), group: String(r[2]),
    name: String(r[3]), role: String(r[4]), s: Number(r[5]) || 0, g: Number(r[7]) || 0, y: Number(r[8]) || 0,
    r: Number(r[9]) || 0, c: String(r[10]), q: String(r[11]) === 'Yes' })).sort((a, b) => a.at - b.at);
  // Table Topics speakers the Vote Counter has put on the ballot, to pick from on the Timer page.
  let tt = [];
  try { const c = readBallot().categories.find(c => /table topic/i.test(c.name)); if (c) tt = c.nominees.map(n => n.split(' · ')[0]); }
  catch (e) { /* no ballot yet */ }
  return { ok: true, entries, ttNames: tt };
}

function timeDel(pin, id) {
  const bad = pinOk(pin, 'timer');
  if (bad) return bad;
  id = validId(id);
  if (!id) return { ok: false, msg: 'Unknown time.' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const t = timesSheet(), last = t.getLastRow();
    if (last > 1) {
      const ids = t.getRange(2, 2, last - 1, 1).getDisplayValues();
      for (let i = ids.length - 1; i >= 0; i--) if (ids[i][0] === id) t.deleteRow(i + 2);
    }
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return timesByPin(pin);
}

// Delete every time (for test runs).
function timeClear(pin) {
  const bad = pinOk(pin, 'timer');
  if (bad) return bad;
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const t = timesSheet(), last = t.getLastRow();
    if (last > 1) t.getRange(2, 1, last - 1, TIME_COLS.length).clearContent();
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return timesByPin(pin);
}

function showTimerPin() {
  console.log('Timer PIN: ' + PropertiesService.getScriptProperties().getProperty('TIMER_PIN'));
}

function newTimerPin() {
  const pin = String(Math.floor(100000 + Math.random() * 900000));
  PropertiesService.getScriptProperties().setProperty('TIMER_PIN', pin);
  console.log('New Timer PIN: ' + pin);
}

/* ---------- Sheet menu (only in a Sheet the script was made from) ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Voting')
    .addItem('No vote open (between segments)', 'pauseVoting')
    .addItem('Close all voting', 'closeVoting')
    .addSeparator()
    .addItem('Clear all votes…', 'clearVotes')
    .addItem('Set up tabs', 'setup')
    .addToUi();
}

function pauseVoting() { setPhase(NONE); }
function closeVoting() { setPhase(END); }

function setPhase(word) {
  sheet(BALLOT).getRange('B1').setValue(word);
  toast('Now: ' + word);
}

function clearVotes() {
  let ui = null;
  try { ui = SpreadsheetApp.getUi(); } catch (e) { /* run from the script editor */ }
  if (ui && ui.alert('Clear all votes?', 'This deletes every vote in the Votes tab. It cannot be undone.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sh = sheet(VOTES), last = sh.getLastRow();
    if (last > 1) sh.getRange(2, 1, last - 1, 4).clearContent();
  } finally { lock.releaseLock(); }
  toast('All votes cleared.');
}

/* ---------- set-up (safe to run again) ---------- */

function setup() {
  let ss = SpreadsheetApp.getActive();
  if (!ss) {
    // Script made at script.google.com, not from a Sheet: use (or make) its own Sheet.
    const props = PropertiesService.getScriptProperties();
    const id = props.getProperty('SHEET_ID');
    ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('Tanglaw voting · The Vibe Coders');
    props.setProperty('SHEET_ID', ss.getId());
  }

  let b = ss.getSheetByName(BALLOT);
  if (!b) {
    b = ss.getSheets().length === 1 && ss.getSheets()[0].getLastRow() === 0
      ? ss.getSheets()[0].setName(BALLOT) : ss.insertSheet(BALLOT);
    b.getRange('A3:B3').setValues([['Category', 'Nominees (one per cell, to the right) →']]);
    STARTER.forEach((row, i) => b.getRange(FIRST_CATEGORY_ROW + i, 1, 1, row.length).setValues([row]));
    b.getRange('A3:H3').setFontWeight('bold').setBackground('#004165').setFontColor('#ffffff');
    b.getRange('A4:A20').setFontWeight('bold');
    b.setFrozenRows(3);
    b.setColumnWidth(1, 220);
    for (let c = 2; c <= 8; c++) b.setColumnWidth(c, 230);
  }
  b.getRange('A1').setValue('Vote now open').setFontWeight('bold');
  b.getRange('A2').setValue('Voting goes one segment at a time: pick a category in B1 to open it (this closes the one before). ' +
    'Pick "' + NONE + '" between segments and "' + END + '" at the end. Write nominees as "Name · Role".')
    .setFontStyle('italic').setFontColor('#495156');
  b.getRange('B1').setFontWeight('bold').setBackground('#F2DF74');

  // The B1 dropdown: "No vote open", every category, "All voting closed".
  // It lives on a hidden tab so it follows the categories as they change.
  let l = ss.getSheetByName(LISTS);
  if (!l) l = ss.insertSheet(LISTS);
  l.getRange('A1').setFormula('={"' + NONE + '"; IFERROR(FILTER(' + BALLOT + '!A' + FIRST_CATEGORY_ROW + ':A, ' +
    BALLOT + '!A' + FIRST_CATEGORY_ROW + ':A<>""), "' + NONE + '"); "' + END + '"}');
  l.hideSheet();
  // Drop the old dropdown first: it may not allow the new values.
  b.getRange('B1').clearDataValidations();
  const current = String(b.getRange('B1').getDisplayValue()).trim();
  const names = readBallotNames(b);
  if ([NONE, END].concat(names).indexOf(current) < 0) b.getRange('B1').setValue(NONE);
  b.getRange('B1').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(l.getRange('A1:A60'), true).setAllowInvalid(false).build());

  let v = ss.getSheetByName(VOTES);
  if (!v) {
    v = ss.insertSheet(VOTES);
    v.getRange('A1:D1').setValues([['Time', 'Ballot (one per phone)', 'Category', 'Nominee']])
      .setFontWeight('bold').setBackground('#004165').setFontColor('#ffffff');
    v.setFrozenRows(1);
    v.setColumnWidths(1, 4, 220);
  }

  let r = ss.getSheetByName(RESULTS);
  if (!r) {
    r = ss.insertSheet(RESULTS);
    r.getRange('A1:B1').setValues([['Phones that voted', '=COUNTUNIQUE(Votes!B2:B)']]).setFontWeight('bold');
    r.getRange('A3').setFormula(
      '=IFERROR(QUERY(Votes!C2:D, "select C, D, count(C) where C is not null group by C, D order by C, count(C) desc label C \'Category\', D \'Nominee\', count(C) \'Votes\'", 0), "No votes yet")');
    r.getRange('A3:C3').setFontWeight('bold');
    r.setColumnWidth(1, 220); r.setColumnWidth(2, 280);
  }

  try { onOpen(); ss.setActiveSheet(b); } catch (e) { /* not opened from the Sheet */ }
  toast('Tabs are ready.');
  console.log('Voting Sheet: ' + ss.getUrl());
  timesSheet();
  if (!PropertiesService.getScriptProperties().getProperty('ADMIN_PIN')) newPin(); else showPin();
  if (!PropertiesService.getScriptProperties().getProperty('TIMER_PIN')) newTimerPin(); else showTimerPin();
}

function readBallotNames(b) {
  const last = b.getLastRow();
  if (last < FIRST_CATEGORY_ROW) return [];
  return b.getRange(FIRST_CATEGORY_ROW, 1, last - FIRST_CATEGORY_ROW + 1, 1).getDisplayValues()
    .map(r => String(r[0]).trim()).filter(Boolean);
}
