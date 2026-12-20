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
 *     (The Voting menu only appears in a Sheet the script was made from;
 *     use the dropdown in Ballot!B1 instead.)
 *  4. Click Deploy > New deployment > Select type: Web app.
 *       Execute as: Me
 *       Who has access: Anyone
 *     Click Deploy and copy the Web app link (it ends in /exec).
 *  5. Paste that link into API_URL at the top of the script in index.html.
 *
 * During the meeting, use the "Voting" menu in the Sheet (reload the Sheet
 * if you don't see it) or the dropdown in Ballot!B1:
 *   Not open yet -> phones show "Voting opens later tonight"
 *   Open         -> phones show the ballot
 *   Closed       -> phones show "Voting is closed"
 * Add or remove nominees in the Ballot tab at any time; open phones pick up
 * the change within about 15 seconds. Write a nominee as
 * "Name · Role" to show the role under the name on the ballot.
 *
 * If you change this code later, use Deploy > Manage deployments > Edit >
 * Version: New version, so the /exec link stays the same.
 */

const BALLOT = 'Ballot', VOTES = 'Votes', RESULTS = 'Results';
const PHASES = ['Not open yet', 'Open', 'Closed'];
const FIRST_CATEGORY_ROW = 4;
const ID_RE = /^[a-z0-9-]{8,40}$/i;

const STARTER = [
  ['Best Speaker', 'TM Andrija · Speaker 1', 'DTM² Saleh Ba-khutma · Speaker 2'],
  ['Best Evaluator', 'TM Hala Hfaiedh · Evaluator, Speaker 1', 'TM Riyadh Alsayed · Evaluator, Speaker 2'],
  ['Best Table Topics Speaker'],
  ['Best Role Player', 'Sultan Anwar · General Evaluator', 'Shahad Almutairi · Timer',
    'Bashaier Awal · Ah-Counter', 'Amani Algahmdi · Table Topics Master'],
];

/* ---------- web app ---------- */

function doGet(e) {
  return safely(() => {
    const p = (e && e.parameter) || {};
    if (p.api !== 'ballot') return { ok: false, msg: 'Unknown request.' };
    const id = validId(p.id);
    return { ok: true, state: state(id) };
  });
}

function doPost(e) {
  return safely(() => {
    let body;
    try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
    catch (err) { return { ok: false, msg: 'The vote could not be read. Tap Submit again.' }; }
    if (body.api !== 'vote') return { ok: false, msg: 'Unknown request.' };
    const id = validId(body.id);
    if (!id) return { ok: false, msg: 'This phone’s ballot could not be identified. Reload the page and try again.' };

    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      const setup = readBallot();
      if (setup.phase !== 'open') {
        return { ok: false, closed: setup.phase === 'closed', msg: 'Voting is not open right now.' };
      }
      const picks = body.picks && typeof body.picks === 'object' ? body.picks : {};
      const rows = [], now = new Date();
      for (const c of setup.categories) {
        const pick = picks[c.name];
        if (pick == null || pick === '') continue;
        if (c.nominees.indexOf(String(pick)) < 0) {
          return { ok: false, msg: 'The names in “' + c.name + '” just changed. Check your choice and tap Submit again.' };
        }
        rows.push([now, id, c.name, String(pick)]);
      }
      if (!rows.length) return { ok: false, msg: 'Pick at least one person, then tap Submit.' };

      // One ballot per phone: replace any earlier vote from this phone.
      const sh = sheet(VOTES);
      const last = sh.getLastRow();
      const kept = last > 1 ? sh.getRange(2, 1, last - 1, 4).getValues().filter(r => r[1] !== id) : [];
      const all = kept.concat(rows);
      if (last > 1) sh.getRange(2, 1, last - 1, 4).clearContent();
      sh.getRange(2, 1, all.length, 4).setValues(all);
      SpreadsheetApp.flush();

      const mine = {};
      for (const r of rows) mine[r[2]] = r[3];
      return { ok: true, mine };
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

function state(id) {
  const setup = readBallot();
  return { phase: setup.phase, categories: setup.categories, mine: id ? readMine(id) : null };
}

/* ---------- reading the sheet ---------- */

function readBallot() {
  const sh = sheet(BALLOT);
  const word = String(sh.getRange('B1').getValue()).trim().toLowerCase();
  const phase = word === 'open' ? 'open' : word === 'closed' ? 'closed' : 'before';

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
  return { phase, categories };
}

function readMine(id) {
  const sh = sheet(VOTES), last = sh.getLastRow();
  if (last < 2) return null;
  const found = sh.getRange(2, 2, last - 1, 1).createTextFinder(id).matchEntireCell(true).findAll();
  if (!found.length) return null;
  const mine = {};
  for (const cell of found) {
    const [cat, nominee] = sh.getRange(cell.getRow(), 3, 1, 2).getDisplayValues()[0];
    mine[cat] = nominee;
  }
  return mine;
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

/* ---------- Sheet menu ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Voting')
    .addItem('Open voting', 'openVoting')
    .addItem('Close voting', 'closeVoting')
    .addItem('Set back to "Not open yet"', 'resetPhase')
    .addSeparator()
    .addItem('Clear all votes…', 'clearVotes')
    .addItem('Set up tabs (first time only)', 'setup')
    .addToUi();
}

function openVoting() { setPhase('Open'); }
function closeVoting() { setPhase('Closed'); }
function resetPhase() { setPhase('Not open yet'); }

function setPhase(word) {
  sheet(BALLOT).getRange('B1').setValue(word);
  toast('Voting is now: ' + word);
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

/* ---------- first-time set-up ---------- */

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
    b.getRange('A1:B1').setValues([['Voting', 'Not open yet']]);
    b.getRange('A2').setValue('Choose Open or Closed in B1, or use the Voting menu. Write nominees as "Name · Role".');
    b.getRange('A3:B3').setValues([['Category', 'Nominees (one per cell, to the right) →']]);
    STARTER.forEach((row, i) => b.getRange(FIRST_CATEGORY_ROW + i, 1, 1, row.length).setValues([row]));
    b.getRange('A1').setFontWeight('bold');
    b.getRange('B1').setFontWeight('bold').setBackground('#F2DF74');
    b.getRange('A2').setFontStyle('italic').setFontColor('#495156');
    b.getRange('A3:H3').setFontWeight('bold').setBackground('#004165').setFontColor('#ffffff');
    b.getRange('A4:A20').setFontWeight('bold');
    b.setFrozenRows(3);
    b.setColumnWidth(1, 220);
    for (let c = 2; c <= 8; c++) b.setColumnWidth(c, 230);
  }
  b.getRange('B1').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(PHASES, true).setAllowInvalid(false).build());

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
    r.getRange('A1:B1').setValues([['Ballots cast', '=COUNTUNIQUE(Votes!B2:B)']]).setFontWeight('bold');
    r.getRange('A3').setFormula(
      '=IFERROR(QUERY(Votes!C2:D, "select C, D, count(C) where C is not null group by C, D order by C, count(C) desc label C \'Category\', D \'Nominee\', count(C) \'Votes\'", 0), "No votes yet")');
    r.getRange('A3:C3').setFontWeight('bold');
    r.setColumnWidth(1, 220); r.setColumnWidth(2, 280);
  }

  try { onOpen(); ss.setActiveSheet(b); } catch (e) { /* not opened from the Sheet */ }
  toast('Tabs are ready. Next: Deploy > New deployment > Web app.');
  console.log('Voting Sheet: ' + ss.getUrl());
}
