/**
 * Laptop tracker
 *
 * Three files in this Apps Script project: Code.gs (this one), Admin.html (the
 * admin page) and Borrow.html (what people see when they scan a sticker).
 * The source of truth is the GitHub repo dd-laptop/laptop-tracker.
 *
 * The only part you should normally edit is CONFIG below.
 */

// ---------------------------------------------------------------------------
// CONFIG: edit freely
// ---------------------------------------------------------------------------
const CONFIG = {
  // Kit text containing any of these words is highlighted orange on Status so
  // you can tidy it.
  kitProblemWords: ['missing', 'lost', 'broken', 'damaged', 'faulty'],

  // A kit note starting with this clears the Kit note on Status.
  kitClearedText: 'Kit complete',

  defaultType: 'Laptop',

  // Types the admin page offers. Types in adminOnlyTypes are moved through the
  // admin page only: no borrower page actions, no sticker label.
  types: ['Laptop', 'SSD', 'Accessory'],
  adminOnlyTypes: ['SSD'],

  // Every date and time in the sheet is shown in this time zone. Set up moves
  // the sheet to it once, converting existing timestamps so none of them shift.
  timeZone: 'Asia/Singapore',

  // Backups: an .xlsx copy of the whole sheet, saved in a "Laptop tracker
  // backups" folder next to the sheet. Made daily and before Set up.
  backupsToKeep: 30,
  backupHour: 3, // 3am, in the script's time zone
};

// ---------------------------------------------------------------------------
// Sheet layout (change only if you also change the formulas)
// ---------------------------------------------------------------------------
const SHEETS = {
  status: 'Status',
  items: 'Items',
  holders: 'Holders',
  adminLog: 'Admin log',
  pageLog: 'Page log',
  labels: 'Labels',
  seed: 'Seed',
  log: 'Log',
  settings: 'Settings',
};
// Tabs from earlier versions, removed once by retireGoogleForm_()
const LEGACY_TABS = { responses: 'Responses', import: 'Confluence import', guide: 'README' };

const STATES = ['Out for repair', 'Missing', 'Retired'];
const ADMIN_STATES = ['In a laptop'];       // admin page only
const PAGE_STATES = ['Out for repair'];     // states a borrower may pick; Missing/Retired stay admin-only
const PAGE_HISTORY = 10;                    // moves shown on the borrower page

const ITEMS_HEADERS = ['Serial ID', 'Type', 'Model', 'Kit', 'Notes', 'Legacy history', 'Retired'];
const IT = { id: 0, type: 1, model: 2, kit: 3, notes: 4, history: 5, retired: 6 };

const STATUS_HEADERS = ['Serial ID', 'Model', 'Kit', 'Notes', 'Current holder', 'Since', 'Kit note', 'Verified', 'Last verified'];
const ST = { id: 0, model: 1, kit: 2, notes: 3, holder: 4, since: 5, kitNote: 6, verified: 7, lastVerified: 8 };
const COL_VERIFIED = ST.verified + 1;
const COL_LAST_VERIFIED = ST.lastVerified + 1;

const HOLDERS_HEADERS = ['Name', 'Kind'];
// Starting positions from the one-off Confluence import (kept as history)
const SEED_HEADERS = ['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Anything missing or damaged?'];
const ADMIN_LOG_HEADERS = ['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Note', 'By'];
// Moves logged on the borrower page. "Name on phone" is self-reported: whatever name the phone remembers.
const PAGE_LOG_HEADERS = ['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Note', 'Name on phone'];
const LOG_HEADERS = ['Item', 'Holder', 'Effective', 'Kit note', 'Source', 'By'];
const SETTINGS_HEADERS = ['Admin emails'];
// "Name on phone" given to moves copied over from the retired Google Form
const FORM_MIGRATION_NAME = '(Google Form)';

// ---------------------------------------------------------------------------
// Menu
// ---------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Laptop tracker')
    .addItem('Admin page', 'openAdminPage')
    .addItem('Refresh Status', 'refreshStatus')
    .addSeparator()
    .addItem('Make labels for the Niimbot', 'buildLabels')
    .addItem('Show links', 'showLinks')
    .addItem('Back up now', 'backupNowFromMenu')
    .addSeparator()
    .addItem('Set up (safe to rerun)', 'setup')
    .addItem('Set admin page URL', 'setAdminUrl')
    .addItem('Set sticker address', 'setStickerBase')
    .addToUi();
}

// ---------------------------------------------------------------------------
// Setup
// ---------------------------------------------------------------------------
function setup() {
  const ss = ss_();
  const ui = SpreadsheetApp.getUi();
  setProp_('ssId', ss.getId());

  // Back up first if there is anything to lose
  if (ss.getSheetByName(SHEETS.items)) backupNow_('before-setup');

  // Tabs. Existing tabs keep their columns; a tab with data whose columns don't
  // match stops setup with an error instead of being changed.
  const items = getOrCreateSheet_(ss, SHEETS.items, ITEMS_HEADERS);
  items.getRange('A:A').setNumberFormat('@');
  items.setColumnWidth(IT.kit + 1, 260);
  items.setColumnWidth(IT.history + 1, 320);
  items.getRange(2, IT.type + 1, items.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(CONFIG.types, true).setAllowInvalid(true).build());

  const holders = getOrCreateSheet_(ss, SHEETS.holders, HOLDERS_HEADERS);
  const haveHolders = new Set(readHolders_(ss).map(h => normalise_(h.name)));
  const missingStates = STATES.concat(ADMIN_STATES).filter(s => !haveHolders.has(normalise_(s)));
  if (missingStates.length) {
    holders.getRange(holders.getLastRow() + 1, 1, missingStates.length, 2)
      .setValues(missingStates.map(s => [s, 'State']));
  }
  holders.getRange('B2:B').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Person', 'Locker', 'State'], true).build());

  const seed = getOrCreateSheet_(ss, SHEETS.seed, SEED_HEADERS);
  seed.getRange('B:B').setNumberFormat('@');
  seed.getRange('A:A').setNumberFormat('d mmm yyyy h:mm');

  const pageLog = getOrCreateSheet_(ss, SHEETS.pageLog, PAGE_LOG_HEADERS);
  pageLog.getRange('B:B').setNumberFormat('@');
  pageLog.getRange('A:A').setNumberFormat('d mmm yyyy h:mm');
  pageLog.getRange('D:D').setNumberFormat('d mmm yyyy');

  const adminLog = getOrCreateSheet_(ss, SHEETS.adminLog, ADMIN_LOG_HEADERS);
  adminLog.getRange('B:B').setNumberFormat('@');
  adminLog.getRange('A:A').setNumberFormat('d mmm yyyy h:mm');
  adminLog.getRange('D:D').setNumberFormat('d mmm yyyy');

  const settings = getOrCreateSheet_(ss, SHEETS.settings, SETTINGS_HEADERS);
  settings.setColumnWidth(1, 280);

  // Free-text columns are plain text, so nothing typed into them can become a formula.
  [pageLog, adminLog].forEach(sh => { sh.getRange('B:C').setNumberFormat('@'); sh.getRange('E:F').setNumberFormat('@'); });

  // Hold the save lock so a borrower saving at the same moment waits instead of
  // landing in the middle of the copy or the time zone switch.
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Someone is saving right now. Run Set up again in a minute.');
  let retired, zone;
  try {
    // One-time move off the Google Form and removal of old tabs (no-op afterwards)
    retired = retireGoogleForm_(ss);
    // One-time switch to CONFIG.timeZone, keeping every recorded moment the same
    zone = fixTimeZone_(ss);
  } finally {
    lock.releaseLock();
  }

  // Log (hidden): every movement from Seed, Admin log and Page log
  // Log holds only a formula's output, so it is rebuilt from scratch every time
  // (the column guard in getOrCreateSheet_ is for tabs with real data).
  let log = ss.getSheetByName(SHEETS.log);
  if (!log) log = ss.insertSheet(SHEETS.log);
  log.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
  log.clear();
  log.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS]).setFontWeight('bold');
  log.setFrozenRows(1);
  log.getRange('A2').setFormula(LOG_FORMULA_);
  log.getRange('C:C').setNumberFormat('d mmm yyyy h:mm');
  log.hideSheet();

  // Status
  const status = getOrCreateSheet_(ss, SHEETS.status, STATUS_HEADERS);
  status.getRange('A:A').setNumberFormat('@');
  status.getRange(1, ST.since + 1, status.getMaxRows(), 1).setNumberFormat('d mmm yyyy h:mm');
  status.getRange(1, ST.lastVerified + 1, status.getMaxRows(), 1).setNumberFormat('d mmm yyyy');
  status.setColumnWidth(ST.kit + 1, 220);
  status.setColumnWidth(ST.notes + 1, 160);
  status.setColumnWidth(ST.holder + 1, 160);
  status.setColumnWidth(ST.kitNote + 1, 200);
  setStatusFormatting_(status);
  ss.setActiveSheet(status);
  ss.moveActiveSheet(1);

  // Access: admins edit Items, Holders, Admin log, Page log and Status; only the
  // owner edits Seed, Log and Settings.
  const admins = readAdmins_(ss);
  if (admins.length) ss.addEditors(admins);
  protectSheet_(seed, 'Seed: owner only', []);
  protectSheet_(log, 'Log: owner only', []);
  protectSheet_(settings, 'Settings: owner only', []);
  protectSheet_(items, 'Items: owner and admins', admins);
  protectSheet_(holders, 'Holders: owner and admins', admins);
  protectSheet_(adminLog, 'Admin log: owner and admins', admins);
  protectSheet_(pageLog, 'Page log: owner and admins (the borrower page writes as the owner)', admins);
  protectSheet_(status, 'Status: owner and admins', admins);

  // Triggers: Last verified stamp, daily backup
  const handlers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());
  if (handlers.indexOf('onStatusEdit') < 0) ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
  if (handlers.indexOf('dailyBackup') < 0) {
    ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(CONFIG.backupHour).create();
  }

  if (readTable_(items, 1).length) refreshStatus_();

  const lines = ['Set up done.'];
  if (retired) lines.push('', describeRetirement_(retired));
  if (zone) lines.push('', 'Time zone changed from ' + zone.from + ' to ' + zone.to + '. Existing times were converted, so none of them moved.');
  lines.push('', admins.length ? 'Admins: ' + admins.join(', ')
    : 'No admins yet: add their emails to the Settings tab and run Set up again.');
  ui.alert(lines.join('\n'));
}

// Log columns: Item, Holder, Effective date, Kit note, Source, By.
// A "When did it move?" on the same day as the entry counts as the entry's
// time, so same-day entries keep their real order.
const LOG_FORMULA_ =
  '=ARRAYFORMULA(LET(' +
  'eff, LAMBDA(t, w, IF(w = "", t, IF(INT(t) = INT(w), t, w))),' +
  'sT, Seed!A2:A, sI, Seed!B2:B, sH, Seed!C2:C, sN, Seed!E2:E,' +
  "aT, 'Admin log'!A2:A, aI, 'Admin log'!B2:B, aH, 'Admin log'!C2:C, aW, 'Admin log'!D2:D," +
  "aN, 'Admin log'!E2:E, aB, 'Admin log'!F2:F," +
  "pT, 'Page log'!A2:A, pI, 'Page log'!B2:B, pH, 'Page log'!C2:C, pW, 'Page log'!D2:D," +
  "pN, 'Page log'!E2:E, pB, 'Page log'!F2:F," +
  'all, VSTACK(' +
  'HSTACK(sI, sH, sT, sN, IF(sI = "", "", "Import"), IF(sI = "", "", "")),' +
  'HSTACK(aI, aH, MAP(aT, aW, eff), aN, IF(aI = "", "", "Admin"), aB),' +
  'HSTACK(pI, pH, MAP(pT, pW, eff), pN, IF(pI = "", "", "Page"), pB)),' +
  'IFERROR(FILTER(all, CHOOSECOLS(all, 1) <> ""), "")))';

function setStatusFormatting_(status) {
  const range = status.getRange(2, 1, status.getMaxRows() - 1, STATUS_HEADERS.length);
  const h = '$' + colLetter_(ST.holder + 1) + '2';
  const kit = '$' + colLetter_(ST.kit + 1) + '2';
  const note = '$' + colLetter_(ST.kitNote + 1) + '2';
  const kitWords = CONFIG.kitProblemWords.map(w => w.toLowerCase()).join('|');
  const rules = [
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=' + h + '="Retired"')
      .setFontColor('#9e9e9e').setBackground('#f3f3f3').setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=' + h + '="Missing"')
      .setBackground('#f4cccc').setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=' + h + '="No record"')
      .setBackground('#fff2cc').setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=OR(' + note + '<>"", REGEXMATCH(LOWER(' + kit + '), "' + kitWords + '"))')
      .setBackground('#fce5cd').setRanges([range]).build(),
  ];
  status.setConditionalFormatRules(rules);
  status.setFrozenRows(1);
}

// ---------------------------------------------------------------------------
// Refresh Status: one row per item, retired ones kept (greyed by formatting)
// ---------------------------------------------------------------------------
// Menu entry. Public functions can be called from the borrower page (which runs
// as the owner for anyone), so this checks the caller is the owner or an admin.
function refreshStatus() {
  if (!isAdmin_(ss_(), currentEmail_())) throw new Error('Only the owner or an admin can refresh Status.');
  const n = refreshStatus_();
  SpreadsheetApp.getUi().alert('Status refreshed: ' + n + ' rows.');
}

function refreshStatus_() {
  const ss = ss_();
  const itemsSheet = ss.getSheetByName(SHEETS.items);
  const status = ss.getSheetByName(SHEETS.status);

  // Keep what the Status tab knows: holders (to auto-retire) and Last verified.
  const oldStatus = readTable_(status, STATUS_HEADERS.length);
  const lastVerified = new Map(oldStatus.map(r => [String(r[ST.id]), r[ST.lastVerified]]));
  const currentHolder = new Map(oldStatus.map(r => [String(r[ST.id]), r[ST.holder]]));

  // Anything logged as Retired gets ticked Retired on Items. Only that one cell
  // is written, so blank rows or half-typed rows on Items are left exactly as they are.
  const items = [];
  if (itemsSheet.getLastRow() > 1) {
    itemsSheet.getRange(2, 1, itemsSheet.getLastRow() - 1, ITEMS_HEADERS.length).getValues().forEach((r, i) => {
      if (String(r[IT.id]).trim() === '') return;
      if (r[IT.retired] !== true && currentHolder.get(String(r[IT.id])) === 'Retired') {
        itemsSheet.getRange(i + 2, IT.retired + 1).setValue(true);
        r[IT.retired] = true;
      }
      items.push(r);
    });
  }
  // Rows added by hand on Items get a Retired checkbox too
  if (items.length) setCheckboxes_(itemsSheet.getRange(2, IT.retired + 1, itemsSheet.getLastRow() - 1, 1));

  const n = items.length;
  const maxRows = status.getMaxRows();
  if (maxRows > 1) {
    status.getRange(2, 1, maxRows - 1, STATUS_HEADERS.length).clearContent();
    status.getRange(2, COL_VERIFIED, maxRows - 1, 1).removeCheckboxes();
  }
  if (n) {
    const rows = items.map((r, i) => statusRow_(r, i + 2, lastVerified.get(String(r[IT.id])) || ''));
    status.getRange(2, 1, n, STATUS_HEADERS.length).setValues(rows);
    setCheckboxes_(status.getRange(2, COL_VERIFIED, n, 1));
  }
  return n;
}

function statusRow_(item, row, lastVerified) {
  // EXACT: serials are matched case-sensitively, the same way the script finds them
  const match = 'EXACT(TO_TEXT(Log!$A$2:$A), TO_TEXT($A' + row + '))';
  const moves = 'SORT(FILTER(Log!$B$2:$C, ' + match + '), 2, FALSE)';
  // Latest non-empty kit note, hidden once someone logs "Kit complete"
  const notes = 'SORT(FILTER(Log!$C$2:$D, ' + match + ', Log!$D$2:$D <> ""), 1, FALSE)';
  // "Kit complete" on its own (or followed by punctuation) clears the note; "Kit completely missing" doesn't
  const cleared = '^' + CONFIG.kitClearedText.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/"/g, '""') + '([^a-z]|$)';
  const out = [];
  // Copied text is written with asText_, so an Items value like "=1+1" stays text here too
  out[ST.id] = asText_(String(item[IT.id]));
  out[ST.model] = keepText_(item[IT.model]);
  out[ST.kit] = keepText_(item[IT.kit]);
  out[ST.notes] = keepText_(item[IT.notes]);
  out[ST.holder] = '=IFERROR(INDEX(' + moves + ', 1, 1), "No record")';
  out[ST.since] = '=IFERROR(INDEX(' + moves + ', 1, 2), "")';
  out[ST.kitNote] = '=IFERROR(LET(f, ' + notes + ', n, TRIM(INDEX(f, 1, 2)), ' +
    'IF(REGEXMATCH(LOWER(n), "' + cleared + '"), "", ' +
    'n & " (" & TEXT(INDEX(f, 1, 1), "d mmm") & ")")), "")';
  out[ST.verified] = false;
  out[ST.lastVerified] = lastVerified;
  return out;
}

// ---------------------------------------------------------------------------
// Verified checkbox on the Status tab: stamp Last verified and untick
// ---------------------------------------------------------------------------
function onStatusEdit(e) {
  const range = e.range;
  const sheet = range.getSheet();
  if (sheet.getName() !== SHEETS.status) return;
  const firstCol = range.getColumn();
  const lastCol = firstCol + range.getNumColumns() - 1;
  if (COL_VERIFIED < firstCol || COL_VERIFIED > lastCol) return;
  const startRow = Math.max(range.getRow(), 2);
  const endRow = range.getRow() + range.getNumRows() - 1;
  if (endRow < startRow) return;

  const boxes = sheet.getRange(startRow, COL_VERIFIED, endRow - startRow + 1, 1);
  const ticks = boxes.getValues();
  const stamps = sheet.getRange(startRow, COL_LAST_VERIFIED, ticks.length, 1);
  const dates = stamps.getValues();
  const now = new Date();
  let any = false;
  ticks.forEach((t, i) => {
    if (t[0] === true) { dates[i][0] = now; ticks[i][0] = false; any = true; }
  });
  if (any) {
    stamps.setValues(dates);
    boxes.setValues(ticks);
  }
}

// ---------------------------------------------------------------------------
// Admin page: served as a web app (bookmark it) and as a dialog from the menu
// Deploy > New deployment > Web app > Execute as: User accessing the web app.
// ---------------------------------------------------------------------------
// Sticker links carry ?i=<serial> and open the borrower page. ?i= with no value
// opens the borrower page's search. Anything else opens the admin page, except
// for visitors Google doesn't identify (anyone on the borrower deployment but
// the owner), who get the borrower search instead.
function doGet(e) {
  const params = (e && e.parameter) || {};
  if (Object.prototype.hasOwnProperty.call(params, 'i') || !currentEmail_()) {
    return HtmlService.createHtmlOutputFromFile('Borrow')
      .setTitle('Laptop tracker')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
  }
  return HtmlService.createHtmlOutputFromFile('Admin')
    .setTitle('Laptop tracker admin')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function openAdminPage() {
  const html = HtmlService.createHtmlOutputFromFile('Admin').setWidth(1150).setHeight(760);
  SpreadsheetApp.getUi().showModelessDialog(html, 'Laptop tracker admin');
}

/** Everything the admin page needs for its list. */
function getAdminData() {
  const ss = ss_();
  const me = currentEmail_();
  if (!me) throw new Error('Open the admin page with your Google account signed in.');
  const status = ss.getSheetByName(SHEETS.status);
  const items = readTable_(ss.getSheetByName(SHEETS.items), ITEMS_HEADERS.length);
  const shown = status.getLastRow() > 1
    ? status.getRange(2, 1, status.getLastRow() - 1, STATUS_HEADERS.length).getDisplayValues() : [];
  const statusById = new Map(shown.filter(r => r[ST.id]).map(r => [r[ST.id], r]));

  const list = items.map(r => {
    const id = String(r[IT.id]);
    const s = statusById.get(id) || [];
    return {
      id: id,
      type: String(r[IT.type] || ''),
      model: String(r[IT.model] || ''),
      kit: String(r[IT.kit] || ''),
      notes: String(r[IT.notes] || ''),
      history: String(r[IT.history] || ''),
      retired: r[IT.retired] === true,
      holder: s[ST.holder] || 'No record',
      since: s[ST.since] || '',
      kitNote: s[ST.kitNote] || '',
      lastVerified: s[ST.lastVerified] || '',
    };
  });

  const holders = readHolders_(ss);
  return {
    me: me,
    isAdmin: isAdmin_(ss, me),
    items: list,
    lockers: holders.filter(h => h.kind === 'Locker').map(h => h.name),
    people: holders.filter(h => h.kind === 'Person').map(h => h.name).sort((a, b) => a.localeCompare(b)),
    states: unique_(STATES.concat(ADMIN_STATES)),
    types: CONFIG.types,
    kitClearedText: CONFIG.kitClearedText,
  };
}

/** History of one item for the admin page. Who logged each move is shown to admins only. */
function getHistory(id) {
  const ss = ss_();
  const me = currentEmail_();
  if (!me) throw new Error('Open the admin page with your Google account signed in.');
  const admin = isAdmin_(ss, me);
  return history_(ss, id).map(h => Object.assign(h, { by: admin ? h.by : '' }));
}

/** History of one item, newest first, including who logged each move. */
function history_(ss, id) {
  const log = ss.getSheetByName(SHEETS.log);
  if (log.getLastRow() < 2) return [];
  const range = log.getRange(2, 1, log.getLastRow() - 1, LOG_HEADERS.length);
  const raw = range.getValues();
  const shown = range.getDisplayValues();
  const out = [];
  raw.forEach((r, i) => {
    if (clean_(r[0]) !== clean_(id)) return;
    out.push({
      t: r[2] instanceof Date ? r[2].getTime() : 0,
      when: shown[i][2], holder: shown[i][1], note: shown[i][3], source: shown[i][4], by: shown[i][5],
    });
  });
  out.sort((a, b) => b.t - a.t);
  return out;
}

/** move: {id, holder, when ('yyyy-mm-dd' or ''), note} */
function logMove(move) {
  return withAdmin_(ss => {
    move = move || {};
    const id = clean_(move.id);
    const holder = clean_(move.holder);
    if (!id || !holder) throw new Error('Pick an item and who has it now.');
    const row = findItemRow_(ss, id);
    if (!row) throw new Error('No item ' + id + ' on the Items tab.');
    const storedId = String(ss.getSheetByName(SHEETS.items).getRange(row, IT.id + 1).getValue());
    const holders = readHolders_(ss);
    const valid = new Set(holders.map(h => normalise_(h.name)).concat(STATES.concat(ADMIN_STATES).map(normalise_)));
    if (!valid.has(normalise_(holder))) throw new Error('"' + holder + '" is not on the Holders tab.');
    const when = parseDay_(move.when, ss);
    if (when && when.getTime() > Date.now()) throw new Error('The move date can\'t be in the future.');
    appendAdminLog_(ss, storedId, canonicalHolder_(holders, holder), when, move.note);
    if (normalise_(holder) === 'retired') {
      SpreadsheetApp.flush();
      refreshStatus_();
    }
    return 'Logged: ' + id + ' is with ' + holder + '.';
  });
}

/** ids: array of item IDs seen in place. Stamps Last verified. */
function verifyItems(ids) {
  return withAdmin_(ss => {
    const status = ss.getSheetByName(SHEETS.status);
    if (status.getLastRow() < 2) return 'Nothing to verify.';
    if (!Array.isArray(ids)) throw new Error('Pick the items to mark as verified.');
    const want = new Set(ids.map(clean_));
    const col = status.getRange(2, 1, status.getLastRow() - 1, 1).getValues();
    const stamps = status.getRange(2, COL_LAST_VERIFIED, col.length, 1);
    const values = stamps.getValues();
    const now = new Date();
    let n = 0;
    col.forEach((r, i) => { if (want.has(clean_(r[0]))) { values[i][0] = now; n++; } });
    stamps.setValues(values);
    return 'Verified ' + n + ' item' + (n === 1 ? '' : 's') + '.';
  });
}

/** item: {id, type, model, kit, notes, isNew, startHolder} */
function saveItem(item) {
  return withAdmin_(ss => {
    item = item || {};
    const id = clean_(item.id);
    if (!id) throw new Error('Serial ID is required.');
    if (id.length > 100) throw new Error('That serial ID is too long.');
    const sheet = ss.getSheetByName(SHEETS.items);
    const rowNum = findItemRow_(ss, id);
    if (item.isNew) {
      const clash = findItemRow_(ss, id, true);
      if (clash) {
        const existing = clean_(sheet.getRange(clash, IT.id + 1).getValue());
        throw new Error(existing === id ? id + ' already exists.' : id + ' already exists as ' + existing + ' (only the letter case differs).');
      }
    }
    if (!item.isNew && !rowNum) throw new Error('No item ' + id + ' on the Items tab.');
    const start = clean_(item.startHolder);
    if (item.isNew && start) {
      const valid = new Set(readHolders_(ss).map(h => normalise_(h.name)).concat(STATES.concat(ADMIN_STATES).map(normalise_)));
      if (!valid.has(normalise_(start))) throw new Error('"' + start + '" is not on the Holders tab.');
    }

    if (item.isNew) {
      const row = [];
      row[IT.id] = safeText_(id, 100);
      row[IT.type] = safeText_(item.type, 40) || CONFIG.defaultType;
      row[IT.model] = safeText_(item.model, 200);
      row[IT.kit] = safeText_(item.kit, 1000);
      row[IT.notes] = safeText_(item.notes, 1000);
      row[IT.history] = '';
      row[IT.retired] = false;
      const target = sheet.getLastRow() + 1;
      sheet.getRange(target, IT.id + 1).setNumberFormat('@');
      sheet.getRange(target, 1, 1, ITEMS_HEADERS.length).setValues([row]);
      if (start) appendAdminLog_(ss, id, canonicalHolder_(readHolders_(ss), start), '', 'Added');
    } else {
      sheet.getRange(rowNum, IT.type + 1).setValue(safeText_(item.type, 40) || CONFIG.defaultType);
      sheet.getRange(rowNum, IT.model + 1, 1, 3).setValues([[safeText_(item.model, 200), safeText_(item.kit, 1000), safeText_(item.notes, 1000)]]);
    }
    SpreadsheetApp.flush();
    refreshStatus_();
    return (item.isNew ? 'Added ' : 'Saved ') + id + '.';
  });
}

// ---------------------------------------------------------------------------
// Backups
// ---------------------------------------------------------------------------
// Runs only from its own time trigger (a call from a web page has no matching trigger ID).
function dailyBackup(e) {
  const uid = e && e.triggerUid;
  if (!uid || !ScriptApp.getProjectTriggers().some(t => t.getUniqueId() === String(uid))) return;
  backupNow_('daily');
}

function backupNowFromMenu() {
  // getUi() throws when called from a web page, so this can't be triggered from the borrower page
  const ui = SpreadsheetApp.getUi();
  if (!isAdmin_(ss_(), currentEmail_())) throw new Error('Only the owner or an admin can make a backup.');
  const name = backupNow_('manual');
  ui.alert('Saved ' + name + ' in the "Laptop tracker backups" folder next to this sheet.');
}

/**
 * Saves an .xlsx copy of the whole spreadsheet. An .xlsx is used instead of
 * "Make a copy" because copying a sheet that has a linked form also copies the form.
 */
function backupNow_(reason) {
  const ss = ss_();
  const file = DriveApp.getFileById(ss.getId());
  const parents = file.getParents();
  const parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const found = parent.getFoldersByName('Laptop tracker backups');
  const folder = found.hasNext() ? found.next() : parent.createFolder('Laptop tracker backups');

  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
  const blob = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } }).getBlob();
  const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HHmm');
  const name = ss.getName() + ' ' + stamp + ' ' + reason + '.xlsx';
  folder.createFile(blob.setName(name));

  // Keep the newest N
  const files = [];
  const it = folder.getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  files.slice(CONFIG.backupsToKeep).forEach(f => f.setTrashed(true));
  return name;
}

// ---------------------------------------------------------------------------
// Labels for the Niimbot printer
// The sticker address (e.g. https://dd-laptop.github.io/laptop-tracker/) is a small page you
// control that forwards to the borrower page, so moving the borrower page
// later never means reprinting stickers.
// ---------------------------------------------------------------------------
function setStickerBase() {
  const ui = SpreadsheetApp.getUi();
  const current = prop_('stickerBase') || '';
  const res = ui.prompt('Set sticker address',
    'The address printed in every QR code, e.g. https://dd-laptop.github.io/laptop-tracker/\n' +
    'Change this only before printing: printed stickers keep the old address.' +
    (current ? '\n\nCurrent: ' + current : ''), ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const base = res.getResponseText().trim();
  if (!/^https:\/\/[^\s?#]+$/.test(base)) {
    ui.alert('Use a full https:// address with no ? or # in it, e.g. https://dd-laptop.github.io/laptop-tracker/');
    return;
  }
  setProp_('stickerBase', base);
  ui.alert('Saved. Run "Make labels for the Niimbot" to refresh the Labels tab.');
}

/** The link printed on an item's sticker. */
function labelUrl_(base, id) {
  return base + (base.indexOf('?') >= 0 ? '&' : '?') + 'i=' + encodeURIComponent(id);
}

/**
 * Rebuilds the Labels tab: one row per item that gets a sticker, plus one row
 * for the locker sign (the search page). Download it as .xlsx or .csv and
 * import it in the Niimbot app's batch print, binding the QR to "Link".
 */
function buildLabels() {
  const ss = ss_();
  const ui = SpreadsheetApp.getUi();
  const base = prop_('stickerBase');
  if (!base) { ui.alert('Set the sticker address first: Laptop tracker > Set sticker address.'); return; }

  const rows = readTable_(ss.getSheetByName(SHEETS.items), ITEMS_HEADERS.length)
    .filter(r => r[IT.retired] !== true && !isAdminOnlyType_(r[IT.type]))
    .map(r => [asText_(String(r[IT.id])), asText_(String(r[IT.model] || '')), labelUrl_(base, String(r[IT.id]))]);
  rows.push(['(locker sign)', 'Scan to find an item', labelUrl_(base, '')]);

  let sheet = ss.getSheetByName(SHEETS.labels);
  if (!sheet) sheet = ss.insertSheet(SHEETS.labels);
  sheet.clear();
  sheet.getRange(1, 1, 1, 3).setValues([['Serial ID', 'Model', 'Link']]).setFontWeight('bold');
  sheet.getRange(2, 1, rows.length, 1).setNumberFormat('@');
  sheet.getRange(2, 1, rows.length, 3).setValues(rows);
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(3, 420);
  ss.setActiveSheet(sheet);
  ui.alert(rows.length - 1 + ' item labels plus 1 locker sign are on the Labels tab.\n\n' +
    'File > Download > Microsoft Excel (.xlsx), then in the Niimbot app use Excel import for batch printing and ' +
    'bind the QR code to the "Link" column and the text to "Serial ID".');
}

// ---------------------------------------------------------------------------
// Borrower page (Borrow.html). On the borrower deployment these run as the
// sheet owner for anyone, so they only read what the Status tab already
// shows and only log moves to existing, active items.
// ---------------------------------------------------------------------------

/** Everything the borrower page shows for one item, or the search list if id is blank/unknown. */
function getBorrowView(id) {
  const ss = ss_();
  const holders = readHolders_(ss);
  const people = holders.filter(h => h.kind === 'Person').map(h => h.name).sort((a, b) => a.localeCompare(b));
  const lockers = holders.filter(h => h.kind === 'Locker').map(h => h.name);
  const base = { people: people, lockers: lockers, states: PAGE_STATES, clearedText: CONFIG.kitClearedText };

  id = clean_(id);
  const row = id ? findItemRow_(ss, id) : 0;
  if (!row) return Object.assign(base, { item: null, notFound: id || '', list: borrowList_(ss) });

  const r = ss.getSheetByName(SHEETS.items).getRange(row, 1, 1, ITEMS_HEADERS.length).getValues()[0];
  const status = statusFor_(ss, id);
  const moves = history_(ss, id).slice(0, PAGE_HISTORY).map(h => ({
    holder: h.holder, t: h.t, note: h.note, source: h.source === 'Import' ? 'From the old Confluence table' : '',
  }));
  return Object.assign(base, {
    item: {
      id: String(r[IT.id]),
      type: String(r[IT.type] || ''),
      model: String(r[IT.model] || ''),
      kit: String(r[IT.kit] || ''),
      retired: r[IT.retired] === true,
      adminOnly: isAdminOnlyType_(r[IT.type]),
      holder: status.holder,
      since: status.since,
      kitNote: status.kitNote,
    },
    moves: moves,
  });
}

/** Search list for the borrower page: active items that get stickers. */
function borrowList_(ss) {
  const status = ss.getSheetByName(SHEETS.status);
  const shown = status.getLastRow() > 1
    ? status.getRange(2, 1, status.getLastRow() - 1, STATUS_HEADERS.length).getDisplayValues() : [];
  const holderById = new Map(shown.map(s => [s[ST.id], s[ST.holder]]));
  return readTable_(ss.getSheetByName(SHEETS.items), ITEMS_HEADERS.length)
    .filter(r => r[IT.retired] !== true && !isAdminOnlyType_(r[IT.type]))
    .map(r => ({ id: String(r[IT.id]), model: String(r[IT.model] || ''), holder: holderById.get(String(r[IT.id])) || '' }));
}

function statusFor_(ss, id) {
  const status = ss.getSheetByName(SHEETS.status);
  if (status.getLastRow() < 2) return { holder: 'No record', since: 0, kitNote: '' };
  const range = status.getRange(2, 1, status.getLastRow() - 1, STATUS_HEADERS.length);
  const raw = range.getValues();
  const i = raw.findIndex(r => clean_(r[ST.id]) === clean_(id));
  if (i < 0) return { holder: 'No record', since: 0, kitNote: '' };
  const since = raw[i][ST.since];
  return {
    holder: String(raw[i][ST.holder] || 'No record'),
    since: since instanceof Date ? since.getTime() : 0,
    kitNote: String(raw[i][ST.kitNote] || ''),
  };
}

/** move: {id, holder, when ('yyyy-mm-dd' or ''), note, name (who the phone says is using it)} */
function logFromPage(move) {
  const ss = ss_();
  move = move || {};
  const id = clean_(move.id);
  const holder = clean_(move && move.holder);
  if (!id || !holder) throw new Error('Choose who has it now.');
  const row = findItemRow_(ss, id);
  if (!row) throw new Error('There is no item ' + id + '. Check the serial on the sticker.');
  const r = ss.getSheetByName(SHEETS.items).getRange(row, 1, 1, ITEMS_HEADERS.length).getValues()[0];
  if (r[IT.retired] === true) throw new Error(id + ' is retired, so it can\'t be moved here. Ask an admin.');
  if (isAdminOnlyType_(r[IT.type])) throw new Error('Only admins move ' + r[IT.type] + 's.');

  const holders = readHolders_(ss);
  const allowed = new Set(holders.filter(h => h.kind === 'Person' || h.kind === 'Locker').map(h => normalise_(h.name))
    .concat(PAGE_STATES.map(normalise_)));
  if (!allowed.has(normalise_(holder))) throw new Error('"' + holder + '" isn\'t on the list. Ask an admin to add them.');
  const holderName = canonicalHolder_(holders, holder);
  const when = parseDay_(move.when, ss);
  if (when && when.getTime() > Date.now()) throw new Error('The move date can\'t be in the future.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Someone else is saving right now. Try again in a moment.');
  try {
    const sheet = ss.getSheetByName(SHEETS.pageLog);
    const target = sheet.getLastRow() + 1;
    sheet.getRange(target, 2).setNumberFormat('@');
    sheet.getRange(target, 1, 1, PAGE_LOG_HEADERS.length).setValues([[
      // the serial exactly as stored on Items, so the Status formulas match it
      new Date(), asText_(r[IT.id]), holderName, when || '',
      safeText_(move.note, 300), safeText_(move.name, 80),
    ]]);
  } finally {
    lock.releaseLock();
  }
  return { holder: holderName };
}

function showLinks() {
  const ss = ss_();
  // ScriptApp.getService().getUrl() can't be trusted here: for the owner it
  // usually returns the test (/dev) URL, not the deployment. So the real /exec
  // URL is saved once with "Set admin page URL".
  const link = (label, url, missing) => '<b>' + label + '</b><br>' +
    (url ? '<a target="_blank" href="' + escapeHtml_(url) + '">' + escapeHtml_(url) + '</a>' : '<i>' + missing + '</i>') + '<br><br>';
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;font-size:13px;line-height:1.6">' +
    link('Sticker site (what every QR code opens)', prop_('stickerBase') || '',
      'Not set yet: Laptop tracker &gt; Set sticker address.') +
    link('Admin page (bookmark this)', prop_('adminUrl') || '',
      'Not set yet. Copy the Web app URL from Deploy &gt; Manage deployments, then run Laptop tracker &gt; Set admin page URL.') +
    link('This sheet (share as view-only with the team)', ss.getUrl()) +
    '</div>').setWidth(620).setHeight(260);
  SpreadsheetApp.getUi().showModalDialog(html, 'Links');
}

function setAdminUrl() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Set admin page URL',
    'Paste the Web app URL from Deploy > Manage deployments (it ends in /exec):', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const url = res.getResponseText().trim();
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(url)) {
    ui.alert('That doesn\'t look like a deployment URL. It should start with https://script.google.com/ and end with /exec ' +
      '(a URL ending in /dev is the test link, which only works for editors).');
    return;
  }
  setProp_('adminUrl', url);
  ui.alert('Saved. Show links will now use this URL.');
}

// ---------------------------------------------------------------------------
// Retiring the Google Form (runs once, from Set up)
// ---------------------------------------------------------------------------
/**
 * Retires the old Google Form, in an order that can't lose or duplicate data:
 *  1. Close the form, so no new response can arrive while rows are copied.
 *  2. Copy its responses into the Page log, skipping any already copied.
 *  3. Unlink it, delete the Responses tab, and forget the form's IDs.
 * Also deletes the tabs earlier versions used (Confluence import, README).
 * If the form can't be closed (say it belongs to another account), the
 * responses are still copied, but the Responses tab and form IDs are kept so a
 * later Set up can finish the job. Returns null when there was nothing to do.
 */
function retireGoogleForm_(ss) {
  const formId = prop_('formId');
  const resp = ss.getSheetByName(LEGACY_TABS.responses);
  const leftovers = [LEGACY_TABS.import, LEGACY_TABS.guide].filter(n => ss.getSheetByName(n));
  if (!formId && !resp && !leftovers.length) return null;
  if (resp && !ss.getSheetByName(SHEETS.pageLog)) {
    throw new Error('The Page log tab is missing, so nothing was changed. Run Set up again to recreate it.');
  }
  const result = { moved: 0, skipped: 0, removedTabs: [], formClosed: !formId, formProblem: '' };

  // 1. Close the form first.
  let form = null;
  if (formId) {
    try {
      form = FormApp.openById(formId);
    } catch (e) {
      // "Can't open" can mean deleted or no permission, and the two can't be told
      // apart from the message. Only a form Drive shows as trashed counts as gone;
      // otherwise keep everything so a later Set up can try again.
      if (formIsTrashed_(formId)) {
        result.formClosed = true;
      } else {
        result.formProblem = 'The form could not be opened (' + (e && e.message) + '). ' +
          'Close it in Google Forms (Responses > turn off Accepting responses), or move it to the trash, then run Set up again.';
      }
    }
    if (form) {
      try {
        closeForm_(form);
        result.formClosed = true;
      } catch (e) {
        result.formProblem = 'The form could not be closed (' + (e && e.message) + '). Close it by hand in Google Forms.';
      }
    }
  }

  // 2. Copy responses, skipping rows copied by an earlier, interrupted run.
  if (resp) {
    const pageLog = ss.getSheetByName(SHEETS.pageLog);
    const done = new Set(readTable_(pageLog, PAGE_LOG_HEADERS.length)
      .filter(r => r[5] === FORM_MIGRATION_NAME)
      .map(r => formRowKey_(r[0], r[1], r[2])));
    const all = readTable_(resp, 5);
    const rows = formRowsToPageLog_(all);
    result.skipped = all.length - rows.length;
    const copied = rows.filter(r => !done.has(formRowKey_(r[0], r[1], r[2])));
    if (copied.length) {
      const target = pageLog.getLastRow() + 1;
      pageLog.getRange(target, 2, copied.length, 2).setNumberFormat('@');
      pageLog.getRange(target, 5, copied.length, 2).setNumberFormat('@');
      pageLog.getRange(target, 1, copied.length, PAGE_LOG_HEADERS.length).setValues(copied);
      SpreadsheetApp.flush();
    }
    result.moved = copied.length;
  }

  // 3. Only once nothing can arrive any more: unlink, delete Responses, forget the form.
  if (result.formClosed) {
    if (form) { try { form.removeDestination(); } catch (e) { /* already unlinked */ } }
    SpreadsheetApp.flush();
    if (resp) {
      try { ss.deleteSheet(resp); result.removedTabs.push(LEGACY_TABS.responses); } catch (e) {
        result.formProblem = 'The Responses tab could not be deleted yet (' + (e && e.message) + '). Run Set up again later.';
      }
    }
    if (formId && !result.formProblem) {
      setProp_('retiredFormId', formId);
      ['formId', 'itemQId', 'holderQId', 'kitQId'].forEach(k => {
        PropertiesService.getScriptProperties().deleteProperty(k);
        try { PropertiesService.getDocumentProperties().deleteProperty(k); } catch (e) { /* no document properties */ }
      });
    }
  }

  [LEGACY_TABS.import, LEGACY_TABS.guide].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) { ss.deleteSheet(sh); result.removedTabs.push(name); }
  });
  return result;
}

function formIsTrashed_(id) {
  try { return DriveApp.getFileById(id).isTrashed(); } catch (e) { return false; }
}

/**
 * Stops the form taking responses. Forms that use Google's newer publish
 * settings can refuse setAcceptingResponses ("Invalid data updating form"),
 * so unpublishing is the fallback. The closed message is a nicety and may fail.
 * Throws unless the form is confirmed closed.
 */
function closeForm_(form) {
  let err = null;
  try { form.setAcceptingResponses(false); } catch (e) { err = e; }
  const published = () => (typeof form.isPublished === 'function' ? form.isPublished() : true);
  const accepting = () => { try { return form.isAcceptingResponses(); } catch (e) { return true; } };
  if ((err || accepting()) && typeof form.setPublished === 'function' && published()) {
    try { form.setPublished(false); err = null; } catch (e) { err = err || e; }
  }
  if (published() && accepting()) throw err || new Error('the form still accepts responses');
  try { form.setCustomClosedFormMessage('This form is retired. Scan the QR sticker on the laptop to log a move.'); } catch (e) { /* optional */ }
}

function formRowKey_(t, id, who) {
  return (t instanceof Date ? t.getTime() : String(t)) + '|' + clean_(id) + '|' + clean_(who);
}

/** The Set up message for a retirement result. */
function describeRetirement_(r) {
  const parts = [];
  parts.push(r.formClosed ? 'The Google Form is retired: it no longer accepts responses and is unlinked from this sheet.'
    : 'The Google Form is NOT retired yet. ' + r.formProblem);
  if (r.formClosed && r.formProblem) parts.push(r.formProblem);
  parts.push(r.moved + ' form entr' + (r.moved === 1 ? 'y was' : 'ies were') + ' copied to the Page log.');
  if (r.skipped) parts.push(r.skipped + ' form row(s) had no item or holder and were not copied; they are in the backup made before Set up.');
  if (r.removedTabs.length) parts.push('Removed old tabs: ' + r.removedTabs.join(', ') + '.');
  return parts.join(' ');
}

/** Form response rows [Timestamp, Item, Who, When, Kit note] as Page log rows. */
function formRowsToPageLog_(rows) {
  return rows
    .filter(r => r[0] !== '' && clean_(r[1]) !== '' && clean_(r[2]) !== '')
    .map(r => [r[0], safeText_(r[1], 100), safeText_(r[2], 100), r[3] instanceof Date ? r[3] : '', safeText_(r[4], 300), FORM_MIGRATION_NAME]);
}

// ---------------------------------------------------------------------------
// Time zone (runs once, from Set up)
// ---------------------------------------------------------------------------
/**
 * Moves the sheet to CONFIG.timeZone without shifting any recorded time.
 * Sheets stores times as clock readings, so changing the zone alone would move
 * every timestamp by the difference between zones. Instead: read each timestamp
 * as an exact moment, change the zone, write the moments back. Plain dates
 * ("When did it move?") keep their calendar date. Returns null if nothing changed.
 */
function fixTimeZone_(ss) {
  const to = CONFIG.timeZone;
  const props = PropertiesService.getScriptProperties();
  const pending = readChunks_(props, TZ_PENDING);
  if (pending) {
    // A previous run switched the zone but didn't finish writing back: finish it.
    writeZonePlan_(ss, pending);
    clearChunks_(props, TZ_PENDING);
    return { from: pending.from, to: pending.to, resumed: true };
  }
  const from = ss.getSpreadsheetTimeZone();
  if (!to || from === to) return null;
  const plan = [
    [SHEETS.seed, 1, false], [SHEETS.seed, 4, true],
    [SHEETS.pageLog, 1, false], [SHEETS.pageLog, 4, true],
    [SHEETS.adminLog, 1, false], [SHEETS.adminLog, 4, true],
    [SHEETS.status, COL_LAST_VERIFIED, false],
    // only still here if the form couldn't be retired; keeps the copy check working
    [LEGACY_TABS.responses, 1, false], [LEGACY_TABS.responses, 4, true],
  ];
  const cols = [];
  plan.forEach(([name, col, isDay]) => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    const values = sh.getRange(2, col, sh.getLastRow() - 1, 1).getValues().map(r => {
      const v = r[0];
      if (!(v instanceof Date)) return { v: v };
      return isDay ? { d: Utilities.formatDate(v, from, 'yyyy-MM-dd') } : { t: v.getTime() };
    });
    cols.push({ sheet: name, col: col, values: values });
  });
  const job = { from: from, to: to, cols: cols };
  // Saved before the switch, so an interrupted run can be finished by running Set up again.
  writeChunks_(props, TZ_PENDING, job);
  ss.setSpreadsheetTimeZone(to);
  SpreadsheetApp.flush();
  writeZonePlan_(ss, job);
  clearChunks_(props, TZ_PENDING);
  return { from: from, to: to };
}

function writeZonePlan_(ss, job) {
  let check = null;
  job.cols.forEach(c => {
    const sh = ss.getSheetByName(c.sheet);
    if (!sh || !c.values.length) return;
    const range = sh.getRange(2, c.col, c.values.length, 1);
    range.setValues(c.values.map(x => [
      x.t != null ? new Date(x.t) : x.d != null ? Utilities.parseDate(x.d, job.to, 'yyyy-MM-dd') : keepText_(x.v),
    ]));
    if (!check) {
      const i = c.values.findIndex(x => x.t != null);
      if (i >= 0) check = { sh: sh, row: i + 2, col: c.col, t: c.values[i].t };
    }
  });
  if (check) {
    SpreadsheetApp.flush();
    const back = check.sh.getRange(check.row, check.col).getValue();
    if (!(back instanceof Date) || back.getTime() !== check.t) {
      throw new Error('The time zone change did not keep the recorded times. Run Set up again to finish it. ' +
        'If this keeps happening, restore the backup taken before Set up.');
    }
  }
}

// Script properties hold at most 9 KB per value, so larger values are split.
const TZ_PENDING = 'tzPending';
function writeChunks_(props, key, obj) {
  clearChunks_(props, key);
  const text = JSON.stringify(obj);
  const size = 8000;
  const n = Math.ceil(text.length / size) || 1;
  for (let i = 0; i < n; i++) props.setProperty(key + '_' + i, text.slice(i * size, (i + 1) * size));
  props.setProperty(key, String(n));
}
function readChunks_(props, key) {
  const n = Number(props.getProperty(key));
  if (!n) return null;
  let text = '';
  for (let i = 0; i < n; i++) text += props.getProperty(key + '_' + i) || '';
  return JSON.parse(text);
}
function clearChunks_(props, key) {
  const n = Number(props.getProperty(key)) || 0;
  for (let i = 0; i < n; i++) props.deleteProperty(key + '_' + i);
  props.deleteProperty(key);
}

/** The Holders (or state) spelling of a name typed in any letter case. */
function canonicalHolder_(holders, name) {
  const n = normalise_(name);
  const h = holders.find(x => normalise_(x.name) === n);
  if (h) return h.name;
  const st = STATES.concat(ADMIN_STATES, typeof PAGE_STATES === 'undefined' ? [] : PAGE_STATES).find(x => normalise_(x) === n);
  return st || clean_(name);
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

// The spreadsheet, whether run from the menu, a trigger or the web app.
function ss_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActive(); } catch (e) { ss = null; }
  if (ss) return ss;
  const id = prop_('ssId');
  if (!id) throw new Error('Open the sheet and run Laptop tracker > Set up once first.');
  return SpreadsheetApp.openById(id);
}

// Settings live in script properties. Older versions used document
// properties, so those are copied over the first time they're read.
function prop_(key) {
  const sp = PropertiesService.getScriptProperties();
  let v = sp.getProperty(key);
  if (v == null) {
    try {
      const dp = PropertiesService.getDocumentProperties();
      v = dp ? dp.getProperty(key) : null;
      if (v != null) sp.setProperty(key, v);
    } catch (e) { v = null; }
  }
  return v;
}
function setProp_(key, value) { PropertiesService.getScriptProperties().setProperty(key, value); }

function currentEmail_() {
  try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; }
}

function readAdmins_(ss) {
  const sheet = ss.getSheetByName(SHEETS.settings);
  if (!sheet) return [];
  return readTable_(sheet, 1).map(r => clean_(r[0]).toLowerCase()).filter(e => e.indexOf('@') > 0);
}

function isAdmin_(ss, email) {
  if (!email) return false;
  const e = email.toLowerCase();
  let owner = '';
  try { owner = (ss.getOwner() && ss.getOwner().getEmail() || '').toLowerCase(); } catch (err) { owner = ''; }
  return e === owner || readAdmins_(ss).indexOf(e) >= 0;
}

// Runs fn(ss) for admins only, one writer at a time.
function withAdmin_(fn) {
  const ss = ss_();
  const me = currentEmail_();
  if (!isAdmin_(ss, me)) {
    throw new Error((me || 'Your account') + ' is not on the Settings tab as an admin. Ask the sheet owner to add you.');
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Someone else is saving right now. Try again in a moment.');
  try { return fn(ss); } finally { lock.releaseLock(); }
}

function appendAdminLog_(ss, id, holder, when, note) {
  const sheet = ss.getSheetByName(SHEETS.adminLog);
  const target = sheet.getLastRow() + 1;
  sheet.getRange(target, 2).setNumberFormat('@');
  sheet.getRange(target, 1, 1, ADMIN_LOG_HEADERS.length)
    .setValues([[new Date(), asText_(id), asText_(holder), when || '', safeText_(note, 300), currentEmail_()]]);
}

/** Row number of an item on Items (0 if none). ignoreCase is for spotting near-duplicates. */
function findItemRow_(ss, id, ignoreCase) {
  const sheet = ss.getSheetByName(SHEETS.items);
  if (sheet.getLastRow() < 2) return 0;
  const key = ignoreCase ? normalise_(id) : clean_(id);
  const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  const i = ids.findIndex(r => (ignoreCase ? normalise_(r[0]) : clean_(r[0])) === key && key !== '');
  return i < 0 ? 0 : i + 2;
}

/**
 * 'yyyy-mm-dd' from a date picker as midnight in the sheet's time zone; '' when
 * blank or not in that format. Impossible dates like 2026-02-31 are refused.
 */
function parseDay_(s, ss) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  const check = new Date(Date.UTC(y, mo - 1, d));
  if (y < 2000 || y > 2100 || check.getUTCMonth() !== mo - 1 || check.getUTCDate() !== d) {
    throw new Error(m[0] + ' isn\'t a valid date.');
  }
  const tz = ss ? ss.getSpreadsheetTimeZone() : CONFIG.timeZone;
  return Utilities.parseDate(m[0], tz, 'yyyy-MM-dd');
}

/**
 * Text from a web page, made safe to store: whitespace tidied, length capped,
 * and anything Sheets would treat as a formula (=, +, -, @ at the start) kept as
 * plain text by the leading apostrophe, which Sheets doesn't store or show.
 */
function safeText_(v, max) {
  return asText_(clean_(v).slice(0, max || 1000));
}

/** A value written exactly as it is (no tidying), but never as a formula. Used for serials copied from Items. */
/** Rewrites a value read from a cell: text stays text, numbers and dates are untouched. */
function keepText_(v) { return typeof v === 'string' ? asText_(v) : v; }

function asText_(v) {
  const s = String(v == null ? '' : v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function isAdminOnlyType_(type) {
  return CONFIG.adminOnlyTypes.map(normalise_).indexOf(normalise_(type)) >= 0;
}

// Creates the tab if needed. Headers are (re)written only while the tab has no
// data; a tab with data whose headers don't match stops with an error, so a
// script update can never shuffle your columns.
function getOrCreateSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (!headers.length) return sh;
  const current = sh.getRange(1, 1, 1, Math.max(headers.length, sh.getLastColumn() || 1)).getValues()[0];
  const same = headers.every((h, i) => current[i] === h);
  if (!same) {
    // "Data" means something in column A; unticked checkboxes don't count.
    if (readTable_(sh, 1).length) {
      throw new Error('The "' + name + '" tab already has data but its columns don\'t match this version of ' +
        'the script, so nothing was changed. Expected: ' + headers.join(', '));
    }
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).clearContent().clearDataValidations();
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  }
  sh.setFrozenRows(1);
  return sh;
}

function protectSheet_(sheet, description, extraEditors) {
  sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
  const p = sheet.protect().setDescription(description);
  const me = Session.getEffectiveUser();
  p.addEditor(me);
  const allowed = new Set([me.getEmail().toLowerCase()].concat(extraEditors));
  p.removeEditors(p.getEditors().filter(u => !allowed.has(u.getEmail().toLowerCase())));
  if (extraEditors.length) p.addEditors(extraEditors);
  if (p.canDomainEdit()) p.setDomainEdit(false);
  return p;
}

// Checkbox rule that keeps existing values (insertCheckboxes() would reset them all to unticked)
function setCheckboxes_(range) {
  range.setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
}

function readTable_(sheet, width) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, width).getValues().filter(r => String(r[0]).trim() !== '');
}

function readHolders_(ss) {
  return readTable_(ss.getSheetByName(SHEETS.holders), 2)
    .map(r => ({ name: clean_(r[0]), kind: clean_(r[1]) || 'Person' }));
}

function colLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function clean_(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); }
function normalise_(v) { return clean_(v).toLowerCase(); }
function unique_(arr) {
  const seen = new Set();
  return arr.filter(x => { const k = normalise_(x); if (seen.has(k)) return false; seen.add(k); return true; });
}
function escapeHtml_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

// Lets the code be tested outside Apps Script (see tests/). Apps Script ignores this.
if (typeof module !== 'undefined') {
  module.exports = {
    CONFIG, SHEETS, LEGACY_TABS, ITEMS_HEADERS, STATUS_HEADERS, PAGE_LOG_HEADERS, ADMIN_LOG_HEADERS, LOG_HEADERS,
    LOG_FORMULA_, statusRow_, colLetter_, labelUrl_, formRowsToPageLog_, parseDay_,
    getBorrowView, logFromPage, getAdminData, getHistory, logMove, verifyItems, saveItem,
    retireGoogleForm_, refreshStatus_, doGet, dailyBackup, backupNowFromMenu, fixTimeZone_, safeText_, describeRetirement_,
    setup, refreshStatus, setStickerBase, setAdminUrl, buildLabels, showLinks, openAdminPage, onOpen, onStatusEdit,
  };
}
