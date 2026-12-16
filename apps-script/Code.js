/**
 * Laptop tracker
 *
 * This project has two files: Code.gs (this one) and Admin.html.
 * After pasting both, save, reload the sheet, then use the "Laptop tracker" menu.
 *
 * The only part you should normally edit is CONFIG below.
 */

// ---------------------------------------------------------------------------
// CONFIG: edit freely
// ---------------------------------------------------------------------------
const CONFIG = {
  formTitle: 'Laptop tracker',

  // Confluence import. Left side is what the script uses, right side is the
  // column heading in your Confluence table (case and extra spaces ignored).
  // Set a value to '' if your table doesn't have that column.
  importColumns: {
    serial: 'Serial ID',          // required: becomes the sticker ID
    model: 'Model',
    name: 'Name',                 // person who has it
    location: 'Location',
    kit: 'Accessories',           // free text, copied to the Kit column
    history: 'Timeline remarks',  // kept as Legacy history on Items
    notes: 'Notes',               // colour etc.
  },

  // A location (or name) containing any of these words is treated as a locker.
  // The location text itself becomes the locker name, e.g. "Locker B".
  lockerWords: ['locker', 'cabinet'],

  // A location (or name) containing the word on the left becomes the state on
  // the right. Checked before names and lockers.
  stateWords: [
    ['repair', 'Out for repair'],
    ['rma', 'Out for repair'],
    ['missing', 'Missing'],
    ['lost', 'Missing'],
    ['retire', 'Retired'],
    ['dispos', 'Retired'],
    ['written off', 'Retired'],
    ['write off', 'Retired'],
  ],

  // Kit text containing any of these words is highlighted orange on Status so
  // you can tidy it.
  kitProblemWords: ['missing', 'lost', 'broken', 'damaged', 'faulty'],

  // A kit note starting with this clears the Kit note on Status.
  kitClearedText: 'Kit complete',

  defaultType: 'Laptop',

  // Types the admin page offers. Types in adminOnlyTypes are left off the
  // borrower form and the sticker export (moved through the admin page only).
  types: ['Laptop', 'SSD', 'Accessory'],
  adminOnlyTypes: ['SSD'],

  // Backups: an .xlsx copy of the whole sheet, saved in a "Laptop tracker
  // backups" folder next to the sheet. Made daily and before Set up / Import.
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
  responses: 'Responses',
  adminLog: 'Admin log',
  pageLog: 'Page log',
  labels: 'Labels',
  seed: 'Seed',
  log: 'Log',
  settings: 'Settings',
  import: 'Confluence import',
};
const STATES = ['Out for repair', 'Missing', 'Retired'];   // on the borrower form
const ADMIN_STATES = ['In a laptop'];                       // admin page only
const KIT_QUESTION = 'Anything missing or damaged?';

const ITEMS_HEADERS = ['Serial ID', 'Type', 'Model', 'Kit', 'Notes', 'Legacy history', 'Retired'];
const IT = { id: 0, type: 1, model: 2, kit: 3, notes: 4, history: 5, retired: 6 };

const STATUS_HEADERS = ['Serial ID', 'Model', 'Kit', 'Notes', 'Current holder', 'Since', 'Kit note', 'Verified', 'Last verified'];
const ST = { id: 0, model: 1, kit: 2, notes: 3, holder: 4, since: 5, kitNote: 6, verified: 7, lastVerified: 8 };
const COL_VERIFIED = ST.verified + 1;
const COL_LAST_VERIFIED = ST.lastVerified + 1;

const HOLDERS_HEADERS = ['Name', 'Kind'];
const SEED_HEADERS = ['Timestamp', 'Item', 'Who has it now?', 'When did it move?', KIT_QUESTION];
const ADMIN_LOG_HEADERS = ['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Note', 'By'];
// Moves logged on the borrower page. "Name on phone" is self-reported: whatever name the phone remembers.
const PAGE_LOG_HEADERS = ['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Note', 'Name on phone'];
const PAGE_STATES = ['Out for repair'];   // states a borrower may pick; Missing/Retired stay admin-only
const PAGE_HISTORY = 10;                  // moves shown on the borrower page
const LOG_HEADERS = ['Item', 'Holder', 'Effective', 'Kit note', 'Source', 'By'];
const SETTINGS_HEADERS = ['Admin emails'];
const ISSUE_HEADER = 'Import issue';

// ---------------------------------------------------------------------------
// Menu
// ---------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Laptop tracker')
    .addItem('Admin page', 'openAdminPage')
    .addSeparator()
    .addItem('1. Set up (safe to rerun)', 'setup')
    .addItem('2. Import from Confluence', 'importFromConfluence')
    .addItem('Sync form and Status', 'syncAll')
    .addSeparator()
    .addItem('Make labels for the Niimbot', 'buildLabels')
    .addItem('Show links', 'showLinks')
    .addItem('Set admin page URL', 'setAdminUrl')
    .addItem('Set sticker address', 'setStickerBase')
    .addItem('Back up now', 'backupNowFromMenu')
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

  getOrCreateSheet_(ss, SHEETS.import, []);

  // Form
  let form = getForm_();
  if (!form) {
    form = FormApp.create(CONFIG.formTitle);
    form.setDescription('Scan the sticker, pick who has it now, submit. Takes 10 seconds.')
      .setConfirmationMessage('Logged. Thanks!')
      .setAllowResponseEdits(false)
      .setCollectEmail(false)
      .setShowLinkToRespondAgain(true);
    const itemQ = form.addListItem().setTitle('Item').setRequired(true)
      .setHelpText('Filled in from the sticker. If the sticker is missing, find the serial number on the laptop.');
    itemQ.setChoiceValues(['(no items yet)']);
    const holderQ = form.addListItem().setTitle('Who has it now?').setRequired(true);
    holderQ.setChoiceValues(STATES);
    form.addDateItem().setTitle('When did it move?')
      .setHelpText('Leave blank if it just moved.').setRequired(false);
    setProp_('formId', form.getId());
    setProp_('itemQId', String(itemQ.getId()));
    setProp_('holderQId', String(holderQ.getId()));

    form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());
    SpreadsheetApp.flush();
    const resp = findResponseSheet_(ss, form);
    if (!resp) throw new Error('Could not find the form responses tab. Reload the sheet and run Set up again.');
    resp.setName(SHEETS.responses);
    resp.getRange('B:B').setNumberFormat('@');
  }
  // Added separately so forms made by an earlier version of this script get it too
  if (!prop_('kitQId')) {
    const kitQ = form.addTextItem().setTitle(KIT_QUESTION).setRequired(false)
      .setHelpText('Optional. E.g. "charger missing". Once it\'s sorted, log the laptop again and write "' +
        CONFIG.kitClearedText + '".');
    setProp_('kitQId', String(kitQ.getId()));
    SpreadsheetApp.flush();
  }

  // Log (hidden): every movement from Seed, Responses and Admin log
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

  // Access: admins edit Items, Holders, Admin log and Status; only the owner
  // edits Responses, Seed, Log and Settings.
  const admins = readAdmins_(ss);
  if (admins.length) {
    ss.addEditors(admins);
    form.addEditors(admins);
  }
  protectSheet_(ss.getSheetByName(SHEETS.responses), 'Responses: owner only', []);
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

  if (readTable_(items, 1).length) syncAll_(true);

  ui.alert('Set up done.' +
    (admins.length ? '\n\nAdmins: ' + admins.join(', ') : '\n\nNo admins yet: add their emails to the Settings tab and run Set up again.') +
    '\n\nIf you haven\'t imported yet: paste your Confluence table into the "' + SHEETS.import +
    '" tab (heading row in row 1), then run Laptop tracker > 2. Import from Confluence.');
}

// Log columns: Item, Holder, Effective date, Kit note, Source, By.
// A "When did it move?" on the same day as submission counts as the
// submission time, so same-day entries keep their real order.
const LOG_FORMULA_ =
  '=ARRAYFORMULA(LET(' +
  'eff, LAMBDA(t, w, IF(w = "", t, IF(INT(t) = INT(w), t, w))),' +
  'sT, Seed!A2:A, sI, Seed!B2:B, sH, Seed!C2:C, sN, Seed!E2:E,' +
  // INDIRECT because Google Forms inserts a row per response, and Sheets shifts
  // plain references to the responses tab (A2:A becomes A3:A, skipping rows).
  'rT, INDIRECT("Responses!A2:A"), rI, INDIRECT("Responses!B2:B"), rH, INDIRECT("Responses!C2:C"),' +
  'rW, INDIRECT("Responses!D2:D"), rN, INDIRECT("Responses!E2:E"),' +
  "aT, 'Admin log'!A2:A, aI, 'Admin log'!B2:B, aH, 'Admin log'!C2:C, aW, 'Admin log'!D2:D," +
  "aN, 'Admin log'!E2:E, aB, 'Admin log'!F2:F," +
  "pT, 'Page log'!A2:A, pI, 'Page log'!B2:B, pH, 'Page log'!C2:C, pW, 'Page log'!D2:D," +
  "pN, 'Page log'!E2:E, pB, 'Page log'!F2:F," +
  'all, VSTACK(' +
  'HSTACK(sI, sH, sT, sN, IF(sI = "", "", "Import"), IF(sI = "", "", "")),' +
  'HSTACK(rI, rH, MAP(rT, rW, eff), rN, IF(rI = "", "", "Form"), IF(rI = "", "", "")),' +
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
// Confluence import
// ---------------------------------------------------------------------------
function importFromConfluence() {
  const ss = ss_();
  const ui = SpreadsheetApp.getUi();
  const sheet = ss.getSheetByName(SHEETS.import);
  if (!sheet || sheet.getLastRow() < 2) {
    ui.alert('Paste the Confluence table into the "' + SHEETS.import + '" tab first, with the heading row in row 1.');
    return;
  }

  // After launch, re-importing would reset everyone's starting position.
  const resp = ss.getSheetByName(SHEETS.responses);
  const adminLog = ss.getSheetByName(SHEETS.adminLog);
  const realMoves = (resp ? readTable_(resp, 1).length : 0) + (adminLog ? readTable_(adminLog, 1).length : 0);
  if (realMoves) {
    const answer = ui.alert('Import again?',
      realMoves + ' moves have been logged since launch. Importing again replaces the starting positions ' +
      'and overwrites Model, Kit, Notes and Legacy history with what\'s in the Confluence table. ' +
      'Logged moves are kept, and a backup is made first.\n\nContinue?', ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return;
  }
  backupNow_('before-import');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // Read, dropping a previous "Import issue" column if there is one.
    let values = sheet.getDataRange().getDisplayValues();
    let issueCol = values[0].findIndex(h => normalise_(h) === normalise_(ISSUE_HEADER));
    if (issueCol >= 0) {
      sheet.getRange(1, issueCol + 1, sheet.getMaxRows(), 1).clearContent();
      values = values.map(r => r.slice(0, issueCol));
    } else {
      issueCol = values[0].length;
    }
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).setBackground(null);

    const result = buildImport(values[0], values.slice(1), CONFIG, readHolders_(ss));
    if (result.error) { ui.alert(result.error); return; }

    // Issues next to their rows
    sheet.getRange(1, issueCol + 1).setValue(ISSUE_HEADER).setFontWeight('bold');
    result.issues.forEach(i => {
      sheet.getRange(i.row + 2, issueCol + 1).setValue(i.message);
      sheet.getRange(i.row + 2, 1, 1, issueCol + 1).setBackground('#f4cccc');
    });

    // Holders
    const holders = ss.getSheetByName(SHEETS.holders);
    if (result.newHolders.length) {
      holders.getRange(holders.getLastRow() + 1, 1, result.newHolders.length, 2)
        .setValues(result.newHolders.map(h => [h.name, h.kind]));
    }

    // Items: update existing rows by ID, append new ones
    const items = ss.getSheetByName(SHEETS.items);
    const existing = readTable_(items, ITEMS_HEADERS.length);
    const byId = new Map(existing.map((r, i) => [String(r[IT.id]), i]));
    result.items.forEach(it => {
      const row = [];
      row[IT.id] = it.id;
      row[IT.type] = it.type;
      row[IT.model] = it.model;
      row[IT.kit] = it.kit;
      row[IT.notes] = it.notes;
      row[IT.history] = it.history;
      row[IT.retired] = it.retired;
      if (byId.has(it.id)) {
        const old = existing[byId.get(it.id)];
        row[IT.type] = old[IT.type] || it.type;
        [IT.model, IT.kit, IT.notes, IT.history].forEach(k => { row[k] = row[k] || old[k]; });
        row[IT.retired] = old[IT.retired] === true || it.retired;
        existing[byId.get(it.id)] = row;
      } else {
        byId.set(it.id, existing.length);
        existing.push(row);
      }
    });
    if (existing.length) {
      items.getRange(2, 1, existing.length, ITEMS_HEADERS.length).setValues(existing);
      setCheckboxes_(items.getRange(2, IT.retired + 1, existing.length, 1));
    }

    // Seed: replaced every run, dated now (launch day)
    const seed = ss.getSheetByName(SHEETS.seed);
    if (seed.getLastRow() > 1) seed.getRange(2, 1, seed.getLastRow() - 1, SEED_HEADERS.length).clearContent();
    const now = new Date();
    if (result.seeds.length) {
      seed.getRange(2, 1, result.seeds.length, SEED_HEADERS.length)
        .setValues(result.seeds.map(s => [now, s.id, s.holder, '', '']));
    }

    syncAll_(true);

    const lines = [
      result.items.length + ' items imported.',
      result.issues.length + ' rows need fixing (highlighted red in "' + SHEETS.import + '").',
    ];
    if (result.kitProblems) {
      lines.push(result.kitProblems + ' kits mention a problem (orange on Status). Tidy their Kit text on Items.');
    }
    if (result.newHolders.length) {
      lines.push('', 'Added to Holders (check spellings, merge duplicates):');
      result.newHolders.forEach(h => lines.push('  ' + h.kind + ': ' + h.name));
    }
    lines.push('', 'Fix the red rows in Confluence import and run this again. It is safe to rerun.');
    ui.alert(lines.join('\n'));
  } finally {
    lock.releaseLock();
  }
}

/**
 * Pure mapping from a pasted table to items, seed rows, holders and issues.
 * holders: [{name, kind}] already on the Holders tab.
 */
function buildImport(headers, rows, config, holders) {
  const cols = {};
  const norm = headers.map(normalise_);
  for (const key of Object.keys(config.importColumns)) {
    const wanted = config.importColumns[key];
    if (!wanted) { cols[key] = -1; continue; }
    cols[key] = norm.indexOf(normalise_(wanted));
    // Fall back to a heading that starts with it, e.g. "Notes (colour)" for "Notes"
    if (cols[key] < 0) cols[key] = norm.findIndex(h => h.startsWith(normalise_(wanted)));
    if (cols[key] < 0 && key === 'serial') {
      return { error: 'Could not find the "' + wanted + '" column. Headings found: ' + headers.join(', ') +
        '\n\nEdit CONFIG.importColumns at the top of the script to match.' };
    }
  }
  const get = (row, key) => (cols[key] >= 0 ? clean_(row[cols[key]]) : '');

  const known = new Map(holders.map(h => [normalise_(h.name), h]));
  const newHolders = [];
  const addHolder = (name, kind) => {
    const k = normalise_(name);
    if (known.has(k)) return known.get(k).name;
    const h = { name: name, kind: kind };
    known.set(k, h);
    newHolders.push(h);
    return name;
  };
  const stateFor = text => {
    if (!text) return '';
    const hit = config.stateWords.find(([w]) => hasWord_(text, w));
    return hit ? hit[1] : '';
  };
  const isLocker = text => {
    if (!text) return false;
    const h = known.get(normalise_(text));
    if (h && h.kind === 'Locker') return true;
    return config.lockerWords.some(w => hasWord_(text, w));
  };

  const items = [], seeds = [], issues = [];
  const seen = new Set();
  let kitProblems = 0;
  rows.forEach((row, i) => {
    if (row.every(c => clean_(c) === '')) return;
    const id = get(row, 'serial');
    if (!id) { issues.push({ row: i, message: 'No serial ID' }); return; }
    if (seen.has(id)) { issues.push({ row: i, message: 'Duplicate serial ID ' + id }); return; }
    seen.add(id);

    const name = get(row, 'name');
    const location = get(row, 'location');
    let holder = stateFor(location) || stateFor(name);
    if (!holder && name) holder = isLocker(name) ? addHolder(name, 'Locker') : addHolder(name, 'Person');
    if (!holder && isLocker(location)) holder = addHolder(location, 'Locker');

    const kit = get(row, 'kit');
    if (kit && (config.kitProblemWords || []).some(w => hasWord_(kit, w))) kitProblems++;

    items.push({
      id: id,
      type: config.defaultType,
      model: get(row, 'model'),
      kit: kit,
      notes: get(row, 'notes'),
      history: get(row, 'history'),
      retired: holder === 'Retired',
    });
    if (holder) {
      seeds.push({ id: id, holder: holder });
    } else {
      issues.push({ row: i, message: 'Can\'t tell who has it: name is empty and location "' + location +
        '" is not a locker or state. Add a name, or add the location word to CONFIG.' });
    }
  });
  return { items: items, seeds: seeds, issues: issues, newHolders: newHolders, kitProblems: kitProblems };
}

// ---------------------------------------------------------------------------
// Sync: Items/Holders to the form dropdowns, and rebuild Status rows
// ---------------------------------------------------------------------------
// Menu entry. Public functions can be called from the borrower page (which runs
// as the owner for anyone), so this checks the caller is the owner or an admin.
function syncAll() {
  if (!isAdmin_(ss_(), currentEmail_())) throw new Error('Only the owner or an admin can sync.');
  syncAll_(false);
}

function syncAll_(quiet) {
  const ss = ss_();
  const form = getForm_();
  if (!form) { SpreadsheetApp.getUi().alert('Run Set up first.'); return; }
  const itemsSheet = ss.getSheetByName(SHEETS.items);
  const status = ss.getSheetByName(SHEETS.status);

  // Keep what the Status tab knows: holders (to auto-retire) and Last verified.
  const oldStatus = readTable_(status, STATUS_HEADERS.length);
  const lastVerified = new Map(oldStatus.map(r => [String(r[ST.id]), r[ST.lastVerified]]));
  const currentHolder = new Map(oldStatus.map(r => [String(r[ST.id]), r[ST.holder]]));

  // Anything logged as Retired gets ticked Retired on Items.
  const items = readTable_(itemsSheet, ITEMS_HEADERS.length);
  let changed = false;
  items.forEach(r => {
    if (r[IT.retired] !== true && currentHolder.get(String(r[IT.id])) === 'Retired') {
      r[IT.retired] = true;
      changed = true;
    }
  });
  if (changed) itemsSheet.getRange(2, 1, items.length, ITEMS_HEADERS.length).setValues(items);
  // Rows you add by hand on Items get a Retired checkbox too
  if (items.length) setCheckboxes_(itemsSheet.getRange(2, IT.retired + 1, itemsSheet.getLastRow() - 1, 1));

  // Form dropdowns: no retired items, no admin-only types, no admin-only states
  const onForm = items.filter(r => r[IT.retired] !== true && !isAdminOnlyType_(r[IT.type]))
    .map(r => String(r[IT.id]));
  const itemQ = form.getItemById(Number(prop_('itemQId'))).asListItem();
  itemQ.setChoiceValues(onForm.length ? onForm : ['(no items yet)']);

  const holderChoices = formHolderChoices_(readHolders_(ss));
  const holderQ = form.getItemById(Number(prop_('holderQId'))).asListItem();
  holderQ.setChoiceValues(holderChoices);

  // Status rows: one per item, retired ones kept (greyed by formatting)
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

  if (quiet !== true) {
    SpreadsheetApp.getUi().alert('Synced ' + onForm.length + ' items and ' +
      holderChoices.length + ' holder options to the form. Status has ' + n + ' rows.');
  }
}

function formHolderChoices_(holders) {
  const adminStates = new Set(ADMIN_STATES.map(normalise_));
  const byKind = k => holders.filter(h => h.kind === k && !adminStates.has(normalise_(h.name))).map(h => h.name);
  const people = byKind('Person').sort((a, b) => a.localeCompare(b));
  return unique_(byKind('Locker').concat(people, STATES));
}

function statusRow_(item, row, lastVerified) {
  const match = 'TO_TEXT(Log!$A$2:$A) = TO_TEXT($A' + row + ')';
  const moves = 'SORT(FILTER(Log!$B$2:$C, ' + match + '), 2, FALSE)';
  // Latest non-empty kit note, hidden once someone logs "Kit complete"
  const notes = 'SORT(FILTER(Log!$C$2:$D, ' + match + ', Log!$D$2:$D <> ""), 1, FALSE)';
  const cleared = CONFIG.kitClearedText.toLowerCase().replace(/"/g, '""');
  const out = [];
  out[ST.id] = String(item[IT.id]);
  out[ST.model] = item[IT.model];
  out[ST.kit] = item[IT.kit];
  out[ST.notes] = item[IT.notes];
  out[ST.holder] = '=IFERROR(INDEX(' + moves + ', 1, 1), "No record")';
  out[ST.since] = '=IFERROR(INDEX(' + moves + ', 1, 2), "")';
  out[ST.kitNote] = '=IFERROR(LET(f, ' + notes + ', n, TRIM(INDEX(f, 1, 2)), ' +
    'IF(LEFT(LOWER(n), ' + cleared.length + ') = "' + cleared + '", "", ' +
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
// opens the borrower page's search. Anything else opens the admin page.
function doGet(e) {
  const params = (e && e.parameter) || {};
  if (Object.prototype.hasOwnProperty.call(params, 'i')) {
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

/** History of one item, newest first. */
function getHistory(id) {
  const log = ss_().getSheetByName(SHEETS.log);
  if (log.getLastRow() < 2) return [];
  const range = log.getRange(2, 1, log.getLastRow() - 1, LOG_HEADERS.length);
  const raw = range.getValues();
  const shown = range.getDisplayValues();
  const out = [];
  raw.forEach((r, i) => {
    if (String(r[0]) !== String(id)) return;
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
    const id = clean_(move.id);
    const holder = clean_(move.holder);
    if (!id || !holder) throw new Error('Pick an item and who has it now.');
    if (!findItemRow_(ss, id)) throw new Error('No item ' + id + ' on the Items tab.');
    const valid = new Set(readHolders_(ss).map(h => normalise_(h.name)).concat(STATES.concat(ADMIN_STATES).map(normalise_)));
    if (!valid.has(normalise_(holder))) throw new Error('"' + holder + '" is not on the Holders tab.');
    appendAdminLog_(ss, id, holder, parseDay_(move.when), clean_(move.note));
    if (normalise_(holder) === 'retired') {
      SpreadsheetApp.flush();
      syncAll_(true);
    }
    return 'Logged: ' + id + ' is with ' + holder + '.';
  });
}

/** ids: array of item IDs seen in place. Stamps Last verified. */
function verifyItems(ids) {
  return withAdmin_(ss => {
    const status = ss.getSheetByName(SHEETS.status);
    if (status.getLastRow() < 2) return 'Nothing to verify.';
    const want = new Set(ids.map(String));
    const col = status.getRange(2, 1, status.getLastRow() - 1, 1).getValues();
    const stamps = status.getRange(2, COL_LAST_VERIFIED, col.length, 1);
    const values = stamps.getValues();
    const now = new Date();
    let n = 0;
    col.forEach((r, i) => { if (want.has(String(r[0]))) { values[i][0] = now; n++; } });
    stamps.setValues(values);
    return 'Verified ' + n + ' item' + (n === 1 ? '' : 's') + '.';
  });
}

/** item: {id, type, model, kit, notes, isNew, startHolder} */
function saveItem(item) {
  return withAdmin_(ss => {
    const id = clean_(item.id);
    if (!id) throw new Error('Serial ID is required.');
    const sheet = ss.getSheetByName(SHEETS.items);
    const rowNum = findItemRow_(ss, id);
    if (item.isNew && rowNum) throw new Error(id + ' already exists.');
    if (!item.isNew && !rowNum) throw new Error('No item ' + id + ' on the Items tab.');

    if (item.isNew) {
      const row = [];
      row[IT.id] = id;
      row[IT.type] = clean_(item.type) || CONFIG.defaultType;
      row[IT.model] = clean_(item.model);
      row[IT.kit] = clean_(item.kit);
      row[IT.notes] = clean_(item.notes);
      row[IT.history] = '';
      row[IT.retired] = false;
      const target = sheet.getLastRow() + 1;
      sheet.getRange(target, IT.id + 1).setNumberFormat('@');
      sheet.getRange(target, 1, 1, ITEMS_HEADERS.length).setValues([row]);
      if (clean_(item.startHolder)) appendAdminLog_(ss, id, clean_(item.startHolder), '', 'Added');
    } else {
      sheet.getRange(rowNum, IT.type + 1).setValue(clean_(item.type) || CONFIG.defaultType);
      sheet.getRange(rowNum, IT.model + 1, 1, 3).setValues([[clean_(item.model), clean_(item.kit), clean_(item.notes)]]);
    }
    SpreadsheetApp.flush();
    syncAll_(true);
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
  const name = backupNow_('manual');
  SpreadsheetApp.getUi().alert('Saved ' + name + ' in the "Laptop tracker backups" folder next to this sheet.');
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
    .map(r => [String(r[IT.id]), String(r[IT.model] || ''), labelUrl_(base, String(r[IT.id]))]);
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
  const moves = getHistory(id).slice(0, PAGE_HISTORY).map(h => ({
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
  const i = raw.findIndex(r => String(r[ST.id]) === String(id));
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
  const id = clean_(move && move.id);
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
  const canonical = holders.find(h => normalise_(h.name) === normalise_(holder));
  const when = parseDay_(move.when);
  if (when && when.getTime() > Date.now()) throw new Error('The move date can\'t be in the future.');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Someone else is saving right now. Try again in a moment.');
  try {
    const sheet = ss.getSheetByName(SHEETS.pageLog);
    const target = sheet.getLastRow() + 1;
    sheet.getRange(target, 2).setNumberFormat('@');
    sheet.getRange(target, 1, 1, PAGE_LOG_HEADERS.length).setValues([[
      new Date(), id, canonical ? canonical.name : holder, when || '',
      clean_(move.note).slice(0, 300), clean_(move.name).slice(0, 80),
    ]]);
  } finally {
    lock.releaseLock();
  }
  return { holder: canonical ? canonical.name : holder };
}

function showLinks() {
  const form = getForm_();
  if (!form) { SpreadsheetApp.getUi().alert('Run Set up first.'); return; }
  const ss = ss_();
  // ScriptApp.getService().getUrl() can't be trusted here: for the owner it
  // usually returns the test (/dev) URL, not the deployment. So the real /exec
  // URL is saved once with "Set admin page URL".
  const web = prop_('adminUrl') || '';
  const link = (label, url, missing) => '<b>' + label + '</b><br>' +
    (url ? '<a target="_blank" href="' + url + '">' + url + '</a>' : '<i>' + missing + '</i>') + '<br><br>';
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;font-size:13px;line-height:1.6">' +
    link('Form for borrowers', form.getPublishedUrl()) +
    link('Admin page (bookmark this)', web,
      'Not set yet. Copy the Web app URL from Deploy &gt; Manage deployments, then run Laptop tracker &gt; Set admin page URL.') +
    link('Sticker address (printed on every QR)', prop_('stickerBase') || '',
      'Not set yet: Laptop tracker &gt; Set sticker address.') +
    link('Edit the form', form.getEditUrl()) +
    link('This sheet (share as view-only with the team)', ss.getUrl()) +
    '</div>').setWidth(620).setHeight(340);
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

function getForm_() {
  const id = prop_('formId');
  if (!id) return null;
  try { return FormApp.openById(id); } catch (e) { return null; }
}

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
    .setValues([[new Date(), id, holder, when || '', note || '', currentEmail_()]]);
}

function findItemRow_(ss, id) {
  const sheet = ss.getSheetByName(SHEETS.items);
  if (sheet.getLastRow() < 2) return 0;
  const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
  const i = ids.findIndex(r => String(r[0]).trim() === String(id));
  return i < 0 ? 0 : i + 2;
}

function parseDay_(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : '';
}

function isAdminOnlyType_(type) {
  return CONFIG.adminOnlyTypes.map(normalise_).indexOf(normalise_(type)) >= 0;
}

function findResponseSheet_(ss, form) {
  const id = form.getId();
  return ss.getSheets().find(s => {
    const url = s.getFormUrl();
    return url && url.indexOf(id) >= 0;
  }) || null;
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

// Words match at the start of a word, so "rma" doesn't match "Norman".
function hasWord_(text, word) {
  return new RegExp('(^|[^a-z0-9])' + word.toLowerCase().replace(/[.*+?^${}()|[\]\\]/g, '\\$&'))
    .test(String(text).toLowerCase());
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
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// Lets the pure logic be tested outside Apps Script.
if (typeof module !== 'undefined') {
  module.exports = { buildImport, CONFIG, statusRow_, colLetter_, formHolderChoices_, LOG_FORMULA_ };
}
