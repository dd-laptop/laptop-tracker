'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadCode, addForm } = require('./fake-gas');

const OWNER = 'owner@example.com';
const ADMIN = 'admin@example.com';
const D = (s) => new Date(s);

/** A sheet laid out the way Set up leaves it, with a few items. */
function fixture(opts) {
  const env = loadCode(opts);
  const { api, ss } = env;
  ss.addSheet('Items', [api.ITEMS_HEADERS,
    ['PF69N3H1', 'Laptop', 'Lenovo ThinkPad P16 Gen 3', 'Mouse, Charger', '', '', false],
    ['7H6LX33', 'Laptop', 'Dell Precision 7740', 'Bag', 'Internet laptop', 'Returned by Jason', false],
    ['S65VNE0R325798', 'SSD', 'Samsung 1TB', '', 'In 7H6LX33', '', false],
    ['OLD1', 'Laptop', 'ThinkPad T480', '', '', '', true],
  ]);
  ss.addSheet('Holders', [['Name', 'Kind'],
    ['Lee Jun Hong Eric', 'Person'], ['Melissa', 'Person'], ['Tang Zhi Wei', 'Person'],
    ['Lvl 3 Lab', 'Locker'], ['Lvl 12 Lab', 'Locker'],
    ['Out for repair', 'State'], ['Missing', 'State'], ['Retired', 'State'], ['In a laptop', 'State'],
  ]);
  // What the Status formulas would show
  ss.addSheet('Status', [api.STATUS_HEADERS,
    ['PF69N3H1', 'Lenovo ThinkPad P16 Gen 3', 'Mouse, Charger', '', 'Lee Jun Hong Eric', D('2026-12-14T10:00:00'), '', false, ''],
    ['7H6LX33', 'Dell Precision 7740', 'Bag', 'Internet laptop', 'Lvl 3 Lab', D('2026-12-07T00:47:00'), 'charger missing (8 Dec)', false, D('2026-12-10T09:00:00')],
    ['S65VNE0R325798', 'Samsung 1TB', '', 'In 7H6LX33', 'In a laptop', D('2026-12-07T00:47:00'), '', false, ''],
    ['OLD1', 'ThinkPad T480', '', '', 'Retired', D('2026-01-01T09:00:00'), '', false, ''],
  ]);
  // What the Log formula would show: Item, Holder, Effective, Kit note, Source, By
  const logRows = [api.LOG_HEADERS,
    ['PF69N3H1', 'Lvl 3 Lab', D('2026-12-07T00:47:00'), '', 'Import', ''],
    ['7H6LX33', 'Lvl 3 Lab', D('2026-12-07T00:47:00'), '', 'Import', ''],
    ['7H6LX33', 'Lvl 3 Lab', D('2026-12-08T12:00:00'), 'charger missing', 'Admin', ADMIN],
    ['PF69N3H1', 'Lee Jun Hong Eric', D('2026-12-14T10:00:00'), '', 'Page', 'Lee Jun Hong Eric'],
  ];
  for (let i = 0; i < 12; i++) logRows.push(['7H6LX33', i % 2 ? 'Melissa' : 'Lvl 3 Lab', D(`2026-11-${String(i + 1).padStart(2, '0')}T09:00:00`), '', 'Page', 'Melissa']);
  ss.addSheet('Log', logRows);
  ss.addSheet('Page log', [api.PAGE_LOG_HEADERS]);
  ss.addSheet('Admin log', [api.ADMIN_LOG_HEADERS]);
  ss.addSheet('Settings', [['Admin emails'], [ADMIN]]);
  ss.addSheet('Seed', [['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Anything missing or damaged?']]);
  return env;
}

const lastRow = (ss, tab) => { const s = ss.getSheetByName(tab); return s.data[s.getLastRow() - 1]; };

// ---------------------------------------------------------------------------
test('getBorrowView: a known item comes back with holder, kit note and at most 10 moves, newest first', () => {
  const { api } = fixture({ user: '' });
  const v = api.getBorrowView('7H6LX33');
  assert.equal(v.item.id, '7H6LX33');
  assert.equal(v.item.holder, 'Lvl 3 Lab');
  assert.equal(v.item.kitNote, 'charger missing (8 Dec)');
  assert.equal(v.item.retired, false);
  assert.equal(v.item.adminOnly, false);
  assert.equal(v.moves.length, 10);
  for (let i = 1; i < v.moves.length; i++) assert.ok(v.moves[i - 1].t >= v.moves[i].t, 'moves sorted newest first');
  assert.deepEqual([...v.states], ['Out for repair']);
  assert.ok(v.people.includes('Melissa') && v.lockers.includes('Lvl 3 Lab'));
});

test('getBorrowView: never exposes admin emails or the "By" column to borrowers', () => {
  const { api } = fixture({ user: '' });
  const json = JSON.stringify(api.getBorrowView('7H6LX33'));
  assert.ok(!json.includes(ADMIN), 'admin email leaked');
  assert.ok(!json.includes('"by"'), 'by field leaked');
});

test('getBorrowView: unknown or blank serial returns the search list, without retired items or SSDs', () => {
  const { api } = fixture({ user: '' });
  for (const id of ['', 'NOPE123', '   ']) {
    const v = api.getBorrowView(id);
    assert.equal(v.item, null);
    const ids = v.list.map(x => x.id);
    assert.deepEqual(ids, ['PF69N3H1', '7H6LX33']);
    assert.equal(v.list.find(x => x.id === 'PF69N3H1').holder, 'Lee Jun Hong Eric');
  }
  assert.equal(api.getBorrowView('NOPE123').notFound, 'NOPE123');
});

test('getBorrowView: retired items and SSDs are flagged so the page offers no actions', () => {
  const { api } = fixture({ user: '' });
  assert.equal(api.getBorrowView('OLD1').item.retired, true);
  assert.equal(api.getBorrowView('S65VNE0R325798').item.adminOnly, true);
});

// ---------------------------------------------------------------------------
test('logFromPage: logs a move to a person, with the canonical spelling of their name', () => {
  const { api, ss } = fixture({ user: '' });
  const res = api.logFromPage({ id: 'PF69N3H1', holder: '  tang zhi wei ', when: '', note: '', name: 'Tang Zhi Wei' });
  assert.equal(res.holder, 'Tang Zhi Wei');
  const row = lastRow(ss, 'Page log');
  assert.ok(row[0] instanceof Date);
  assert.deepEqual(row.slice(1), ['PF69N3H1', 'Tang Zhi Wei', '', '', 'Tang Zhi Wei']);
});

test('logFromPage: returning to a locker, with a past date and a kit note', () => {
  const { api, ss } = fixture({ user: '' });
  api.logFromPage({ id: '7H6LX33', holder: 'Lvl 12 Lab', when: '2026-12-01', note: 'charger missing', name: '' });
  const row = lastRow(ss, 'Page log');
  assert.equal(row[2], 'Lvl 12 Lab');
  assert.ok(row[3] instanceof Date && row[3].getFullYear() === 2026 && row[3].getMonth() === 11 && row[3].getDate() === 1);
  assert.equal(row[4], 'charger missing');
});

test('logFromPage: borrowers may mark Out for repair but not Missing, Retired or In a laptop', () => {
  const { api } = fixture({ user: '' });
  assert.equal(api.logFromPage({ id: 'PF69N3H1', holder: 'Out for repair' }).holder, 'Out for repair');
  for (const h of ['Missing', 'Retired', 'In a laptop']) {
    assert.throws(() => api.logFromPage({ id: 'PF69N3H1', holder: h }), /isn't on the list/, h);
  }
});

test('logFromPage: rejects bad input with a clear message and writes nothing', () => {
  const { api, ss } = fixture({ user: '' });
  const cases = [
    [{ id: '', holder: 'Melissa' }, /Choose who has it now/],
    [{ id: 'PF69N3H1', holder: '' }, /Choose who has it now/],
    [{ id: 'NOPE', holder: 'Melissa' }, /no item NOPE/],
    [{ id: 'PF69N3H1', holder: 'Someone New' }, /isn't on the list/],
    [{ id: 'OLD1', holder: 'Melissa' }, /retired/],
    [{ id: 'S65VNE0R325798', holder: 'Melissa' }, /Only admins move SSDs/],
    [{ id: 'PF69N3H1', holder: 'Melissa', when: '2999-01-01' }, /future/],
    [null, /Choose who has it now/],
  ];
  for (const [move, re] of cases) assert.throws(() => api.logFromPage(move), re, JSON.stringify(move));
  assert.equal(ss.getSheetByName('Page log').getLastRow(), 1, 'nothing written');
});

test('logFromPage: caps note and name length so the page cannot flood the sheet', () => {
  const { api, ss } = fixture({ user: '' });
  api.logFromPage({ id: 'PF69N3H1', holder: 'Melissa', note: 'x'.repeat(1000), name: 'y'.repeat(500) });
  const row = lastRow(ss, 'Page log');
  assert.equal(row[4].length, 300);
  assert.equal(row[5].length, 80);
});

test('logFromPage: a malformed date is ignored, not stored', () => {
  const { api, ss } = fixture({ user: '' });
  api.logFromPage({ id: 'PF69N3H1', holder: 'Melissa', when: '01/12/2026' });
  assert.equal(lastRow(ss, 'Page log')[3], '');
});

test('logFromPage: releases the lock even when the write fails', () => {
  const { api, ss, state } = fixture({ user: '' });
  ss.deleteSheet(ss.getSheetByName('Page log'));
  assert.throws(() => api.logFromPage({ id: 'PF69N3H1', holder: 'Melissa' }));
  assert.equal(state.locked, false);
});

// ---------------------------------------------------------------------------
test('admin actions: refused for anyone not on the Settings tab', () => {
  for (const user of ['', 'stranger@example.com']) {
    const { api, ss } = fixture({ user });
    assert.throws(() => api.logMove({ id: 'PF69N3H1', holder: 'Melissa' }), /not on the Settings tab/);
    assert.throws(() => api.verifyItems(['PF69N3H1']), /not on the Settings tab/);
    assert.throws(() => api.saveItem({ id: 'NEW1', isNew: true }), /not on the Settings tab/);
    assert.equal(ss.getSheetByName('Admin log').getLastRow(), 1);
  }
});

test('getAdminData: flags the owner and listed admins only', () => {
  assert.equal(fixture({ user: OWNER }).api.getAdminData().isAdmin, true);
  assert.equal(fixture({ user: ADMIN.toUpperCase() }).api.getAdminData().isAdmin, true);
  assert.equal(fixture({ user: 'stranger@example.com' }).api.getAdminData().isAdmin, false);
  assert.equal(fixture({ user: '' }).api.getAdminData().isAdmin, false);
});

test('logMove: an admin can use admin-only states and the move is recorded with their email', () => {
  const { api, ss } = fixture({ user: ADMIN });
  api.logMove({ id: 'S65VNE0R325798', holder: 'In a laptop', when: '', note: 'moved to 7H6LX33' });
  const row = lastRow(ss, 'Admin log');
  assert.deepEqual(row.slice(1), ['S65VNE0R325798', 'In a laptop', '', 'moved to 7H6LX33', ADMIN]);
  assert.throws(() => api.logMove({ id: 'PF69N3H1', holder: 'Nobody' }), /not on the Holders tab/);
  assert.throws(() => api.logMove({ id: 'NOPE', holder: 'Melissa' }), /No item NOPE/);
});

test('verifyItems: stamps Last verified for exactly the listed items', () => {
  const { api, ss } = fixture({ user: ADMIN });
  const before = ss.getSheetByName('Status').data.map(r => r[8]);
  assert.match(api.verifyItems(['PF69N3H1', 'S65VNE0R325798', 'NOT-THERE']), /Verified 2 items/);
  const after = ss.getSheetByName('Status').data.map(r => r[8]);
  assert.ok(after[1] instanceof Date && after[3] instanceof Date);
  assert.equal(after[2], before[2], '7H6LX33 untouched');
  assert.equal(after[4], before[4], 'OLD1 untouched');
});

test('saveItem: adds a new item with a starting holder, rejects duplicates, edits existing details', () => {
  const { api, ss } = fixture({ user: ADMIN });
  api.saveItem({ isNew: true, id: ' NEW-01 ', type: 'Laptop', model: 'HP 840', kit: 'Charger', notes: '', startHolder: 'Lvl 3 Lab' });
  const items = ss.getSheetByName('Items').data;
  assert.deepEqual(items[items.length - 1], ['NEW-01', 'Laptop', 'HP 840', 'Charger', '', '', false]);
  assert.deepEqual(lastRow(ss, 'Admin log').slice(1, 3), ['NEW-01', 'Lvl 3 Lab']);
  assert.throws(() => api.saveItem({ isNew: true, id: 'NEW-01' }), /already exists/);
  assert.throws(() => api.saveItem({ isNew: true, id: '  ' }), /Serial ID is required/);

  api.saveItem({ id: 'PF69N3H1', type: 'Laptop', model: 'Lenovo P16', kit: 'Mouse', notes: 'Demo unit' });
  const edited = ss.getSheetByName('Items').data[1];
  assert.deepEqual(edited.slice(0, 5), ['PF69N3H1', 'Laptop', 'Lenovo P16', 'Mouse', 'Demo unit']);
  assert.throws(() => api.saveItem({ id: 'NOPE' }), /No item NOPE/);
});

test('saveItem rebuilds Status: one row per item, formulas pointing at their own row, Last verified kept', () => {
  const { api, ss } = fixture({ user: ADMIN });
  api.saveItem({ isNew: true, id: 'NEW-02', type: 'Accessory', model: 'Dock' });
  const status = ss.getSheetByName('Status').data;
  const ids = status.slice(1).filter(r => r[0]).map(r => r[0]);
  assert.deepEqual(ids, ['PF69N3H1', '7H6LX33', 'S65VNE0R325798', 'OLD1', 'NEW-02']);
  status.slice(1, 6).forEach((r, i) => {
    assert.match(r[4], new RegExp('\\$A' + (i + 2) + '\\)'), 'holder formula for row ' + (i + 2));
    assert.match(r[5], new RegExp('\\$A' + (i + 2) + '\\)'));
  });
  assert.ok(status[2][8] instanceof Date, 'Last verified kept for 7H6LX33');
});

// ---------------------------------------------------------------------------
test('retireGoogleForm_: copies every response, closes and unlinks the form, deletes the old tabs', () => {
  const { api, ss, state, scriptProps, docProps } = fixture({ user: OWNER, docProps: { formId: 'F1', itemQId: '1', holderQId: '2', kitQId: '3' } });
  const form = addForm(state, 'F1');
  ss.addSheet('Responses', [['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Anything missing or damaged?'],
    [D('2026-12-13T17:52:51'), 'PF69N3H1', 'Lee Jun Hong Eric', '', ''],
    [D('2026-12-14T09:00:00'), '7H6LX33', 'Lvl 3 Lab', D('2026-12-13T00:00:00'), 'no mouse'],
    ['', '', '', '', ''],
  ]);
  ss.addSheet('Confluence import', [['No', 'Model']]);
  ss.addSheet('README', [['LAPTOP TRACKER: SETUP GUIDE']]);

  const res = api.retireGoogleForm_(ss);
  assert.equal(res.moved, 2);
  assert.deepEqual([...res.removedTabs].sort(), ['Confluence import', 'README', 'Responses']);
  const page = ss.getSheetByName('Page log').data.slice(1);
  assert.deepEqual(page.map(r => r.slice(1)), [
    ['PF69N3H1', 'Lee Jun Hong Eric', '', '', '(Google Form)'],
    ['7H6LX33', 'Lvl 3 Lab', D('2026-12-13T00:00:00'), 'no mouse', '(Google Form)'],
  ]);
  assert.equal(page[0][0].getTime(), D('2026-12-13T17:52:51').getTime(), 'original timestamp kept');
  assert.equal(form.accepting, false);
  assert.equal(form.linked, false);
  assert.match(form.closedMessage, /Scan the QR sticker/);
  for (const k of ['formId', 'itemQId', 'holderQId', 'kitQId']) {
    assert.equal(scriptProps.getProperty(k), null, k);
    assert.equal(docProps.getProperty(k), null, k);
  }
  assert.equal(scriptProps.getProperty('retiredFormId'), 'F1');
  for (const t of ['Responses', 'Confluence import', 'README']) assert.equal(ss.getSheetByName(t), null, t);
  for (const t of ['Items', 'Status', 'Holders', 'Page log', 'Admin log', 'Seed', 'Settings', 'Log']) assert.ok(ss.getSheetByName(t), t + ' kept');

  // Second run: nothing left to do, nothing duplicated
  assert.equal(api.retireGoogleForm_(ss), null);
  assert.equal(ss.getSheetByName('Page log').getLastRow(), 3);
});

test('retireGoogleForm_: works when the form was already deleted in Drive', () => {
  const { api, ss, scriptProps } = fixture({ user: OWNER, scriptProps: { formId: 'GONE' } });
  ss.addSheet('Responses', [['Timestamp', 'Item', 'Who', 'When', 'Note'], [D('2026-12-13T10:00:00'), 'PF69N3H1', 'Melissa', '', '']]);
  const res = api.retireGoogleForm_(ss);
  assert.equal(res.moved, 1);
  assert.equal(scriptProps.getProperty('formId'), null);
});

test('retireGoogleForm_: does nothing on a sheet that never had a form', () => {
  const { api, ss } = fixture({ user: OWNER });
  assert.equal(api.retireGoogleForm_(ss), null);
  assert.equal(ss.getSheetByName('Page log').getLastRow(), 1);
});

// ---------------------------------------------------------------------------
test('doGet: sticker links open the borrower page, everything else the admin page', () => {
  const { api } = fixture();
  assert.equal(api.doGet({ parameter: { i: 'PF69N3H1' } }).file, 'Borrow');
  assert.equal(api.doGet({ parameter: { i: '' } }).file, 'Borrow');
  assert.equal(api.doGet({ parameter: {} }).file, 'Admin');
  assert.equal(api.doGet(undefined).file, 'Admin');
});

test('dailyBackup: ignored unless called by its own trigger', () => {
  const { api, state } = fixture();
  // Would throw (network disabled) if it actually tried to back up
  api.dailyBackup();
  api.dailyBackup({ triggerUid: 'made-up' });
  state.triggers.push({ getUniqueId: () => 'real', getHandlerFunction: () => 'dailyBackup' });
  assert.throws(() => api.dailyBackup({ triggerUid: 'real' }), /DriveApp|getFileById|network/);
});

test('Log formula: reads only tabs that still exist, and no longer the Google Form', () => {
  const { api } = fixture();
  const f = api.LOG_FORMULA_;
  assert.ok(!/Responses/.test(f), 'still reads Responses');
  for (const tab of ['Seed!', "'Admin log'!", "'Page log'!"]) assert.ok(f.includes(tab), tab);
  assert.equal((f.match(/\(/g) || []).length, (f.match(/\)/g) || []).length, 'balanced parentheses');
  assert.equal((f.match(/HSTACK\(/g) || []).length, 3);
  // each HSTACK has 6 columns, matching LOG_HEADERS
  let from = 0, seen = 0;
  while ((from = f.indexOf('HSTACK(', from)) >= 0) {
    let i = from + 'HSTACK('.length, depth = 0, commas = 0;
    for (; i < f.length; i++) {
      const ch = f[i];
      if (ch === '"') { i = f.indexOf('"', i + 1); continue; }
      if (ch === '(') depth++;
      else if (ch === ')') { if (depth === 0) break; depth--; }
      else if (ch === ',' && depth === 0) commas++;
    }
    assert.equal(commas + 1, api.LOG_HEADERS.length, f.slice(from, i + 1));
    from = i; seen++;
  }
  assert.equal(seen, 3);
});

test('labelUrl_: serials with spaces and semicolons survive the round trip', () => {
  const { api } = fixture();
  const url = api.labelUrl_('https://dd-laptop.github.io/laptop-tracker/', 'CN-0FYYTT; (2NJM3P3)');
  assert.equal(url, 'https://dd-laptop.github.io/laptop-tracker/?i=CN-0FYYTT%3B%20(2NJM3P3)');
  assert.equal(new URL(url).searchParams.get('i'), 'CN-0FYYTT; (2NJM3P3)');
  assert.equal(api.labelUrl_('https://x.test/?a=1', ''), 'https://x.test/?a=1&i=');
});

test('No leftovers of the Google Form or Confluence import in the public API', () => {
  const { globals } = fixture();
  for (const name of ['syncAll', 'importFromConfluence', 'buildImport', 'exportForStickers', 'getForm_', 'formHolderChoices_']) {
    assert.equal(typeof globals[name], 'undefined', name + ' still defined');
  }
});
