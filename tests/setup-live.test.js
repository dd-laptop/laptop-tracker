'use strict';
// Reviewer 2: bugs in the one-time Set up run on live-shaped data.
const test = require('node:test');
const assert = require('node:assert/strict');
const { OWNER, ADMIN, D, fixture, addForm } = require('./fixture');

const LA = 'America/Los_Angeles';
function liveEnv(opts) {
  opts = opts || {};
  const env = fixture({ user: OWNER, scriptProps: { formId: 'F1', itemQId: '1', holderQId: '2', kitQId: '3' } });
  if (opts.form !== false) addForm(env.state, 'F1');
  env.ss.tz = LA;
  // Live sheet: Responses 1 row, Page log 1 row, Admin log 2 rows (all written in LA time)
  env.ss.addSheet('Responses', [['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Anything missing or damaged?'],
    [D('2026-12-13T01:52:51Z'), 'PF00A0B1', 'Morgan', '', '']]);
  env.ss.getSheetByName('Page log').data.push([D('2026-12-12T02:00:00Z'), '7A6BC33', 'Morgan', '', '', 'Morgan']);
  env.ss.getSheetByName('Admin log').data.push([D('2026-12-11T02:00:00Z'), '7A6BC33', 'Lab A', '', '', ADMIN]);
  env.ss.getSheetByName('Admin log').data.push([D('2026-12-11T03:00:00Z'), 'PF00A0B1', 'Lab A', '', '', ADMIN]);
  env.globals.DriveApp = {
    getFileById: () => ({ getParents: () => ({ hasNext: () => false }), isTrashed: () => !!opts.trashed }),
    getRootFolder: () => ({ getFoldersByName: () => ({ hasNext: () => true, next: () => ({ createFile: () => {}, getFiles: () => ({ hasNext: () => false }) }) }) }),
  };
  env.globals.UrlFetchApp.fetch = () => ({ getBlob: () => ({ setName: () => ({}) }) });
  env.globals.ScriptApp.newTrigger = name => { const b = { forSpreadsheet: () => b, onEdit: () => b, timeBased: () => b, everyDays: () => b, atHour: () => b,
    create: () => { env.state.triggers.push({ getHandlerFunction: () => name, getUniqueId: () => name }); return b; } }; return b; };
  return env;
}
const formCopies = env => env.ss.getSheetByName('Page log').data.slice(1).filter(r => r[5] === '(Google Form)');

// BUG 1a: Responses tab survives run 1 (deleteSheet refused, e.g. Sheets still sees the form link);
// run 1 also switched the time zone, so on run 2 the Responses timestamps read 16 h off and the
// dedup key no longer matches: the form entry is copied a second time, with a wrong time.
test('rerun after the Responses tab could not be deleted does not duplicate form entries', () => {
  const env = liveEnv();
  const realDelete = env.ss.deleteSheet.bind(env.ss);
  let refuse = true;
  env.ss.deleteSheet = sh => { if (sh.name === 'Responses' && refuse) throw new Error('This sheet is linked to a form'); return realDelete(sh); };
  env.globals.setup();
  assert.equal(formCopies(env).length, 1);
  refuse = false;
  env.globals.setup();
  const copies = formCopies(env);
  assert.equal(copies.length, 1, 'form entry copied twice: ' + copies.map(r => r[0].toISOString()).join(', '));
});

// BUG 1b: same, via the "form can't be opened" path (owner lost access / form permanently deleted).
test('rerun after the form could not be opened does not duplicate form entries', () => {
  const env = liveEnv({ form: false });            // FormApp.openById throws, Drive says not trashed
  env.globals.setup();
  assert.equal(formCopies(env).length, 1);
  assert.ok(env.ss.getSheetByName('Responses'), 'Responses kept for a later run, as designed');
  env.globals.setup();
  assert.equal(formCopies(env).length, 1, 'form entry copied twice after the time zone switch');
});

// BUG 2: setup holds no script lock, so a borrower saving while setup runs is not serialised.
// (a) a Page log row written between fixTimeZone_'s read and setSpreadsheetTimeZone is shifted 16 h.
test('a borrower move logged while Set up switches the time zone keeps its real time', () => {
  const env = liveEnv();
  const real = env.ss.setSpreadsheetTimeZone.bind(env.ss);
  let at = null;
  env.ss.setSpreadsheetTimeZone = tz => {
    // a borrower request lands now (borrower deployment runs concurrently, as the owner)
    try { env.globals.logFromPage({ id: '7A6BC33', holder: 'Taylor Example', name: 'Taylor Example' }); at = Date.now(); } catch (e) { /* refused: fine */ }
    return real(tz);
  };
  env.globals.setup();
  if (at === null) return; // the borrower was refused (lock held): correct
  const row = env.ss.getSheetByName('Page log').data.find(r => r[2] === 'Taylor Example');
  assert.ok(Math.abs(row[0].getTime() - at) < 60000, 'timestamp off by ' + (row[0].getTime() - at) / 3600000 + ' h');
});

// (b) a borrower row written between retireGoogleForm_'s getLastRow() and its setValues() is overwritten.
test('a borrower move logged while Set up copies the form entries is not overwritten', () => {
  const env = liveEnv();
  const pageLog = env.ss.getSheetByName('Page log');
  const realGetRange = pageLog.getRange.bind(pageLog);
  let injected = false;
  pageLog.getRange = function (a, b, c, d) {
    // retire's first call after computing target: getRange(target, 2, n, 2).setNumberFormat('@')
    if (!injected && typeof a === 'number' && b === 2 && c === 1 && d === 2 && env.ss.getSheetByName('Responses')) {
      injected = true;
      // Real Apps Script makes this call wait for the lock; the fake can't block,
      // so the borrower gets the "try again" message instead of a lost row.
      try { env.globals.logFromPage({ id: '7A6BC33', holder: 'Taylor Example', name: 'Taylor Example' }); } catch (e) { refused = e.message; }
    }
    return realGetRange(a, b, c, d);
  };
  let refused = null;
  env.globals.setup();
  assert.ok(injected);
  assert.match(refused || '', /Someone else is saving right now/, 'the borrower is told to retry, not silently dropped');
  assert.equal(formCopies(env).length, 1);
  assert.equal(env.state.locked, false, 'lock released after setup');
  env.globals.logFromPage({ id: '7A6BC33', holder: 'Taylor Example', name: 'Taylor Example' });
  assert.equal(pageLog.data.filter(r => r[2] === 'Taylor Example').length, 1, 'the retry lands');
  assert.equal(formCopies(env).length, 1, 'and does not disturb the copied entry');
});

// BUG 3: fixTimeZone_ changes the zone before writing back, and keeps the originals only in memory.
// If a write fails (quota/timeout/protection), the zone is already Singapore and a rerun returns
// early (from === to), so the unconverted columns stay 16 h off for good.
test('an interrupted time zone conversion can be finished by rerunning Set up', () => {
  const env = liveEnv();
  const admin = env.ss.getSheetByName('Admin log');
  const stamp = admin.data[1][0].getTime();
  const realGetRange = admin.getRange.bind(admin);
  let fail = true;
  admin.getRange = function (...args) {
    const r = realGetRange(...args);
    if (args[0] === 2 && args[1] === 1 && args[3] === 1) {
      const realSet = r.setValues.bind(r);
      r.setValues = v => { if (fail && env.ss.tz === 'Asia/Singapore') throw new Error('Service Spreadsheets timed out'); return realSet(v); };
    }
    return r;
  };
  assert.throws(() => env.globals.setup());
  fail = false;
  env.globals.setup();
  assert.equal(admin.data[1][0].getTime(), stamp, 'Admin log timestamp permanently shifted by ' + (admin.data[1][0].getTime() - stamp) / 3600000 + ' h');
});
