// A small in-memory stand-in for the Apps Script services Code.js uses, so the
// real server code can run under Node. It models values only: formulas are
// stored as text and never evaluated, so tests put computed values (what the
// Status and Log formulas would show) straight into those tabs.
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

function colToNum(letters) {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function pad(n) { return String(n).padStart(2, '0'); }

// Wall-clock parts of an instant in a time zone, and the reverse.
function partsIn(date, tz) {
  const f = new Intl.DateTimeFormat('en-US', { timeZone: tz, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' });
  const o = {};
  f.formatToParts(date).forEach(p => { if (p.type !== 'literal') o[p.type] = Number(p.value); });
  return { y: o.year, mo: o.month, d: o.day, h: o.hour, mi: o.minute, s: o.second, ms: date.getUTCMilliseconds() };
}
function instantFor(p, tz) {
  // Find the instant whose wall clock in tz equals p (two passes handle DST edges)
  let guess = Date.UTC(p.y, p.mo - 1, p.d, p.h || 0, p.mi || 0, p.s || 0, p.ms || 0);
  for (let i = 0; i < 2; i++) {
    const q = partsIn(new Date(guess), tz);
    const seen = Date.UTC(q.y, q.mo - 1, q.d, q.h, q.mi, q.s, p.ms || 0);
    guess += Date.UTC(p.y, p.mo - 1, p.d, p.h || 0, p.mi || 0, p.s || 0, p.ms || 0) - seen;
  }
  return new Date(guess);
}
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
function display(v) {
  if (v instanceof Date) return v.getDate() + ' ' + MONTHS[v.getMonth()] + ' ' + v.getFullYear() + ' ' + v.getHours() + ':' + pad(v.getMinutes());
  if (v === true) return 'TRUE';
  if (v === false) return 'FALSE';
  return v == null ? '' : String(v);
}

class FakeRange {
  constructor(sheet, row, col, numRows, numCols) {
    Object.assign(this, { sheet, row, col, numRows, numCols });
  }
  _cells(fn) {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const line = [];
      for (let c = 0; c < this.numCols; c++) line.push(fn(this.row + r, this.col + c));
      out.push(line);
    }
    return out;
  }
  getValues() { return this._cells((r, c) => this.sheet._get(r, c)); }
  getDisplayValues() { return this._cells((r, c) => display(this.sheet._get(r, c))); }
  getValue() { return this.sheet._get(this.row, this.col); }
  setValues(values) {
    if (values.length !== this.numRows || values.some(v => v.length !== this.numCols)) {
      throw new Error(`setValues size mismatch on ${this.sheet.name}: range ${this.numRows}x${this.numCols}, data ${values.length}x${values[0] && values[0].length}`);
    }
    values.forEach((line, r) => line.forEach((v, c) => this.sheet._set(this.row + r, this.col + c, v)));
    return this;
  }
  setValue(v) { this.sheet._set(this.row, this.col, v); return this; }
  setFormula(f) { this.sheet._set(this.row, this.col, f); return this; }
  clearContent() { this._cells((r, c) => this.sheet._set(r, c, '')); return this; }
  clear() { return this.clearContent(); }
  clearDataValidations() { return this; }
  removeCheckboxes() { return this; }
  setNumberFormat() { return this; }
  setDataValidation() { return this; }
  setFontWeight() { return this; }
  setBackground() { return this; }
  getRow() { return this.row; }
  getColumn() { return this.col; }
  getNumRows() { return this.numRows; }
  getNumColumns() { return this.numCols; }
  getSheet() { return this.sheet; }
}

class FakeSheet {
  constructor(ss, name, rows) {
    this.ss = ss;
    this.name = name;
    this.data = (rows || []).map(r => r.slice());
    this.maxRows = Math.max(1000, this.data.length);
    this.maxCols = 26;
    this.hidden = false;
    this.formulas = new Set();
  }
  _get(r, c) { const row = this.data[r - 1]; return row && row[c - 1] !== undefined ? row[c - 1] : ''; }
  _set(r, c, v) {
    while (this.data.length < r) this.data.push([]);
    const row = this.data[r - 1];
    while (row.length < c) row.push('');
    const key = r + ',' + c;
    // Like Sheets: a string starting with '=' becomes a formula; a leading
    // apostrophe forces plain text and is not stored.
    if (typeof v === 'string' && v.startsWith("'")) { v = v.slice(1); this.formulas.delete(key); }
    else if (typeof v === 'string' && v.startsWith('=')) this.formulas.add(key);
    else this.formulas.delete(key);
    row[c - 1] = v;
    if (r > this.maxRows) this.maxRows = r;
  }
  isFormula(r, c) { return this.formulas.has(r + ',' + c); }
  getName() { return this.name; }
  setName(n) { this.name = n; return this; }
  getLastRow() {
    for (let i = this.data.length; i > 0; i--) {
      if (this.data[i - 1].some(v => v !== '' && v !== null && v !== undefined)) return i;
    }
    return 0;
  }
  getLastColumn() { return this.data.reduce((m, r) => Math.max(m, r.length), 0); }
  getMaxRows() { return this.maxRows; }
  getMaxColumns() { return this.maxCols; }
  getRange(a, b, c, d) {
    if (typeof a === 'string') {
      const m = a.match(/^([A-Z]+)(\d*)(?::([A-Z]+)(\d*))?$/);
      if (!m) throw new Error('Unsupported A1 range ' + a);
      const c1 = colToNum(m[1]), r1 = m[2] ? Number(m[2]) : 1;
      const c2 = m[3] ? colToNum(m[3]) : c1;
      const r2 = m[4] ? Number(m[4]) : (m[3] || !m[2] ? this.maxRows : r1);
      return new FakeRange(this, r1, c1, r2 - r1 + 1, c2 - c1 + 1);
    }
    return new FakeRange(this, a, b, c || 1, d || 1);
  }
  getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
  getProtections() { return []; }
  protect() {
    const p = { setDescription: () => p, addEditor: () => p, addEditors: () => p, removeEditors: () => p,
      getEditors: () => [], canDomainEdit: () => false, setDomainEdit: () => p, setUnprotectedRanges: () => p, remove: () => {} };
    return p;
  }
  setFrozenRows() { return this; }
  setColumnWidth() { return this; }
  hideSheet() { this.hidden = true; return this; }
  clear() { this.data = []; this.formulas = new Set(); return this; }
  setConditionalFormatRules() { return this; }
  getFormUrl() { return null; }
}

class FakeSpreadsheet {
  constructor() { this.sheets = []; this.id = 'SHEET_ID'; this.owner = 'owner@example.com'; this.editors = []; this.tz = 'Asia/Singapore'; }
  addSheet(name, rows) { const s = new FakeSheet(this, name, rows); this.sheets.push(s); return s; }
  getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; }
  getSheets() { return this.sheets.slice(); }
  insertSheet(n) { return this.addSheet(n, []); }
  deleteSheet(sh) { this.sheets = this.sheets.filter(s => s !== sh); }
  getId() { return this.id; }
  getUrl() { return 'https://docs.google.com/spreadsheets/d/' + this.id + '/edit'; }
  getName() { return 'Laptop tracker'; }
  getOwner() { return { getEmail: () => this.owner }; }
  addEditors(list) { this.editors.push(...list); return this; }
  setActiveSheet() { return this; }
  moveActiveSheet() { return this; }
  getSpreadsheetTimeZone() { return this.tz; }
  // Like Sheets: stored clock readings stay the same, so every stored moment shifts.
  setSpreadsheetTimeZone(tz) {
    const from = this.tz;
    this.sheets.forEach(sh => sh.data.forEach(row => row.forEach((v, i) => {
      if (v instanceof Date) row[i] = instantFor(partsIn(v, from), tz);
    })));
    this.tz = tz;
  }
}

function makeProps(initial) {
  const store = Object.assign({}, initial || {});
  return {
    store,
    getProperty: k => (Object.prototype.hasOwnProperty.call(store, k) ? store[k] : null),
    setProperty: (k, v) => { store[k] = String(v); },
    deleteProperty: k => { delete store[k]; },
  };
}

/**
 * Builds a fresh environment and loads apps-script/Code.js into it.
 * opts.user: the signed-in user's email ('' = anonymous / hidden)
 */
function loadCode(opts) {
  opts = opts || {};
  const ss = new FakeSpreadsheet();
  const scriptProps = makeProps(opts.scriptProps);
  const docProps = makeProps(opts.docProps);
  const state = { user: opts.user === undefined ? 'owner@example.com' : opts.user, forms: {}, alerts: [], triggers: [], locked: false };
  const builder = () => {
    const b = { requireValueInList: () => b, setAllowInvalid: () => b, requireCheckbox: () => b, build: () => ({}) };
    return b;
  };
  const globals = {
    console,
    SpreadsheetApp: {
      getActive: () => ss,
      openById: () => ss,
      flush: () => {},
      newDataValidation: builder,
      newConditionalFormatRule: () => {
        const r = { whenFormulaSatisfied: () => r, setFontColor: () => r, setBackground: () => r, setRanges: () => r, build: () => ({}) };
        return r;
      },
      ProtectionType: { SHEET: 'SHEET' },
      getUi: () => ({
        alert: (...a) => { state.alerts.push(a); return 'YES'; },
        prompt: () => ({ getSelectedButton: () => 'CANCEL', getResponseText: () => '' }),
        Button: { OK: 'OK', YES: 'YES' },
        ButtonSet: { OK_CANCEL: 'OK_CANCEL', YES_NO: 'YES_NO' },
        showModalDialog: () => {}, showModelessDialog: () => {},
        createMenu: () => { const m = { addItem: () => m, addSeparator: () => m, addToUi: () => m }; return m; },
      }),
    },
    PropertiesService: { getScriptProperties: () => scriptProps, getDocumentProperties: () => docProps },
    Session: {
      getActiveUser: () => ({ getEmail: () => state.user }),
      getEffectiveUser: () => ({ getEmail: () => ss.owner }),
    },
    LockService: {
      getScriptLock: () => ({
        tryLock: () => { if (state.locked) return false; state.locked = true; return true; },
        waitLock: () => { if (state.locked) throw new Error('lock timeout'); state.locked = true; },
        releaseLock: () => { state.locked = false; },
      }),
    },
    FormApp: {
      openById: id => {
        if (state.formErrors && state.formErrors[id]) throw new Error(state.formErrors[id]);
        // Apps Script's message for a form that no longer exists
        if (!state.forms[id]) throw new Error('No item with the given ID could be found, or you do not have permission to access it.');
        return state.forms[id];
      },
    },
    HtmlService: {
      createHtmlOutputFromFile: name => {
        const o = { file: name, title: '', setTitle: t => { o.title = t; return o; }, addMetaTag: () => o, setWidth: () => o, setHeight: () => o };
        return o;
      },
      createHtmlOutput: html => { const o = { html, setWidth: () => o, setHeight: () => o }; return o; },
    },
    ScriptApp: {
      getProjectTriggers: () => state.triggers,
      getOAuthToken: () => 'token',
    },
    DriveApp: {},
    UrlFetchApp: { fetch: () => { throw new Error('network disabled in tests'); } },
    Utilities: {
      formatDate: (d, tz, fmt) => {
        const p = partsIn(d, tz || 'UTC');
        if (fmt === 'yyyy-MM-dd') return p.y + '-' + pad(p.mo) + '-' + pad(p.d);
        return p.y + '-' + pad(p.mo) + '-' + pad(p.d) + ' ' + pad(p.h) + pad(p.mi);
      },
      parseDate: (str, tz, fmt) => {
        if (fmt !== 'yyyy-MM-dd') throw new Error('fake parseDate supports yyyy-MM-dd only');
        const [y, mo, d] = str.split('-').map(Number);
        return instantFor({ y, mo, d, h: 0, mi: 0, s: 0, ms: 0 }, tz);
      },
    },
  };
  // Share Date with the tests so dates compare as they would in Apps Script (one runtime).
  const sandbox = Object.assign({ module: { exports: {} }, Date }, globals);
  vm.createContext(sandbox);
  const file = path.join(__dirname, '..', 'apps-script', 'Code.js');
  vm.runInContext(fs.readFileSync(file, 'utf8'), sandbox, { filename: file });
  return { api: sandbox.module.exports, ss, state, scriptProps, docProps, globals: sandbox };
}

function addForm(state, id) {
  const form = {
    accepting: true, closedMessage: '', linked: true,
    setAcceptingResponses(v) { this.accepting = v; return this; },
    setCustomClosedFormMessage(m) { this.closedMessage = m; return this; },
    isAcceptingResponses() { return this.accepting; },
    removeDestination() { this.linked = false; return this; },
  };
  state.forms[id] = form;
  return form;
}

module.exports = { loadCode, addForm, display, partsIn, instantFor };
