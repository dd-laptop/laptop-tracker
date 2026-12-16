'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { ADMIN, fixture } = require('./fixture');

// BUG 4: saveItem's starting holder is logged as typed, not as the Holders spelling
// (logMove and logFromPage both canonicalise). Status then shows "melissa", the
// borrower page doesn't recognise it as a person, and "retired" isn't auto-ticked.
test('new item: starting holder is logged with the Holders tab spelling', () => {
  const env = fixture({ user: ADMIN });
  env.globals.saveItem({ isNew: true, id: 'NEW1', type: 'Laptop', startHolder: 'melissa' });
  const row = env.ss.getSheetByName('Admin log').data.find(r => r[1] === 'NEW1');
  assert.equal(row[2], 'Melissa');
});
