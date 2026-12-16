'use strict';
const { loadCode, addForm, partsIn } = require('./fake-gas');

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


module.exports = { OWNER, ADMIN, D, fixture, lastRow, addForm, partsIn };
