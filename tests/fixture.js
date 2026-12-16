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
    ['PF00A0B1', 'Laptop', 'Lenovo ThinkPad P16 Gen 3', 'Mouse, Charger', '', '', false],
    ['7A6BC33', 'Laptop', 'Dell Precision 7740', 'Bag', 'Internet laptop', 'Returned by Sam', false],
    ['S00AAA0B000001', 'SSD', 'Samsung 1TB', '', 'In 7A6BC33', '', false],
    ['OLD1', 'Laptop', 'ThinkPad T480', '', '', '', true],
  ]);
  ss.addSheet('Holders', [['Name', 'Kind'],
    ['Lee Example', 'Person'], ['Morgan', 'Person'], ['Taylor Example', 'Person'],
    ['Lab A', 'Locker'], ['Lab B', 'Locker'],
    ['Out for repair', 'State'], ['Missing', 'State'], ['Retired', 'State'], ['In a laptop', 'State'],
  ]);
  // What the Status formulas would show
  ss.addSheet('Status', [api.STATUS_HEADERS,
    ['PF00A0B1', 'Lenovo ThinkPad P16 Gen 3', 'Mouse, Charger', '', 'Lee Example', D('2026-12-14T10:00:00'), '', false, ''],
    ['7A6BC33', 'Dell Precision 7740', 'Bag', 'Internet laptop', 'Lab A', D('2026-12-07T00:47:00'), 'charger missing (8 Dec)', false, D('2026-12-10T09:00:00')],
    ['S00AAA0B000001', 'Samsung 1TB', '', 'In 7A6BC33', 'In a laptop', D('2026-12-07T00:47:00'), '', false, ''],
    ['OLD1', 'ThinkPad T480', '', '', 'Retired', D('2026-01-01T09:00:00'), '', false, ''],
  ]);
  // What the Log formula would show: Item, Holder, Effective, Kit note, Source, By
  const logRows = [api.LOG_HEADERS,
    ['PF00A0B1', 'Lab A', D('2026-12-07T00:47:00'), '', 'Import', ''],
    ['7A6BC33', 'Lab A', D('2026-12-07T00:47:00'), '', 'Import', ''],
    ['7A6BC33', 'Lab A', D('2026-12-08T12:00:00'), 'charger missing', 'Admin', ADMIN],
    ['PF00A0B1', 'Lee Example', D('2026-12-14T10:00:00'), '', 'Page', 'Lee Example'],
  ];
  for (let i = 0; i < 12; i++) logRows.push(['7A6BC33', i % 2 ? 'Morgan' : 'Lab A', D(`2026-11-${String(i + 1).padStart(2, '0')}T09:00:00`), '', 'Page', 'Morgan']);
  ss.addSheet('Log', logRows);
  ss.addSheet('Page log', [api.PAGE_LOG_HEADERS]);
  ss.addSheet('Admin log', [api.ADMIN_LOG_HEADERS]);
  ss.addSheet('Settings', [['Admin emails'], [ADMIN]]);
  ss.addSheet('Seed', [['Timestamp', 'Item', 'Who has it now?', 'When did it move?', 'Anything missing or damaged?']]);
  return env;
}

const lastRow = (ss, tab) => { const s = ss.getSheetByName(tab); return s.data[s.getLastRow() - 1]; };


module.exports = { OWNER, ADMIN, D, fixture, lastRow, addForm, partsIn };
