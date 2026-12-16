// Stands in for google.script.run and google.script.url in the browser tests.
// window.__MOCK (set before this file loads) picks the scenario.
(function () {
  var cfg = window.__MOCK || {};
  var now = Date.now(), D = 86400000;
  window.__calls = [];
  var people = ['Lee Jun Hong Eric', 'Melissa', 'Tang Zhi Wei'];
  var lockers = ['Lvl 3 Lab', 'Lvl 12 Lab'];
  var items = {
    PF69N3H1: { id: 'PF69N3H1', type: 'Laptop', model: 'Lenovo ThinkPad P16 Gen 3', kit: 'Mouse, Charger; Bag', retired: false, adminOnly: false, holder: 'Lee Jun Hong Eric', since: now - 2 * D, kitNote: 'charger missing (13 Dec)' },
    LOCK1: { id: 'LOCK1', type: 'Laptop', model: 'Dell Precision 7740', kit: '', retired: false, adminOnly: false, holder: 'Lvl 3 Lab', since: now - 8 * D, kitNote: '' },
    OLD1: { id: 'OLD1', type: 'Laptop', model: 'ThinkPad T480', kit: '', retired: true, adminOnly: false, holder: 'Retired', since: now - 300 * D, kitNote: '' },
    SSD1: { id: 'SSD1', type: 'SSD', model: 'Samsung 1TB', kit: '', retired: false, adminOnly: true, holder: 'In a laptop', since: now - 9 * D, kitNote: '' },
    XSS1: { id: 'XSS1', type: 'Laptop', model: '<img src=x onerror="window.__pwned=1">', kit: '<script>window.__pwned=2</script>', retired: false, adminOnly: false, holder: 'Melissa', since: now - D, kitNote: '<b onmouseover=alert(1)>x</b>' },
  };
  // 150 items for the search list, so a cut-off would show
  var list = [];
  for (var i = 0; i < 150; i++) list.push({ id: 'BULK' + String(i).padStart(3, '0'), model: 'Model ' + i, holder: i % 2 ? 'Lvl 3 Lab' : 'Melissa' });

  var adminItems = Object.keys(items).map(function (k) {
    var it = items[k];
    return { id: it.id, type: it.type, model: it.model, kit: it.kit, notes: '', history: '', retired: it.retired, holder: it.holder, since: '1 Dec 2026 9:00', kitNote: it.kitNote, lastVerified: '' };
  });

  var api = {
    getBorrowView: function (id) {
      if (cfg.failSearch && !items[id]) throw new Error('Service unavailable');
      var base = { people: people, lockers: lockers, states: ['Out for repair'], clearedText: 'Kit complete' };
      if (!items[id]) return Object.assign(base, { item: null, notFound: id, list: cfg.emptyList ? [] : list });
      return Object.assign(base, { item: items[id], moves: [{ holder: items[id].holder, t: items[id].since, note: '', source: '' }] });
    },
    logFromPage: function (m) {
      if (cfg.failOnce && !window.__failed) { window.__failed = true; throw new Error('Someone else is saving right now. Try again in a moment.'); }
      return { holder: m.holder };
    },
    getAdminData: function () {
      return { me: cfg.admin === false ? 'stranger@example.com' : 'admin@example.com', isAdmin: cfg.admin !== false, items: adminItems,
        lockers: lockers, people: people, states: ['Out for repair', 'Missing', 'Retired', 'In a laptop'], types: ['Laptop', 'SSD', 'Accessory'], kitClearedText: 'Kit complete' };
    },
    getHistory: function () { return [{ when: '1 Dec 2026 9:00', holder: 'Melissa', note: '', source: 'Page', by: 'Melissa' }]; },
    logMove: function (m) { return 'Logged: ' + m.id + ' is with ' + m.holder + '.'; },
    verifyItems: function (ids) { return 'Verified ' + ids.length + ' items.'; },
    saveItem: function (it) { return (it.isNew ? 'Added ' : 'Saved ') + it.id + '.'; },
  };

  function runner(ok, fail) {
    return new Proxy({}, { get: function (_, name) {
      if (name === 'withSuccessHandler') return function (f) { return runner(f, fail); };
      if (name === 'withFailureHandler') return function (f) { return runner(ok, f); };
      return function (arg) {
        window.__calls.push([name, arg]);
        if (cfg.hang && name === 'logFromPage') return;   // server never answers
        setTimeout(function () {
          try { var r = api[name](arg); ok && ok(r); } catch (e) { fail && fail(e); }
        }, 20);
      };
    } });
  }
  window.google = { script: {
    get run() { return runner(null, null); },
    url: { getLocation: function (cb) { setTimeout(function () { cb({ parameter: { i: cfg.i == null ? 'PF69N3H1' : cfg.i } }); }, 5); } },
  } };
})();
