// ===================================================================
// ToolRoomTest.gs  -  Run trSelfTest() from the script editor to check the engine.
// It creates a temporary spreadsheet ("TR SELFTEST - delete me") and never touches the real ledger.
// Read the result in View > Logs (or the Execution log).
// ===================================================================

function trSelfTest() {
  const ss = SpreadsheetApp.create('TR SELFTEST - delete me');
  const SUP = { email: 'sup@test', identified: true }, ATT = { email: 'att@test', identified: true };
  TR_CTX_ = { ssId: ss.getId(), ss: ss, actor: SUP, now: null, failMode: '', bomLines: null };
  trEnsureSheets_(ss);

  const out = [];
  let n = 0;
  const rid = function () { n++; return 'TEST-REQ-' + n + '-' + Math.random().toString(36).slice(2, 8); };
  const post = function (p) { p.request_id = p.request_id || rid(); return postTransaction(p); };
  const fails = function (fn, text) {
    try { fn(); } catch (e) { if (!text || String(e.message).toLowerCase().indexOf(text.toLowerCase()) > -1) return; throw new Error('Wrong error: ' + e.message); }
    throw new Error('Expected an error (' + (text || 'any') + ') but the action succeeded');
  };
  const eq = function (a, b, what) { if (a !== b) throw new Error((what || 'value') + ': expected ' + b + ' but got ' + a); };
  const test = function (name, fn) { try { fn(); out.push('PASS  ' + name); } catch (e) { out.push('FAIL  ' + name + '  ->  ' + e.message); } };

  // catalogue of test tools, all built through the real BOM sync
  const names = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K'];
  const bom = [];
  names.forEach(function (x, i) { bom.push({ row: 3 + i, item: 'AFL-T-' + x, part: 'Tool ' + x, partCode: i % 2 ? 'old code ' + x : '', specs: 'S' + x, mc: 'NUT-0' + (i % 5), life: '1000', source: 'VD TEST', type: 'KO' }); });
  bom.push({ row: 20, item: 'AFL-R-1', part: 'Pin', partCode: '', specs: 'M8', mc: 'NUT-01', life: '500', source: 'IN HOUSE', type: 'KO' });
  bom.push({ row: 21, item: 'afl-r-1 ', part: ' pin', partCode: '', specs: 'M10', mc: 'NUT-02', life: '800', source: 'IN HOUSE', type: 'KO' });
  TR_CTX_.bomLines = bom;
  const id = function (x) { return trLoadLedger_().tools.filter(function (t) { return t.display_name === 'AFL-T-' + x + '/Tool ' + x; })[0].tool_id; };
  const bal = function (tid, loc, cond) { return trLoadLedger_().bal[tid + '|' + loc + '|' + cond] || 0; };
  const owned = function (tid) { const L = trLoadLedger_(); return Object.keys(L.bal).filter(function (k) { return k.split('|')[0] === tid; }).reduce(function (s, k) { return s + L.bal[k]; }, 0); };
  const open = function (x, loc, cond, qty) { return post({ type: 'OPENING', reference: 'CUT-TEST-' + x + loc + cond, lines: [{ tool_id: id(x), qty: qty, to_location: loc, to_condition: cond, basis: 'COUNTED' }] }); };

  test('Catalogue: blank column A still maps; repeated key needs review; nothing is merged silently', function () {
    const pv = previewBOMSync();
    eq(pv.summary.keys, 12, 'keys');
    eq(pv.summary.review, 1, 'review groups');
    const rev = pv.groups.filter(function (g) { return g.status === 'REVIEW'; })[0];
    eq(rev.conflict, true, 'conflict flag');
    const keys = pv.groups.map(function (g) { return g.key; });
    const r = applyBOMMapping({ keys: keys, decisions: {} });
    eq(r.created, 11, 'created without decision');
    eq(r.skipped.length, 1, 'skipped repeated key');
    eq(getStock().tools.length, 11, 'tools in catalogue');
    const r2 = applyBOMMapping({ keys: [rev.key], decisions: { [rev.key]: 'MERGE' } });
    eq(r2.created, 1, 'merged after explicit decision');
  });

  test('Produce ten: Pending Inspection +10, Ready unchanged', function () {
    post({ type: 'PRODUCTION_RECEIPT', reference: 'WO-1', lines: [{ tool_id: id('A'), qty: 10 }] });
    eq(bal(id('A'), TR_ROOM, 'PENDING'), 10, 'pending'); eq(bal(id('A'), TR_ROOM, 'READY'), 0, 'ready');
  });

  test('Inspect ten as eight accepted and two for rework', function () {
    const lot = Object.keys(trLoadLedger_().lots)[0];
    post({ type: 'INSPECT', inspector: 'Ravi', inspection_ref: 'INS-1', lines: [{ inspection_source_line_id: lot, outcome: 'ACCEPT', qty: 8 }, { inspection_source_line_id: lot, outcome: 'REWORK', qty: 2 }] });
    eq(bal(id('A'), TR_ROOM, 'PENDING'), 0, 'pending'); eq(bal(id('A'), TR_ROOM, 'READY'), 8, 'ready'); eq(bal(id('A'), TR_ROOM, 'REWORK'), 2, 'rework'); eq(owned(id('A')), 10, 'owned');
  });

  test('Inspection cannot exceed the unprocessed quantity of the lot', function () {
    post({ type: 'PRODUCTION_RECEIPT', reference: 'WO-2', lines: [{ tool_id: id('I'), qty: 10 }] });
    const lot = Object.keys(trLoadLedger_().lots).filter(function (k) { return trLoadLedger_().lots[k].line.tool_id === id('I'); })[0];
    fails(function () { post({ type: 'INSPECT', inspector: 'Ravi', inspection_ref: 'INS-2', lines: [{ inspection_source_line_id: lot, outcome: 'ACCEPT', qty: 11 }] }); }, 'still to be inspected');
  });

  test('Issue three from ten Ready: Tool Room Ready 7, Floor 3, owned 10', function () {
    open('B', TR_ROOM, 'READY', 10);
    post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', lines: [{ tool_id: id('B'), qty: 3, to_machine: 'nut-06', recipient: 'Suresh' }] });
    eq(bal(id('B'), TR_ROOM, 'READY'), 7); eq(bal(id('B'), TR_FLOOR, 'READY'), 3); eq(owned(id('B')), 10);
  });

  test('Return three as two pending and one for rework; availability does not rise', function () {
    post({ type: 'RETURN', lines: [{ tool_id: id('B'), qty: 2, condition: 'PENDING', removal_reason: 'WORN_OUT' }, { tool_id: id('B'), qty: 1, condition: 'REWORK', removal_reason: 'BROKEN' }] });
    eq(bal(id('B'), TR_FLOOR, 'READY'), 0, 'floor'); eq(bal(id('B'), TR_ROOM, 'READY'), 7, 'ready'); eq(bal(id('B'), TR_ROOM, 'PENDING'), 2, 'pending'); eq(bal(id('B'), TR_ROOM, 'REWORK'), 1, 'rework');
  });

  test('Job work: send four, receive two, scrap one at vendor, one outstanding; overruns rejected', function () {
    open('C', TR_ROOM, 'READY', 4);
    const v = addVendor({ name: 'Sharma Works' });
    const r = post({ type: 'TRANSFER', purpose: 'JOB_WORK', reference: 'JOB-9', lines: [{ tool_id: id('C'), qty: 4, from_location: TR_ROOM, from_condition: 'READY', to_location: v.id, to_condition: 'REWORK' }] });
    const disp = r.txn_id + '-L1';
    eq(bal(id('C'), v.id, 'REWORK'), 4, 'at vendor');
    post({ type: 'TRANSFER', purpose: 'JOB_WORK', lines: [{ tool_id: id('C'), qty: 2, from_location: v.id, from_condition: 'REWORK', to_location: TR_ROOM, to_condition: 'PENDING', dispatch_line_id: disp }] });
    eq(bal(id('C'), v.id, 'REWORK'), 2, 'vendor holds 2'); eq(bal(id('C'), TR_ROOM, 'PENDING'), 2, 'pending'); eq(owned(id('C')), 4, 'owned');
    post({ type: 'SCRAP', authorised_by: 'sup@test', lines: [{ tool_id: id('C'), qty: 1, from_location: v.id, from_condition: 'REWORK', dispatch_line_id: disp, classification: 'SCRAP', reason: 'cracked at vendor', recipient: 'Sharma' }] });
    eq(owned(id('C')), 3, 'owned after scrap');
    eq(getPendingWork().dispatches.filter(function (d) { return d.dispatch_id === disp; })[0].outstanding, 1, 'outstanding');
    fails(function () { post({ type: 'TRANSFER', purpose: 'JOB_WORK', lines: [{ tool_id: id('C'), qty: 2, from_location: v.id, from_condition: 'REWORK', to_location: TR_ROOM, to_condition: 'PENDING', dispatch_line_id: disp }] }); }, 'outstanding');
    fails(function () { post({ type: 'SCRAP', authorised_by: 'sup@test', lines: [{ tool_id: id('C'), qty: 2, from_location: v.id, from_condition: 'REWORK', dispatch_line_id: disp, classification: 'SCRAP', reason: 'too many', recipient: 'X Y' }] }); }, 'outstanding');
  });

  test('Generic transfer cannot release Pending Inspection into Ready or move it to the floor', function () {
    fails(function () { post({ type: 'TRANSFER', purpose: 'RELOCATION', lines: [{ tool_id: id('C'), qty: 1, from_location: TR_ROOM, from_condition: 'PENDING', to_location: TR_ROOM, to_condition: 'READY' }] }); }, 'inspection');
    fails(function () { post({ type: 'TRANSFER', purpose: 'RELOCATION', lines: [{ tool_id: id('C'), qty: 1, from_location: TR_ROOM, from_condition: 'PENDING', to_location: TR_FLOOR, to_condition: 'READY' }] }); }, 'ready');
  });

  test('Issue five from two: allowed, source minus three, Floor +5, flagged', function () {
    open('D', TR_ROOM, 'READY', 2);
    const r = post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', lines: [{ tool_id: id('D'), qty: 5 }] });
    eq(bal(id('D'), TR_ROOM, 'READY'), -3, 'source'); eq(bal(id('D'), TR_FLOOR, 'READY'), 5, 'floor'); eq(r.warnings.length, 1, 'warning');
    eq(getPendingWork().negatives.filter(function (x) { return x.tool_id === id('D'); }).length, 1, 'exception listed');
    eq(getHistory({ tool_id: id('D') }).rows.filter(function (x) { return x.negative; }).length, 1, 'flag stored');
  });

  test('Double tap and retry: same request posts once; same ID with other content is rejected', function () {
    open('E', TR_ROOM, 'READY', 10);
    const req = rid(), p = { type: 'ISSUE', purpose: 'PRODUCTION_USE', request_id: req, lines: [{ tool_id: id('E'), qty: 2 }] };
    const a = postTransaction(p), b = postTransaction(JSON.parse(JSON.stringify(p)));
    eq(a.txn_id, b.txn_id, 'same txn'); eq(b.replay, true, 'replay flag'); eq(bal(id('E'), TR_FLOOR, 'READY'), 2, 'posted once');
    fails(function () { postTransaction({ type: 'ISSUE', purpose: 'PRODUCTION_USE', request_id: req, lines: [{ tool_id: id('E'), qty: 3 }] }); }, 'different entry');
    post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', lines: [{ tool_id: id('E'), qty: 1 }] });
    post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', lines: [{ tool_id: id('E'), qty: 1 }] });
    eq(bal(id('E'), TR_ROOM, 'READY'), 6, 'distinct requests kept');
  });

  test('Partial write: no stock effect until retry, retry completes the same transaction once', function () {
    const req = rid(), p = { type: 'ISSUE', purpose: 'PRODUCTION_USE', request_id: req, lines: [{ tool_id: id('E'), qty: 1 }, { tool_id: id('E'), qty: 2 }] };
    TR_CTX_.failMode = 'half';
    fails(function () { postTransaction(p); }, 'simulated');
    eq(bal(id('E'), TR_ROOM, 'READY'), 6, 'no partial effect');
    eq(getPendingTransactions().length, 1, 'recovery list');
    const r = postTransaction(p);
    eq(bal(id('E'), TR_ROOM, 'READY'), 3, 'after retry');
    const lines = trLoadLedger_().lines.filter(function (l) { return l.txn_id === r.txn_id; });
    eq(lines.length, 2, 'no duplicate lines');
    eq(getPendingTransactions().length, 0, 'recovery list empty');
  });

  test('Convert two old tools to two new tools', function () {
    open('F', TR_ROOM, 'READY', 2);
    post({ type: 'CONVERSION', reference: 'CONV-1', lines: [{ role: 'IN', tool_id: id('F'), qty: 2, from_location: TR_ROOM, from_condition: 'READY' }, { role: 'OUT', tool_id: id('G'), qty: 2 }] });
    eq(owned(id('F')), 0, 'old'); eq(bal(id('G'), TR_ROOM, 'PENDING'), 2, 'new pending');
    fails(function () { post({ type: 'CONVERSION', reference: 'CONV-2', lines: [{ role: 'IN', tool_id: id('F'), qty: 1, from_location: TR_ROOM, from_condition: 'READY' }, { role: 'OUT', tool_id: id('G'), qty: 2 }] }); }, 'one-for-one');
  });

  test('Rename keeps tool_id, history and balances; old name still maps to the tool', function () {
    const before = id('A'), b0 = bal(before, TR_ROOM, 'READY');
    renameTool({ tool_id: before, product_code: 'AFL-T-A', tool_name: 'Tool A New' });
    eq(bal(before, TR_ROOM, 'READY'), b0, 'balance'); eq(getHistory({ tool_id: before }).rows.length > 0, true, 'history');
    const pv = previewBOMSync();
    eq(pv.groups.filter(function (g) { return g.display.indexOf('Tool A') > -1; }).length, 0, 'old BOM name is not offered again');
  });

  test('Correct an issue from six to four: original, reversal and replacement stay visible', function () {
    open('H', TR_ROOM, 'READY', 10);
    const r = post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', lines: [{ tool_id: id('H'), qty: 6 }] });
    correctTransaction({ txn_id: r.txn_id, reason: 'typed 6 instead of 4', qtys: { [r.txn_id + '-L1']: 4 }, request_id: rid() });
    eq(bal(id('H'), TR_FLOOR, 'READY'), 4, 'floor'); eq(bal(id('H'), TR_ROOM, 'READY'), 6, 'ready');
    const h = getHistory({ tool_id: id('H') }).rows;
    eq(h.filter(function (x) { return x.type === 'ISSUE'; }).length, 2, 'original + replacement'); eq(h.filter(function (x) { return x.type === 'REVERSAL'; }).length, 1, 'reversal');
    fails(function () { reverseTransaction({ txn_id: r.txn_id, reason: 'again', request_id: rid() }); }, 'already reversed');
  });

  test('Floor to floor with a machine change keeps common Floor stock', function () {
    post({ type: 'TRANSFER', purpose: 'SETTING_CHANGE', lines: [{ tool_id: id('H'), qty: 2, from_location: TR_FLOOR, from_condition: 'READY', to_location: TR_FLOOR, to_condition: 'READY', from_machine: 'nut-06', to_machine: 'nut-07' }] });
    eq(bal(id('H'), TR_FLOOR, 'READY'), 4, 'floor'); eq(getHistory({ machine: 'NUT-07' }).rows.length, 1, 'machine history');
  });

  test('All signed-in users can post, adjust, reverse and use catalogue actions', function () {
    TR_CTX_.actor = ATT;
    try {
      const before = bal(id('H'), TR_ROOM, 'READY');
      post({ type: 'ADJUSTMENT', notes: 'count verified', lines: [{ tool_id: id('H'), location: TR_ROOM, condition: 'READY', counted: before + 1, expected_balance: before }] });
      const issued = post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', lines: [{ tool_id: id('H'), qty: 1 }] });
      reverseTransaction({ txn_id: issued.txn_id, reason: 'test access for all users', request_id: rid() });
      eq(bal(id('H'), TR_ROOM, 'READY'), before + 1, 'stock restored after reversal');
      post({ type: 'OPENING', reference: 'ATT-OPEN-' + rid(), lines: [{ tool_id: id('H'), qty: 1, to_location: TR_ROOM, to_condition: 'READY', basis: 'COUNTED' }] });
      rebuildStock();
    } finally { TR_CTX_.actor = SUP; }
  });

  test('Reversal is blocked while dependent entries exist', function () {
    const first = trLoadLedger_().committed.filter(function (t) { return t.type === 'PRODUCTION_RECEIPT'; })[0];
    fails(function () { reverseTransaction({ txn_id: first.txn_id, reason: 'wrong receipt', request_id: rid() }); }, 'dependent');
  });

  test('Stock adjustment needs a current expected balance and a reason', function () {
    open('J', TR_ROOM, 'READY', 3);
    fails(function () { post({ type: 'ADJUSTMENT', notes: 'count', lines: [{ tool_id: id('J'), location: TR_ROOM, condition: 'READY', counted: 5, expected_balance: 2 }] }); }, 'changed');
    post({ type: 'ADJUSTMENT', notes: 'physical count', lines: [{ tool_id: id('J'), location: TR_ROOM, condition: 'READY', counted: 5, expected_balance: 3 }] });
    eq(bal(id('J'), TR_ROOM, 'READY'), 5, 'adjusted'); eq(owned(id('J')), 5, 'owned');
  });

  test('Opening: duplicate import for the same cutover is rejected; status shows counted', function () {
    fails(function () { open('J', TR_ROOM, 'READY', 3); }, 'already imported');
    eq(getStock().tools.filter(function (t) { return t.tool_id === id('J'); })[0].opening, 'COUNTED', 'opening status');
    eq(getStock().tools.filter(function (t) { return t.tool_id === id('K'); })[0].opening, '', 'not verified');
  });

  test('Late entries need a reason; future movements are rejected', function () {
    TR_CTX_.now = new Date('2026-11-10T10:00:00+05:30');
    fails(function () { post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', effective_at: '2026-11-08T09:00', lines: [{ tool_id: id('H'), qty: 1 }] }); }, 'late entry');
    post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', effective_at: '2026-11-08T09:00', late_reason: 'slip filled next day', lines: [{ tool_id: id('H'), qty: 1 }] });
    fails(function () { post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', effective_at: '2026-11-11T09:00', lines: [{ tool_id: id('H'), qty: 1 }] }); }, 'future');
    TR_CTX_.now = null;
  });

  test('Negative stock can be switched off later', function () {
    trPutSetting_('allow_negative_stock', 'FALSE');
    try { fails(function () { post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', lines: [{ tool_id: id('K'), qty: 1 }] }); }, 'not enough stock'); }
    finally { trPutSetting_('allow_negative_stock', 'TRUE'); }
  });

  test('Planning link: only tools with an opening balance count as migrated', function () {
    trPutSetting_('use_ledger_for_planning', 'TRUE');
    const pl = getToolRoomPlanning();
    eq(pl.enabled, true, 'enabled');
    eq(pl.stock[id('J')].migrated, true, 'J migrated'); eq(pl.stock[id('K')].migrated, false, 'K not migrated');
    eq(pl.map['afl-t-j|tool j'], id('J'), 'key map');
    trPutSetting_('use_ledger_for_planning', 'FALSE');
  });

  test('BOM map table keeps one row per BOM line with its tool_id', function () {
    const rows = trRows_('bommap');
    eq(rows.length >= 12, true, 'map rows');
    eq(rows.filter(function (r) { return !r.tool_id || !r.stable_bom_line_id; }).length, 0, 'complete rows');
  });

  test('Stock as of an earlier time: late entries can be included or left out and the count is shown', function () {
    TR_CTX_.now = new Date('2026-12-01T10:00:00+05:30');
    post({ type: 'OPENING', reference: 'CUT-ASOF', effective_at: '2026-12-01T09:00', lines: [{ tool_id: id('K'), qty: 5, to_location: TR_ROOM, to_condition: 'READY', basis: 'COUNTED' }] });
    TR_CTX_.now = new Date('2026-12-02T10:00:00+05:30');
    post({ type: 'ISSUE', purpose: 'PRODUCTION_USE', effective_at: '2026-12-01T09:30', late_reason: 'slip entered next day', lines: [{ tool_id: id('K'), qty: 1 }] });
    const k = function (r) { return r.tools.filter(function (t) { return t.tool_id === id('K'); })[0]; };
    const withLate = getStock({ as_of: '2026-12-01T12:00', include_late: true }), noLate = getStock({ as_of: '2026-12-01T12:00', include_late: false });
    eq(k(withLate).ready, 4, 'ready incl late'); eq(k(withLate).floor, 1, 'floor incl late'); eq(withLate.late_entries, 1, 'late count');
    eq(k(noLate).ready, 5, 'ready without late'); eq(k(noLate).floor, 0, 'floor without late');
    eq(k(getStock()).ready, 4, 'now');
    TR_CTX_.now = null;
  });

  test('One Tool loss event can have only one stock deduction', function () {
    TR_CTX_.lossRows = [{ row: 5, date: '2026-11-01', mc: 'NUT-06', tool: 'Tool H', cause: 'broken' }];
    post({ type: 'SCRAP', authorised_by: 'sup@test', lines: [{ tool_id: id('H'), qty: 1, from_location: TR_FLOOR, from_condition: 'READY', classification: 'SCRAP', reason: 'broken on NUT-06', recipient: 'Suresh', loss_event: '5' }] });
    fails(function () { post({ type: 'SCRAP', authorised_by: 'sup@test', lines: [{ tool_id: id('H'), qty: 1, from_location: TR_FLOOR, from_condition: 'READY', classification: 'SCRAP', reason: 'again', recipient: 'Suresh', loss_event: '5' }] }); }, 'already has a stock deduction');
    eq(getLossEvents()[0].used_by !== '', true, 'shown as used');
  });

  test('Reported life needs a unit and evidence; usage report leaves reversal pairs out', function () {
    fails(function () { post({ type: 'RETURN', lines: [{ tool_id: id('H'), qty: 1, condition: 'REWORK', removal_reason: 'WORN_OUT', reported_life: 5000 }] }); }, 'unit');
    post({ type: 'RETURN', lines: [{ tool_id: id('H'), qty: 1, condition: 'REWORK', removal_reason: 'WORN_OUT', reported_life: 5000, life_unit: 'pieces', life_evidence: 'counter slip 77' }] });
    const row = getUsageReport({}).rows.filter(function (r) { return r.tool_id === id('H'); })[0];
    eq(row.issued, 6, 'issued without the reversed original'); eq(row.reasons.WORN_OUT, 1, 'reason counted'); eq(row.scrapped, 1, 'scrapped'); eq(row.reported.length, 1, 'reported life listed');
  });

  out.unshift('Tool Room self test: ' + out.filter(function (x) { return x.indexOf('PASS') === 0; }).length + ' passed, ' + out.filter(function (x) { return x.indexOf('FAIL') === 0; }).length + ' failed');
  Logger.log(out.join('\n'));
  Logger.log('Temporary sheet (you may delete it): ' + ss.getUrl());
  TR_CTX_ = { ssId: '', ss: null, actor: null, now: null, failMode: '', bomLines: null, lossRows: null };
  return out;
}

/**
 * Speed check for the real Apps Script environment. Run trBenchmark(300) from the editor.
 * It builds a temporary ledger with 200 tools, posts n issues one by one and times the main screens.
 * Read the times in the log. Rule of thumb: a post under 5 s and getStock under 10 s is comfortable for one attendant.
 */
function trBenchmark(n) {
  n = Number(n) || 200;
  const ss = SpreadsheetApp.create('TR BENCHMARK - delete me');
  TR_CTX_ = { ssId: ss.getId(), ss: ss, actor: { email: 'sup@test', identified: true }, now: null, failMode: '', bomLines: null, lossRows: null };
  trEnsureSheets_(ss);
  const bom = [];
  for (let i = 0; i < 200; i++) bom.push({ row: 3 + i, item: 'BM-' + i, part: 'Tool ' + i, partCode: '', specs: 'S', mc: 'NUT-01', life: '1000', source: 'VD X', type: 'KO' });
  TR_CTX_.bomLines = bom;
  const pv = previewBOMSync();
  applyBOMMapping({ keys: pv.groups.map(function (g) { return g.key; }), decisions: {} });
  const tools = trLoadLedger_().tools;
  const t0 = Date.now();
  postTransaction({ type: 'OPENING', reference: 'BENCH', request_id: 'BENCH-OPEN-1', lines: tools.slice(0, 40).map(function (t) { return { tool_id: t.tool_id, qty: 1000, to_location: TR_ROOM, to_condition: 'READY', basis: 'ESTIMATED' }; }) });
  const times = [];
  for (let i = 0; i < n; i++) {
    const a = Date.now();
    postTransaction({ type: 'ISSUE', purpose: 'PRODUCTION_USE', request_id: 'BENCH-ISS-' + i + '-' + a, lines: [{ tool_id: tools[i % 40].tool_id, qty: 1, to_machine: 'NUT-01' }] });
    times.push(Date.now() - a);
  }
  const avg = times.reduce(function (s, x) { return s + x; }, 0) / times.length, max = Math.max.apply(null, times);
  const b = Date.now(); getStock(); const stockMs = Date.now() - b;
  const c = Date.now(); getHistory({ limit: 200 }); const histMs = Date.now() - c;
  const d = Date.now(); getPendingWork(); const pendMs = Date.now() - d;
  const msg = 'Benchmark with ' + n + ' posts: average post ' + Math.round(avg) + ' ms, slowest ' + max + ' ms, getStock ' + stockMs + ' ms, getHistory ' + histMs + ' ms, getPendingWork ' + pendMs + ' ms. Total ' + Math.round((Date.now() - t0) / 1000) + ' s. Sheet (delete it): ' + ss.getUrl();
  Logger.log(msg);
  TR_CTX_ = { ssId: '', ss: null, actor: null, now: null, failMode: '', bomLines: null, lossRows: null };
  return msg;
}
