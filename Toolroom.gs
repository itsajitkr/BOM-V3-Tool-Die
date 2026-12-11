var TR_CTX_ = { ssId: '', ss: null, actor: null, now: null, failMode: '', bomLines: null };

const TR_TZ = 'Asia/Kolkata';
const TR_MAX_LINES = 40;
const TR_PURPOSES = ['PRODUCTION_USE', 'REWORK', 'JOB_WORK', 'SETTING_CHANGE', 'RELOCATION', 'INSPECTION_RELEASE', 'OTHER'];
const TR_REMOVAL = ['WORN_OUT', 'BROKEN', 'SETTING_CHANGE', 'TRIAL', 'UNUSED_RETURN', 'OTHER'];
const TR_CONDS = ['READY', 'PENDING', 'REWORK'];
const TR_ROOM = 'LOC_ROOM', TR_FLOOR = 'LOC_FLOOR', TR_INT = 'LOC_INT_REWORK';
const TR_ACC = { OPENING: 'ACC_OPENING', SUPPLIER: 'ACC_SUPPLIER', PRODUCTION: 'ACC_PRODUCTION', SCRAP: 'ACC_SCRAP', LOSS: 'ACC_LOSS', ADJUST: 'ACC_ADJUSTMENT', CONVERT: 'ACC_CONVERSION' };

const TR_TABS = { tools: 'TR_Tools', bommap: 'TR_BOM_Map', locs: 'TR_Locations', txns: 'TR_Transactions', moves: 'TR_Movements', settings: 'TR_Settings' };
const TR_HEAD = {
  tools: ['tool_id', 'key', 'product_code', 'tool_name', 'display_name', 'specs', 'item_type', 'default_source', 'machines', 'planned_life', 'life_unit', 'aliases', 'part_code', 'active', 'created_at', 'created_by'],
  bommap: ['stable_bom_line_id', 'tool_id', 'source_sheet_id', 'source_reference', 'aliases', 'planned_life', 'life_unit', 'applicable_machine'],
  locs: ['location_id', 'name', 'category', 'vendor_id', 'included_in_owned_stock', 'active'],
  txns: ['txn_id', 'request_id', 'payload_hash', 'schema_version', 'type', 'purpose', 'effective_at', 'recorded_at', 'recorded_by', 'reference', 'notes', 'reverses_txn_id', 'commit_state', 'expected_line_count', 'late_reason', 'lines_json'],
  moves: ['txn_id', 'line_id', 'tool_id', 'qty', 'from_location', 'from_condition', 'to_location', 'to_condition', 'from_machine', 'to_machine', 'recipient', 'dispatch_line_id', 'inspection_source_line_id', 'inspector', 'inspection_ref', 'removal_reason', 'negative_stock_at_posting', 'extra'],
  settings: ['key', 'value']
};
const TR_DEFAULTS = {
  allow_negative_stock: 'TRUE', use_ledger_for_planning: 'FALSE', cutover_time: '', cutover_ref: '',
  inspectors: '', late_entry_hours: '24', ledger_version: '0', schema_version: '1'
};

// ------------------------------------------------------------------ small helpers
function trNow_() { return TR_CTX_.now ? new Date(TR_CTX_.now.getTime()) : new Date(); }
function trFmt_(d, f) { return Utilities.formatDate(d, TR_TZ, f); }
function trStr_(v, n) { return String(v === undefined || v === null ? '' : v).trim().substring(0, n || 200); }
function trNorm_(s) { return String(s == null ? '' : s).trim().replace(/\s+/g, ' '); }
function trKey_(product, name) { return trNorm_(product).toLowerCase() + '|' + trNorm_(name).toLowerCase(); }
function trMc_(s) { return trNorm_(s).toUpperCase().substring(0, 30); }
function trIsAcc_(id) { return String(id || '').indexOf('ACC_') === 0; }
function trAway_(loc) { return !!loc && (loc.category === 'EXTERNAL' || loc.category === 'INTERNAL_REWORK'); }
function trList_(csv) { return String(csv || '').toLowerCase().split(/[,;\s]+/).filter(Boolean); }
function trPad_(n, w) { return ('000000000' + n).slice(-w); }
function trStable_(v) {
  if (v === null || typeof v !== 'object') return JSON.stringify(v === undefined ? null : v);
  if (Array.isArray(v)) return '[' + v.map(trStable_).join(',') + ']';
  return '{' + Object.keys(v).sort().map(function (k) { return JSON.stringify(k) + ':' + trStable_(v[k]); }).join(',') + '}';
}
function trHash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function trPurpose_(p) {
  const v = String(p || '').toUpperCase();
  if (TR_PURPOSES.indexOf(v) < 0) throw new Error('Choose the purpose.');
  return v;
}
function trExtra_(l) {
  if (l.x === undefined) { try { l.x = l.extra ? (typeof l.extra === 'string' ? JSON.parse(l.extra) : l.extra) : {}; } catch (e) { l.x = {}; } }
  return l.x;
}

// ------------------------------------------------------------------ storage access
function trSS_() {
  if (TR_CTX_.ss) return TR_CTX_.ss;
  const id = TR_CTX_.ssId || PropertiesService.getScriptProperties().getProperty('TR_SS_ID');
  if (!id) throw new Error('Tool Room is not set up yet. Run setupToolRoom() once from the script editor.');
  TR_CTX_.ss = SpreadsheetApp.openById(id);
  return TR_CTX_.ss;
}
function trSheet_(name) {
  const sh = trSS_().getSheetByName(TR_TABS[name]);
  if (!sh) throw new Error('Missing tab ' + TR_TABS[name] + '. Run setupToolRoom().');
  return sh;
}
function trRows_(name) {
  if (trDbEnabled_()) return trDbReadRows_(name);
  const sh = trSheet_(name), n = sh.getLastRow(), head = TR_HEAD[name];
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, head.length).getValues().map(function (r) {
    const o = {};
    head.forEach(function (h, i) { o[h] = (r[i] === null || r[i] === undefined) ? '' : String(r[i]); });
    return o;
  });
}
function trAppend_(name, objs) {
  if (!objs.length) return;
  if (trDbEnabled_()) {
    const rows = objs.map(function (o) {
      const row = {};
      TR_HEAD[name].forEach(function (h) {
        const v = o[h];
        row[h] = (v === undefined || v === null) ? '' : (h === 'extra' && typeof v !== 'string' ? JSON.stringify(v) : String(v));
      });
      return row;
    });
    trDbInsertRows_(name, rows, false);
    return;
  }
  const sh = trSheet_(name), head = TR_HEAD[name];
  const rows = objs.map(function (o) { return head.map(function (h) { return (o[h] === undefined || o[h] === null) ? '' : String(o[h]); }); });
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, head.length).setValues(rows);
}
function trFindRow_(name, field, value) {
  if (trDbEnabled_()) return trDbFindRow_(name, field, value);
  const sh = trSheet_(name), n = sh.getLastRow();
  if (n < 2) return 0;
  const c = TR_HEAD[name].indexOf(field) + 1;
  const v = sh.getRange(2, c, n - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) { if (String(v[i][0]) === String(value)) return i + 2; }
  return 0;
}
function trSetCell_(name, row, field, value) {
  if (trDbEnabled_()) return trDbSetCell_(name, row, field, value);
  trSheet_(name).getRange(row, TR_HEAD[name].indexOf(field) + 1).setValue(String(value));
}
function trLastRow_(name) {
  return trDbEnabled_() ? trDbRowCount_(name) + 1 : trSheet_(name).getLastRow();
}
function trSettings_() {
  // Settings (and the ledger version inside them) are read on every call, so keep a short cache.
  // Skipped under the test harness (TR_CTX_.ssId is only set there).
  const useCache = !TR_CTX_.ssId;
  if (useCache) {
    try {
      const hit = CacheService.getScriptCache().get('tr_settings_v1');
      if (hit) return JSON.parse(hit);
    } catch (e) {}
  }
  const s = {};
  Object.keys(TR_DEFAULTS).forEach(function (k) { s[k] = TR_DEFAULTS[k]; });
  trRows_('settings').forEach(function (r) { if (r.key) s[r.key] = r.value; });
  if (useCache) { try { CacheService.getScriptCache().put('tr_settings_v1', JSON.stringify(s), 120); } catch (e) {} }
  return s;
}
function trPutSetting_(k, v) {
  const row = trFindRow_('settings', 'key', k);
  if (row) trSetCell_('settings', row, 'value', v); else trAppend_('settings', [{ key: k, value: v }]);
  try { CacheService.getScriptCache().remove('tr_settings_v1'); } catch (e) {}
}
function trVersion_() { return Number(trSettings_().ledger_version) || 0; }
function trBump_() { const v = trVersion_() + 1; trPutSetting_('ledger_version', String(v)); return v; }

function trLocked_(fn) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(25000); } catch (e) { throw new Error('The system is busy. Please try again in a few seconds.'); }
  try { return fn(); } finally { try { lock.releaseLock(); } catch (e2) {} }
}

// ------------------------------------------------------------------ signed-in user identity; app users share the same capabilities
function trActor_() {
  if (TR_CTX_.actor) return TR_CTX_.actor;
  let email = '';
  try { email = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) {}
  return { email: email, identified: !!email };
}
function trAuth_(email, actor, S) {
  return trStr_((actor && actor.email) || 'unknown', 100).toLowerCase();
}

// ------------------------------------------------------------------ setup (run once from the script editor)
function setupToolRoom() { return trSetup_(''); }
/** If you already have an empty Google Sheet for the ledger, run this with its ID. */
function setupToolRoomWithSheet(sheetId) { return trSetup_(String(sheetId || '').trim()); }

function trSetup_(existingId) {
  if (trDbEnabled_()) {
    setupCloudSqlSchema();
    return 'Cloud SQL Tool Room storage is ready.';
  }
  const props = PropertiesService.getScriptProperties();
  let ss, id = props.getProperty('TR_SS_ID') || existingId;
  if (id) ss = SpreadsheetApp.openById(id);
  else ss = SpreadsheetApp.create('Tool Room Ledger - Adinath Forging');
  props.setProperty('TR_SS_ID', ss.getId());
  TR_CTX_.ss = ss;
  trEnsureSheets_(ss);
  let email = '';
  try { email = String(Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) {}
  if (!trRows_('settings').some(function (r) { return r.key === 'allow_negative_stock'; })) trPutSetting_('allow_negative_stock', 'TRUE');
  Logger.log('Tool Room ledger sheet: ' + ss.getUrl());
  Logger.log('Tool Room setup run by: ' + (email || '(email could not be read)'));
  return ss.getUrl();
}

/** Creates one missing ledger tab (used when an older install does not have it yet). */
function trEnsureTab_(name) {
  if (trDbEnabled_()) return;
  const ss = trSS_();
  if (ss.getSheetByName(TR_TABS[name])) return;
  const sh = ss.insertSheet(TR_TABS[name]), head = TR_HEAD[name];
  sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, head.length).setValues([head]);
  sh.setFrozenRows(1);
}

function trEnsureSheets_(ss) {
  Object.keys(TR_TABS).forEach(function (k) {
    let sh = ss.getSheetByName(TR_TABS[k]);
    if (!sh) sh = ss.insertSheet(TR_TABS[k]);
    const head = TR_HEAD[k];
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');       // everything is plain text
    if (sh.getLastRow() < 1) sh.getRange(1, 1, 1, head.length).setValues([head]);
    sh.setFrozenRows(1);
  });
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) { try { ss.deleteSheet(def); } catch (e) {} }
  if (ss.getSheetByName(TR_TABS.locs).getLastRow() < 2) {
    const L = [
      [TR_ROOM, 'Tool Room', 'ROOM', '', 'TRUE', 'TRUE'], [TR_FLOOR, 'Floor', 'FLOOR', '', 'TRUE', 'TRUE'], [TR_INT, 'Internal Rework', 'INTERNAL_REWORK', '', 'TRUE', 'TRUE'],
      [TR_ACC.OPENING, 'Opening balance', 'ACCOUNT', '', 'FALSE', 'TRUE'], [TR_ACC.SUPPLIER, 'Supplier receipt', 'ACCOUNT', '', 'FALSE', 'TRUE'],
      [TR_ACC.PRODUCTION, 'In-house production', 'ACCOUNT', '', 'FALSE', 'TRUE'], [TR_ACC.SCRAP, 'Scrap', 'ACCOUNT', '', 'FALSE', 'TRUE'],
      [TR_ACC.LOSS, 'Loss', 'ACCOUNT', '', 'FALSE', 'TRUE'], [TR_ACC.ADJUST, 'Stock adjustment', 'ACCOUNT', '', 'FALSE', 'TRUE'],
      [TR_ACC.CONVERT, 'Conversion', 'ACCOUNT', '', 'FALSE', 'TRUE']
    ];
    ss.getSheetByName(TR_TABS.locs).getRange(2, 1, L.length, 6).setValues(L);
  }
  // Only the owner (the account that runs this script) may edit the ledger tabs by hand.
  try {
    Object.keys(TR_TABS).forEach(function (k) {
      const p = ss.getSheetByName(TR_TABS[k]).protect();
      p.removeEditors(p.getEditors());
      if (p.canDomainEdit()) p.setDomainEdit(false);
    });
  } catch (e) {}
}

// ------------------------------------------------------------------ ledger loading
function trAsOfOk_(r, opts) {
  if (!opts || !opts.asOf) return true;
  if (String(r.effective_at).substring(0, 16) > opts.asOf) return false;
  if (opts.includeLate === false && String(r.recorded_at).substring(0, 16) > opts.asOf) return false;
  return true;
}
function trLoadLedger_(opts) {
  opts = opts || {};
  const L = { locs: {}, tools: [], toolById: {}, toolByKey: {}, txnRows: [], txnById: {}, lines: [], byTxn: {} };
  trRows_('locs').forEach(function (r) { L.locs[r.location_id] = r; });
  L.tools = trRows_('tools');
  L.tools.forEach(function (t) {
    L.toolById[t.tool_id] = t;
    L.toolByKey[t.key] = t.tool_id;
    String(t.aliases || '').split(';;').forEach(function (a) { if (a) L.toolByKey[a] = t.tool_id; });
  });
  L.txnRows = trRows_('txns');
  L.maxSeq = 0;
  L.txnRows.forEach(function (r) {
    L.txnById[r.txn_id] = r;
    const m = /^TR-(\d+)$/.exec(r.txn_id);
    if (m) L.maxSeq = Math.max(L.maxSeq, Number(m[1]));
  });
  L.committed = L.txnRows.filter(function (r) { return r.commit_state === 'COMMITTED' && trAsOfOk_(r, opts); });
  L.bomMap = {};
  try { trRows_('bommap').forEach(function (r) { L.bomMap[r.stable_bom_line_id] = r.tool_id; }); } catch (e) {}
  const ok = {}; L.committed.forEach(function (r) { ok[r.txn_id] = true; });
  const seen = {};
  trRows_('moves').forEach(function (m) {
    if (!ok[m.txn_id] || seen[m.line_id]) return;          // only committed transactions count; never count a line twice
    seen[m.line_id] = true;
    m.qty = Number(m.qty);
    L.lines.push(m);
  });
  trDerive_(L);
  return L;
}

/** Calculates balances, dispatch status and inspection lots from L.lines. */
function trDerive_(L) {
  const excl = {}, revBy = {};
  L.committed.forEach(function (t) {
    if (t.type === 'REVERSAL' && t.reverses_txn_id) { excl[t.txn_id] = true; excl[t.reverses_txn_id] = true; revBy[t.reverses_txn_id] = t.txn_id; }
  });
  L.excluded = excl; L.reversedBy = revBy;
  L.bal = {}; L.dispatch = {}; L.lots = {}; L.opening = {}; L.lineById = {}; L.byTxn = {};
  const add = function (k, q) { L.bal[k] = (L.bal[k] || 0) + q; };
  L.lines.forEach(function (l) {
    L.lineById[l.line_id] = l;
    (L.byTxn[l.txn_id] = L.byTxn[l.txn_id] || []).push(l);
    if (!trIsAcc_(l.from_location)) add(l.tool_id + '|' + l.from_location + '|' + l.from_condition, -l.qty);
    if (!trIsAcc_(l.to_location)) add(l.tool_id + '|' + l.to_location + '|' + l.to_condition, l.qty);
  });
  L.lines.forEach(function (l) {                      // reversed entries and their reversals are left out of all link tallies
    if (excl[l.txn_id]) return;
    if (l.dispatch_line_id && l.dispatch_line_id === l.line_id) L.dispatch[l.line_id] = { id: l.line_id, line: l, sent: l.qty, returned: 0, scrapped: 0, converted: 0, loc: l.to_location };
    if (l.to_condition === 'PENDING' && !trIsAcc_(l.to_location)) L.lots[l.line_id] = { id: l.line_id, line: l, qty: l.qty, processed: 0 };
    const t = L.txnById[l.txn_id];
    if (t && t.type === 'OPENING') {
      const basis = trExtra_(l).basis === 'COUNTED' ? 'COUNTED' : 'ESTIMATED';
      if (basis === 'COUNTED' || !L.opening[l.tool_id]) L.opening[l.tool_id] = basis;
    }
  });
  L.lines.forEach(function (l) {
    if (excl[l.txn_id]) return;
    const f = L.locs[l.from_location], t = L.locs[l.to_location];
    if (l.dispatch_line_id && l.dispatch_line_id !== l.line_id) {
      const d = L.dispatch[l.dispatch_line_id];
      if (d && trAway_(f)) {
        if (trAway_(t)) d.loc = l.to_location;
        else if (l.to_location === TR_ACC.CONVERT) d.converted += l.qty;
        else if (trIsAcc_(l.to_location)) d.scrapped += l.qty;
        else d.returned += l.qty;
      }
    }
    if (l.inspection_source_line_id && l.from_condition === 'PENDING') {
      const lot = L.lots[l.inspection_source_line_id];
      if (lot) lot.processed += l.qty;
    }
  });
  Object.keys(L.dispatch).forEach(function (k) { const d = L.dispatch[k]; d.outstanding = d.sent - d.returned - d.scrapped - d.converted; });
  Object.keys(L.lots).forEach(function (k) { const o = L.lots[k]; o.unprocessed = o.qty - o.processed; });
}

// ------------------------------------------------------------------ building lines for each action
function trLineBase_(r, L) {
  r = r || {};
  const tool = L.toolById[trStr_(r.tool_id, 40)];
  if (!tool) throw new Error('Select the tool from the list.');
  if (tool.active === 'FALSE') throw new Error(tool.display_name + ' is archived and cannot be used.');
  const q = Number(r.qty);
  if (!isFinite(q) || q <= 0 || q !== Math.floor(q) || q > 1000000) throw new Error('Quantity must be a whole number above 0 (' + tool.display_name + ').');
  return {
    tool_id: tool.tool_id, qty: q, from_location: '', from_condition: '', to_location: '', to_condition: '',
    from_machine: trMc_(r.from_machine), to_machine: trMc_(r.to_machine), recipient: trStr_(r.recipient, 60),
    dispatch_line_id: '', inspection_source_line_id: '', inspector: '', inspection_ref: '', removal_reason: '',
    negative_stock_at_posting: 'FALSE', extra: {}
  };
}

function trCheckTransfer_(l, L, hdr) {
  const f = L.locs[l.from_location], t = L.locs[l.to_location], nm = L.toolById[l.tool_id].display_name;
  if (!f || !t || f.category === 'ACCOUNT' || t.category === 'ACCOUNT') throw new Error('A transfer must be between stock locations.');
  if (TR_CONDS.indexOf(l.from_condition) < 0 || TR_CONDS.indexOf(l.to_condition) < 0) throw new Error('Choose the condition for ' + nm + '.');
  if (l.to_condition === 'READY' && l.from_condition !== 'READY') throw new Error('A transfer cannot release Pending Inspection or Needs Rework tools into Ready. Use Inspection (' + nm + ').');
  if (t.category === 'FLOOR' && l.from_condition !== 'READY') throw new Error('Only Ready tools can be moved to the floor (' + nm + ').');
  if (l.from_location === l.to_location && l.from_condition !== l.to_condition) throw new Error('A condition change at the same place needs Inspection (' + nm + ').');
  const fAway = trAway_(f), tAway = trAway_(t);
  if (f.category === 'FLOOR' && t.category !== 'FLOOR' && !tAway) throw new Error('Use Return to bring tools back from the floor (' + nm + ').');
  if (fAway && !tAway && (l.to_location !== TR_ROOM || l.to_condition !== 'PENDING')) throw new Error('Tools coming back from rework or job work go to Tool Room, Pending Inspection (' + nm + ').');
  if (!fAway && tAway && !hdr.reference) throw new Error('Enter the job reference for tools sent out.');
  if (f.category === 'FLOOR' && t.category === 'FLOOR') {
    if (!l.from_machine && !l.to_machine) throw new Error('Enter the from-machine and/or to-machine for a floor movement.');
    if (l.from_machine && l.from_machine === l.to_machine) throw new Error('From-machine and to-machine are the same.');
  } else if (l.from_location === l.to_location && l.from_condition === l.to_condition) {
    throw new Error('Source and destination are the same (' + nm + ').');
  }
}

function trWhen_(p, now, S) {
  const raw = trStr_(p.effective_at, 20).replace(' ', 'T');
  const stamp = trFmt_(now, 'yyyy-MM-dd HH:mm');
  if (!raw) return { effective_at: stamp, late_reason: '' };
  if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(raw)) throw new Error('Enter a valid date and time.');
  const eff = raw.replace('T', ' ');
  if (eff > trFmt_(new Date(now.getTime() + 2 * 60000), 'yyyy-MM-dd HH:mm')) throw new Error('The movement time cannot be in the future.');
  let late = '';
  const hours = (now.getTime() - new Date(raw + ':00+05:30').getTime()) / 3600000;
  if (hours > (Number(S.late_entry_hours) || 24)) {
    late = trStr_(p.late_reason, 200);
    if (late.length < 3) throw new Error('This is a late entry. Enter the reason for the late entry.');
  }
  return { effective_at: eff, late_reason: late };
}

/** Turns what the screen sent into final movement lines. Throws a readable Error when something is wrong. */
function trBuild_(type, p, L, S, actor, now) {
  const when = trWhen_(p, now, S);
  const hdr = { purpose: '', reference: trStr_(p.reference, 80), notes: trStr_(p.notes, 300), effective_at: when.effective_at, late_reason: when.late_reason, reverses_txn_id: '' };
  const raw = Array.isArray(p.lines) ? p.lines : [];
  const lines = [];
  const base = function (r) { return trLineBase_(r, L); };
  const bucket = function (l, f, fc, t, tc) { l.from_location = f; l.from_condition = fc; l.to_location = t; l.to_condition = tc; return l; };

  switch (type) {
    case 'ISSUE': {
      hdr.purpose = trPurpose_(p.purpose || 'PRODUCTION_USE');
      if (hdr.purpose === 'OTHER' && !hdr.notes) throw new Error('Write the reason in Notes when the purpose is Other.');
      raw.forEach(function (r) { lines.push(bucket(base(r), TR_ROOM, 'READY', TR_FLOOR, 'READY')); });
      break;
    }
    case 'RETURN': {
      hdr.purpose = 'RETURN';
      raw.forEach(function (r) {
        const l = base(r), c = String(r.condition || '').toUpperCase(), why = String(r.removal_reason || '').toUpperCase();
        if (c !== 'PENDING' && c !== 'REWORK') throw new Error('Choose the condition of the returned tool.');
        if (TR_REMOVAL.indexOf(why) < 0) throw new Error('Choose the return reason.');
        if (why === 'OTHER' && !hdr.notes) throw new Error('Write the reason in Notes when the return reason is Other.');
        l.removal_reason = why;
        const rl = trStr_(r.reported_life, 20);
        if (rl !== '') {                                   // reported life must carry its unit and evidence
          const rv = Number(rl), unit = trStr_(r.life_unit, 30), ev = trStr_(r.life_evidence, 120);
          if (!isFinite(rv) || rv <= 0) throw new Error('Reported life must be a number above 0.');
          if (unit.length < 2) throw new Error('Enter the unit of the reported life (for example pieces or strokes).');
          if (ev.length < 2) throw new Error('Enter the evidence or reference for the reported life (counter reading, slip number).');
          l.extra = { label: 'reported life', reported_life: rv, life_unit: unit, life_evidence: ev };
        }
        lines.push(bucket(l, TR_FLOOR, 'READY', TR_ROOM, c));
      });
      break;
    }
    case 'PURCHASE_RECEIPT': {
      hdr.purpose = 'PURCHASE_RECEIPT';
      const supplier = trStr_(p.supplier, 80);
      if (supplier.length < 2) throw new Error('Enter the supplier.');
      if (!hdr.reference) throw new Error('Enter the receipt or challan reference.');
      raw.forEach(function (r) { const l = bucket(base(r), TR_ACC.SUPPLIER, '', TR_ROOM, 'PENDING'); l.extra.supplier = supplier; lines.push(l); });
      break;
    }
    case 'PRODUCTION_RECEIPT': {
      hdr.purpose = 'PRODUCTION_RECEIPT';
      if (!hdr.reference) throw new Error('Enter the production or work-order reference.');
      const mat = trStr_(p.material_ref, 80);
      raw.forEach(function (r) { const l = bucket(base(r), TR_ACC.PRODUCTION, '', TR_ROOM, 'PENDING'); if (mat) l.extra.material_ref = mat; lines.push(l); });
      break;
    }
    case 'TRANSFER': {
      hdr.purpose = trPurpose_(p.purpose);
      if (hdr.purpose === 'OTHER' && !hdr.notes) throw new Error('Write the reason in Notes when the purpose is Other.');
      raw.forEach(function (r) {
        const l = base(r);
        bucket(l, trStr_(r.from_location, 40), trStr_(r.from_condition, 10).toUpperCase(), trStr_(r.to_location, 40), trStr_(r.to_condition, 10).toUpperCase());
        l.dispatch_line_id = trStr_(r.dispatch_line_id, 40);
        l.inspection_source_line_id = trStr_(r.inspection_source_line_id, 40);
        trCheckTransfer_(l, L, hdr);
        lines.push(l);
      });
      break;
    }
    case 'INSPECT': {
      hdr.purpose = 'INSPECTION_RELEASE';
      const inspector = trStr_(p.inspector, 80), ref = trStr_(p.inspection_ref, 80);
      if (inspector.length < 2) throw new Error('Enter the inspector name.');
      if (!ref) throw new Error('Enter the inspection reference.');
      hdr.reference = ref;
      raw.forEach(function (r) {
        const lot = L.lots[trStr_(r.inspection_source_line_id, 40)];
        if (!lot) throw new Error('Select the receipt (inspection lot) to inspect.');
        const l = base({ tool_id: lot.line.tool_id, qty: r.qty });
        const loc = L.locs[lot.line.to_location];
        if (trAway_(loc)) throw new Error('Inspect the tool after it is received back in the Tool Room.');
        const out = String(r.outcome || '').toUpperCase();
        l.inspector = inspector; l.inspection_ref = ref; l.inspection_source_line_id = lot.id;
        if (out === 'ACCEPT') bucket(l, lot.line.to_location, 'PENDING', lot.line.to_location, 'READY');
        else if (out === 'REWORK') bucket(l, lot.line.to_location, 'PENDING', lot.line.to_location, 'REWORK');
        else if (out === 'SCRAP') {
          const why = trStr_(r.reason, 200);
          if (why.length < 3) throw new Error('Enter the scrap reason.');
          l.extra = { classification: 'SCRAP', reason: why, authorised_by: trAuth_(p.authorised_by, actor, S) };
          bucket(l, lot.line.to_location, 'PENDING', TR_ACC.SCRAP, '');
        } else throw new Error('Choose the inspection outcome.');
        l.extra.outcome = out;
        lines.push(l);
      });
      break;
    }
    case 'SCRAP': {
      hdr.purpose = 'SCRAP';
      const auth = trAuth_(p.authorised_by, actor, S), lossSeen = {};
      raw.forEach(function (r) {
        const l = base(r), cls = String(r.classification || 'SCRAP').toUpperCase();
        if (cls !== 'SCRAP' && cls !== 'LOSS') throw new Error('Choose scrap or loss.');
        const why = trStr_(r.reason, 200);
        if (why.length < 3) throw new Error('Enter the reason for the scrap or loss.');
        const who = trStr_(r.recipient, 60);
        if (who.length < 2) throw new Error('Enter the responsible person.');
        l.recipient = who;
        bucket(l, trStr_(r.from_location, 40), trStr_(r.from_condition, 10).toUpperCase(), cls === 'LOSS' ? TR_ACC.LOSS : TR_ACC.SCRAP, '');
        const fl = L.locs[l.from_location];
        if (!fl || fl.category === 'ACCOUNT') throw new Error('Choose where the tool is now.');
        if (TR_CONDS.indexOf(l.from_condition) < 0) throw new Error('Choose the condition.');
        l.dispatch_line_id = trStr_(r.dispatch_line_id, 40);
        l.inspection_source_line_id = trStr_(r.inspection_source_line_id, 40);
        l.extra = { classification: cls, reason: why, authorised_by: auth };
        if (hdr.reference) l.extra.loss_ref = hdr.reference;
        const ev = trStr_(r.loss_event, 20);
        if (ev) {                                          // one loss event = one stock deduction
          if (lossSeen[ev]) throw new Error('The same Tool loss event is used twice in this entry.');
          const used = L.lines.filter(function (x) { return !L.excluded[x.txn_id] && trExtra_(x).loss_event === ev; })[0];
          if (used) throw new Error('Tool loss event ' + ev + ' already has a stock deduction (' + used.txn_id + ').');
          lossSeen[ev] = 1; l.extra.loss_event = ev;
        }
        lines.push(l);
      });
      break;
    }
    case 'OPENING': {
      hdr.purpose = 'OPENING_BALANCE';
      if (!hdr.reference) throw new Error('Enter the cutover ID.');
      raw.forEach(function (r) {
        const l = base(r), basis = String(r.basis || '').toUpperCase();
        if (basis !== 'COUNTED' && basis !== 'ESTIMATED') throw new Error('Choose Counted or Estimated for the opening quantity.');
        const tl = L.locs[trStr_(r.to_location, 40)], tc = trStr_(r.to_condition, 10).toUpperCase();
        if (!tl || tl.category === 'ACCOUNT') throw new Error('Choose the location of the opening quantity.');
        if (TR_CONDS.indexOf(tc) < 0) throw new Error('Choose the condition of the opening quantity.');
        if (tl.category === 'FLOOR' && tc !== 'READY') throw new Error('Floor stock is always Ready.');
        l.extra = { basis: basis, cutover: hdr.reference };
        bucket(l, TR_ACC.OPENING, '', tl.location_id, tc);
        const dup = L.lines.some(function (x) {
          const t = L.txnById[x.txn_id];
          return !L.excluded[x.txn_id] && t && t.type === 'OPENING' && t.reference === hdr.reference && x.tool_id === l.tool_id && x.to_location === l.to_location && x.to_condition === l.to_condition;
        });
        if (dup) throw new Error('Opening quantity for ' + L.toolById[l.tool_id].display_name + ' at ' + tl.name + ' was already imported for cutover ' + hdr.reference + '.');
        lines.push(l);
      });
      break;
    }
    case 'ADJUSTMENT': {
      hdr.purpose = 'STOCK_ADJUSTMENT';
      if (hdr.notes.length < 3) throw new Error('Enter the reason for the adjustment.');
      const seenB = {};
      raw.forEach(function (r) {
        const tool = L.toolById[trStr_(r.tool_id, 40)];
        if (!tool) throw new Error('Select the tool from the list.');
        const loc = L.locs[trStr_(r.location, 40)], cond = trStr_(r.condition, 10).toUpperCase();
        if (!loc || loc.category === 'ACCOUNT') throw new Error('Choose the location.');
        if (TR_CONDS.indexOf(cond) < 0) throw new Error('Choose the condition.');
        const counted = Number(r.counted);
        if (!isFinite(counted) || counted < 0 || counted !== Math.floor(counted)) throw new Error('Counted quantity must be a whole number, 0 or more.');
        const k = tool.tool_id + '|' + loc.location_id + '|' + cond;
        if (seenB[k]) throw new Error('The same tool, location and condition appears twice.');
        seenB[k] = 1;
        const cur = L.bal[k] || 0;
        if (Number(r.expected_balance) !== cur) throw new Error('The balance of ' + tool.display_name + ' changed to ' + cur + ' since you opened this form. Refresh and check again.');
        const diff = counted - cur;
        if (diff === 0) throw new Error('No difference to adjust for ' + tool.display_name + '.');
        const l = base({ tool_id: tool.tool_id, qty: Math.abs(diff) });
        l.extra = { counted: counted, system_before: cur, difference: diff, reason: hdr.notes };
        if (diff > 0) bucket(l, TR_ACC.ADJUST, '', loc.location_id, cond); else bucket(l, loc.location_id, cond, TR_ACC.ADJUST, '');
        lines.push(l);
      });
      break;
    }
    case 'CONVERSION': {
      hdr.purpose = 'CONVERSION';
      if (!hdr.reference) throw new Error('Enter the job or dispatch reference for the conversion.');
      const ins = raw.filter(function (r) { return r.role === 'IN'; }), outs = raw.filter(function (r) { return r.role === 'OUT'; });
      if (!ins.length || !outs.length) throw new Error('Enter the old tool (input) and the new tool (output).');
      const sum = function (a) { return a.reduce(function (s, r) { return s + Number(r.qty || 0); }, 0); };
      if (sum(ins) !== sum(outs)) throw new Error('Conversion is one-for-one in this release: input and output quantities must match.');
      const inTools = {};
      ins.forEach(function (r) {
        const l = base(r);
        l.extra = { role: 'IN' };
        bucket(l, trStr_(r.from_location, 40), trStr_(r.from_condition, 10).toUpperCase(), TR_ACC.CONVERT, '');
        const fl = L.locs[l.from_location];
        if (!fl || fl.category === 'ACCOUNT') throw new Error('Choose where the old tool is.');
        if (TR_CONDS.indexOf(l.from_condition) < 0) throw new Error('Choose the condition of the old tool.');
        l.dispatch_line_id = trStr_(r.dispatch_line_id, 40);
        inTools[l.tool_id] = 1;
        lines.push(l);
      });
      outs.forEach(function (r) {
        const l = base(r);
        if (inTools[l.tool_id]) throw new Error('A conversion must create a different tool type.');
        const to = L.locs[trStr_(r.to_location, 40) || TR_ROOM];
        if (!to || to.category === 'ACCOUNT' || to.category === 'FLOOR' || trAway_(to)) throw new Error('The new tool is received in the Tool Room.');
        l.extra = { role: 'OUT' };
        bucket(l, TR_ACC.CONVERT, '', to.location_id, 'PENDING');
        lines.push(l);
      });
      break;
    }
    default:
      throw new Error('Unknown action.');
  }
  return { header: hdr, lines: lines };
}

// ------------------------------------------------------------------ validation (balances, links, rules)
function trValidate_(type, lines, L, S) {
  if (!lines.length) throw new Error('Add at least one line.');
  if (lines.length > TR_MAX_LINES) throw new Error('Too many lines in one entry (maximum ' + TR_MAX_LINES + ').');
  const rules = type !== 'REVERSAL';
  const run = {}, disp = {}, lot = {}, warnings = [];
  const cur = function (k) { return run[k] === undefined ? (L.bal[k] || 0) : run[k]; };
  lines.forEach(function (l) {
    const tool = L.toolById[l.tool_id], nm = tool ? tool.display_name : l.tool_id;
    const f = L.locs[l.from_location], t = L.locs[l.to_location];
    if (!f || !t || f.active === 'FALSE' || t.active === 'FALSE') throw new Error('Unknown or inactive location (' + nm + ').');
    [[f, l.from_condition], [t, l.to_condition]].forEach(function (x) {
      if (x[0].category === 'ACCOUNT') { if (x[1] !== '') throw new Error('Internal error: account condition.'); }
      else if (TR_CONDS.indexOf(x[1]) < 0) throw new Error('Choose the condition for ' + nm + '.');
      else if (x[0].category === 'FLOOR' && x[1] !== 'READY') throw new Error('Floor stock is always Ready (' + nm + ').');
    });
    if (rules) {
      const fAway = trAway_(f), tAway = trAway_(t);
      if (type === 'OPENING') {
        if (tAway) l.dispatch_line_id = '@SELF';
      } else if (type !== 'ADJUSTMENT') {
        if (!fAway && !trIsAcc_(l.from_location) && tAway) {
          l.dispatch_line_id = '@SELF';                                  // this line starts a new dispatch
        } else if (fAway) {
          const d = L.dispatch[l.dispatch_line_id];
          if (!l.dispatch_line_id || !d) throw new Error('Select the dispatch (its transaction number) for ' + nm + '.');
          if (d.line.tool_id !== l.tool_id) throw new Error(nm + ' does not match the selected dispatch.');
          if (!tAway) {
            const used = disp[d.id] || 0;
            if (l.qty > d.outstanding - used) throw new Error('Quantity ' + l.qty + ' of ' + nm + ' is more than the outstanding ' + (d.outstanding - used) + ' of dispatch ' + d.id + '.');
            disp[d.id] = used + l.qty;
          }
        }
      }
      if (l.inspection_source_line_id) {
        const lt = L.lots[l.inspection_source_line_id];
        if (!lt) throw new Error('Inspection lot ' + l.inspection_source_line_id + ' was not found (or it was reversed).');
        if (lt.line.tool_id !== l.tool_id) throw new Error(nm + ' does not match inspection lot ' + lt.id + '.');
        if (l.from_condition !== 'PENDING' || lt.line.to_location !== l.from_location) throw new Error('Lot ' + lt.id + ' is Pending Inspection at ' + L.locs[lt.line.to_location].name + '.');
        const used2 = lot[lt.id] || 0;
        if (l.qty > lt.unprocessed - used2) throw new Error('Quantity ' + l.qty + ' of ' + nm + ' is more than the ' + (lt.unprocessed - used2) + ' still to be inspected for lot ' + lt.id + '.');
        lot[lt.id] = used2 + l.qty;
      }
    }
    if (!trIsAcc_(l.from_location)) {
      const kf = l.tool_id + '|' + l.from_location + '|' + l.from_condition, before = cur(kf), after = before - l.qty;
      run[kf] = after;
      l.negative_stock_at_posting = after < 0 ? 'TRUE' : 'FALSE';
      if (after < 0) {
        if (S.allow_negative_stock !== 'TRUE') throw new Error('Not enough stock of ' + nm + ' at ' + f.name + ': balance ' + before + ', needed ' + l.qty + '.');
        warnings.push({ tool_id: l.tool_id, tool: nm, location: f.name, condition: l.from_condition, balance_after: after });
      }
    } else l.negative_stock_at_posting = 'FALSE';
    if (!trIsAcc_(l.to_location)) { const kt = l.tool_id + '|' + l.to_location + '|' + l.to_condition; run[kt] = cur(kt) + l.qty; }
  });
  return warnings;
}

// ------------------------------------------------------------------ posting (lock must already be held)
function trCheckRequestId_(id) {
  id = trStr_(id, 100);
  if (!/^[A-Za-z0-9_.:\-]{8,100}$/.test(id)) throw new Error('Missing or invalid request ID.');
  return id;
}
function trResult_(txnId, replay, warnings) {
  return { ok: true, txn_id: txnId, replay: !!replay, ledger_version: trVersion_(), warnings: warnings || [] };
}

function trWriteLines_(txnId, lines, cleanup) {
  if (trDbEnabled_()) {
    if (cleanup) trDbDeleteMoves_(txnId);
    const records = lines.map(function (l) {
      const row = {};
      TR_HEAD.moves.forEach(function (h) {
        const v = h === 'extra' ? (l.extra && Object.keys(l.extra).length ? JSON.stringify(l.extra) : '') : l[h];
        row[h] = (v === undefined || v === null) ? '' : String(v);
      });
      return row;
    });
    trDbInsertRows_('moves', records, false);
    return;
  }
  const sh = trSheet_('moves');
  if (cleanup) {                                  // retry after a partial write: remove whatever was written for this transaction
    const n = sh.getLastRow();
    if (n >= 2) {
      const ids = sh.getRange(2, 1, n - 1, 1).getValues();
      for (let i = ids.length - 1; i >= 0; i--) { if (String(ids[i][0]) === txnId) sh.deleteRow(i + 2); }
    }
  }
  const rows = lines.map(function (l) {
    return TR_HEAD.moves.map(function (h) {
      const v = h === 'extra' ? (l.extra && Object.keys(l.extra).length ? JSON.stringify(l.extra) : '') : l[h];
      return (v === undefined || v === null) ? '' : String(v);
    });
  });
  if (TR_CTX_.failMode === 'half') {              // used only by the self test
    const k = Math.max(1, Math.floor(rows.length / 2));
    sh.getRange(sh.getLastRow() + 1, 1, k, rows[0].length).setValues(rows.slice(0, k));
    TR_CTX_.failMode = '';
    throw new Error('Simulated failure while writing');
  }
  const start = sh.getLastRow() + 1;
  sh.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
  const back = sh.getRange(start, 1, rows.length, 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(back[i][0]) !== txnId || String(back[i][1]) !== lines[i].line_id) throw new Error('The write check failed. Nothing was committed. Please try again.');
  }
}
function trFinish_(txnId) {
  const row = trFindRow_('txns', 'txn_id', txnId);
  if (!row) throw new Error('Transaction header missing: ' + txnId);
  trSetCell_('txns', row, 'commit_state', 'COMMITTED');
  return trBump_();
}
function trRecover_(txnRow) {
  const lines = JSON.parse(txnRow.lines_json || '[]');
  if (!lines.length) throw new Error('Cannot recover ' + txnRow.txn_id + ': no saved lines.');
  trWriteLines_(txnRow.txn_id, lines, true);
  trFinish_(txnRow.txn_id);
}

/**
 * spec = { requestId, hashSource, type, actor, build: function (L, S) -> { header, lines, L? } }
 * Idempotent: the same request ID with the same content returns the first result.
 */
function trCommitFlow_(spec) {
  const S = trSettings_();
  const L = trLoadLedger_();
  const hash = trHash_(trStable_(spec.hashSource));
  const existing = L.txnRows.filter(function (r) { return r.request_id === spec.requestId; })[0];
  if (existing) {
    if (existing.payload_hash !== hash) throw new Error('This request ID was already used for a different entry. Refresh and try again.');
    if (existing.commit_state !== 'COMMITTED') trRecover_(existing);
    return trResult_(existing.txn_id, true, []);
  }
  const now = trNow_();
  const built = spec.build(L, S, now);
  const lines = built.lines, h = built.header;
  const warnings = trValidate_(spec.type, lines, built.L || L, S);
  const txnId = 'TR-' + trPad_(L.maxSeq + 1, 6);
  lines.forEach(function (l, i) {
    l.txn_id = txnId; l.line_id = txnId + '-L' + (i + 1);
    if (l.dispatch_line_id === '@SELF') l.dispatch_line_id = l.line_id;
  });
  const row = {
    txn_id: txnId, request_id: spec.requestId, payload_hash: hash, schema_version: '1', type: spec.type, purpose: h.purpose,
    effective_at: h.effective_at, recorded_at: trFmt_(now, 'yyyy-MM-dd HH:mm:ss'), recorded_by: spec.actor.email, reference: h.reference || '',
    notes: h.notes || '', reverses_txn_id: h.reverses_txn_id || '', commit_state: 'PENDING', expected_line_count: String(lines.length),
    late_reason: h.late_reason || '', lines_json: JSON.stringify(lines)
  };
  if (row.lines_json.length > 48000) throw new Error('This entry is too large. Split it into smaller entries.');
  trAppend_('txns', [row]);                         // 1. header as PENDING
  trWriteLines_(txnId, lines, false);                // 2. all lines, verified
  trFinish_(txnId);                                  // 3. mark COMMITTED (stock counts it only from here)
  return trResult_(txnId, false, warnings);
}

// ------------------------------------------------------------------ public: post, reverse, correct
function postTransaction(p) {
  p = p || {};
  return trLocked_(function () {
    const actor = trActor_(), type = String(p.type || '').toUpperCase();
    const src = JSON.parse(JSON.stringify(p)); delete src.request_id;
    return trCommitFlow_({
      requestId: trCheckRequestId_(p.request_id), hashSource: src, type: type, actor: actor,
      build: function (L, S, now) { return trBuild_(type, p, L, S, actor, now); }
    });
  });
}

function trReverseLines_(origLines) {
  return origLines.map(function (l) {
    return {
      tool_id: l.tool_id, qty: l.qty,
      from_location: l.to_location, from_condition: l.to_condition, to_location: l.from_location, to_condition: l.from_condition,
      from_machine: l.to_machine, to_machine: l.from_machine, recipient: '', dispatch_line_id: l.dispatch_line_id, inspection_source_line_id: l.inspection_source_line_id,
      inspector: '', inspection_ref: '', removal_reason: '', negative_stock_at_posting: 'FALSE', extra: { reversal_of: l.line_id }
    };
  });
}
function trCheckReversible_(L, txnId, reason) {
  const orig = L.txnById[txnId];
  if (!orig || orig.commit_state !== 'COMMITTED') throw new Error('Transaction ' + txnId + ' was not found.');
  if (orig.type === 'REVERSAL') throw new Error('A reversal cannot be reversed. Post the entry again instead.');
  if (L.reversedBy[txnId]) throw new Error(txnId + ' was already reversed by ' + L.reversedBy[txnId] + '.');
  if (trStr_(reason, 300).length < 3) throw new Error('Enter the reason for the reversal.');
  const ids = {};
  (L.byTxn[txnId] || []).forEach(function (l) { ids[l.line_id] = true; });
  const dep = {};
  L.lines.forEach(function (l) {
    if (L.excluded[l.txn_id] || l.txn_id === txnId) return;
    if ((l.dispatch_line_id && ids[l.dispatch_line_id]) || (l.inspection_source_line_id && ids[l.inspection_source_line_id])) dep[l.txn_id] = 1;
  });
  if (Object.keys(dep).length) throw new Error('Reverse the dependent entries first: ' + Object.keys(dep).join(', ') + '.');
  return orig;
}

function reverseTransaction(p) {
  p = p || {};
  return trLocked_(function () {
    const actor = trActor_();
    const txnId = trStr_(p.txn_id, 40), reason = trStr_(p.reason, 300);
    return trCommitFlow_({
      requestId: trCheckRequestId_(p.request_id), hashSource: { reverse: txnId, reason: reason }, type: 'REVERSAL', actor: actor,
      build: function (L, S, now) {
        trCheckReversible_(L, txnId, reason);
        return {
          header: { purpose: 'REVERSAL', reference: txnId, notes: reason, effective_at: trFmt_(now, 'yyyy-MM-dd HH:mm'), late_reason: '', reverses_txn_id: txnId },
          lines: trReverseLines_(L.byTxn[txnId] || [])
        };
      }
    });
  });
}

/** Correct a posted entry: linked reversal + replacement with new quantities. p = { txn_id, reason, qtys: {line_id: newQty}, request_id } */
function correctTransaction(p) {
  p = p || {};
  return trLocked_(function () {
    const actor = trActor_();
    const reqId = trCheckRequestId_(p.request_id), txnId = trStr_(p.txn_id, 40), reason = trStr_(p.reason, 300);
    const qtys = p.qtys || {};
    const repReq = reqId + '-N', revReq = reqId + '-R';
    let L = trLoadLedger_();
    const hashAll = trHash_(trStable_({ correct: txnId, reason: reason, qtys: qtys }));
    const rep = L.txnRows.filter(function (r) { return r.request_id === repReq; })[0];
    if (rep) {
      if (rep.payload_hash !== hashAll) throw new Error('This request ID was already used for a different entry. Refresh and try again.');
      if (rep.commit_state !== 'COMMITTED') trRecover_(rep);
      return trResult_(rep.txn_id, true, []);
    }
    const orig = L.txnById[txnId];
    if (!orig) throw new Error('Transaction ' + txnId + ' was not found.');
    if (['ADJUSTMENT', 'CONVERSION', 'REVERSAL'].indexOf(orig.type) > -1) throw new Error('This kind of entry can only be reversed, not corrected. Reverse it and post it again.');
    const origLines = (L.byTxn[txnId] || []);
    const makeReplacement = function () {
      const out = [];
      origLines.forEach(function (l) {
        const nq = qtys[l.line_id] === undefined ? l.qty : Number(qtys[l.line_id]);
        if (!isFinite(nq) || nq < 0 || nq !== Math.floor(nq)) throw new Error('Quantities must be whole numbers, 0 or more.');
        if (nq === 0) return;
        const c = JSON.parse(JSON.stringify({
          tool_id: l.tool_id, qty: nq, from_location: l.from_location, from_condition: l.from_condition, to_location: l.to_location, to_condition: l.to_condition,
          from_machine: l.from_machine, to_machine: l.to_machine, recipient: l.recipient, dispatch_line_id: l.dispatch_line_id === l.line_id ? '@SELF' : l.dispatch_line_id,
          inspection_source_line_id: l.inspection_source_line_id, inspector: l.inspector, inspection_ref: l.inspection_ref, removal_reason: l.removal_reason,
          negative_stock_at_posting: 'FALSE', extra: trExtra_(l)
        }));
        out.push(c);
      });
      if (!out.length) throw new Error('All quantities are zero. Use Reverse instead.');
      return out;
    };
    let revRow = L.txnRows.filter(function (r) { return r.request_id === revReq; })[0];
    const S = trSettings_();
    if (!revRow) {
      trCheckReversible_(L, txnId, reason);
      // dry run: check the replacement against the ledger as it will be after the reversal
      const rl = trReverseLines_(origLines).map(function (l, i) { return Object.assign(l, { txn_id: '__virtual', line_id: '__v' + i, qty: Number(l.qty) }); });
      const L2 = Object.assign({}, L);
      L2.committed = L.committed.concat([{ txn_id: '__virtual', type: 'REVERSAL', reverses_txn_id: txnId, commit_state: 'COMMITTED' }]);
      L2.lines = L.lines.concat(rl);
      trDerive_(L2);
      trValidate_(orig.type, makeReplacement(), L2, S);
      trCommitFlow_({
        requestId: revReq, hashSource: { reverse: txnId, reason: reason }, type: 'REVERSAL', actor: actor,
        build: function (LL, SS, now) {
          return { header: { purpose: 'REVERSAL', reference: txnId, notes: 'Correction: ' + reason, effective_at: trFmt_(now, 'yyyy-MM-dd HH:mm'), late_reason: '', reverses_txn_id: txnId }, lines: trReverseLines_(LL.byTxn[txnId] || []) };
        }
      });
    }
    return trCommitFlow_({
      requestId: repReq, hashSource: { correct: txnId, reason: reason, qtys: qtys }, type: orig.type, actor: actor,
      build: function (LL, SS, now) {
        return {
          header: { purpose: orig.purpose, reference: orig.reference, notes: ('Correction of ' + txnId + ': ' + reason).substring(0, 300), effective_at: orig.effective_at, late_reason: 'Correction', reverses_txn_id: '' },
          lines: makeReplacement()
        };
      }
    });
  });
}

// ------------------------------------------------------------------ public: read endpoints
function getLedgerVersion() { return { version: trVersion_() }; }

function getToolRoomInit() {
  const setup = trDbEnabled_() || !!(TR_CTX_.ssId || TR_CTX_.ss || PropertiesService.getScriptProperties().getProperty('TR_SS_ID'));
  if (!setup) return { setup: false };
  const S = trSettings_(), actor = trActor_(), locs = trRows_('locs');
  return {
    setup: true, actor: actor, version: Number(S.ledger_version) || 0, now: trFmt_(trNow_(), 'yyyy-MM-dd HH:mm'),
    locations: locs.map(function (r) { return { id: r.location_id, name: r.name, category: r.category, active: r.active !== 'FALSE' }; }),
    settings: {
      allow_negative_stock: S.allow_negative_stock === 'TRUE', use_ledger_for_planning: S.use_ledger_for_planning === 'TRUE',
      cutover_time: S.cutover_time, cutover_ref: S.cutover_ref, inspectors: trList_(S.inspectors),
    }
  };
}

function trCondSum_(buckets, locs, pick) {
  return buckets.reduce(function (s, b) { return s + (pick(b, locs[b.loc]) ? b.qty : 0); }, 0);
}

function getStock(p) {
  p = p || {};
  const asOf = trStr_(p.as_of, 16).replace('T', ' ');
  const includeLate = p.include_late !== false;
  let version = trVersion_();
  const cacheKey = function (v) { return 'tr_stock_' + v + '_' + (asOf || 'now') + '_' + (includeLate ? 'late' : 'onTime'); };
  const cached = readCache_(cacheKey(version));
  if (cached) {
    cached.asOf = trFmt_(trNow_(), 'yyyy-MM-dd HH:mm:ss');
    return cached;
  }
  const L = trLoadLedger_({ asOf: asOf, includeLate: includeLate });
  version = trVersion_();
  let lateEntries = 0;
  if (asOf) L.txnRows.forEach(function (r) { if (r.commit_state === 'COMMITTED' && String(r.effective_at).substring(0, 16) <= asOf && String(r.recorded_at).substring(0, 16) > asOf) lateEntries++; });
  const per = {};
  Object.keys(L.bal).forEach(function (k) {
    const q = L.bal[k];
    if (!q) return;
    const a = k.split('|');
    (per[a[0]] = per[a[0]] || []).push({ loc: a[1], cond: a[2], qty: q });
  });
  const tools = L.tools.map(function (t) {
    const b = per[t.tool_id] || [];
    const room = function (c) { return trCondSum_(b, L.locs, function (x) { return x.loc === TR_ROOM && x.cond === c; }); };
    return {
      tool_id: t.tool_id, product_code: t.product_code, tool_name: t.tool_name, display_name: t.display_name, specs: t.specs, item_type: t.item_type,
      default_source: t.default_source, machines: t.machines, planned_life: t.planned_life, active: t.active !== 'FALSE',
      ready: room('READY'), pending: room('PENDING'), rework: room('REWORK'),
      floor: trCondSum_(b, L.locs, function (x) { return x.loc === TR_FLOOR; }),
      internal: trCondSum_(b, L.locs, function (x, l) { return l && l.category === 'INTERNAL_REWORK'; }),
      external: trCondSum_(b, L.locs, function (x, l) { return l && l.category === 'EXTERNAL'; }),
      owned: trCondSum_(b, L.locs, function () { return true; }),
      negative: b.some(function (x) { return x.qty < 0; }),
      opening: L.opening[t.tool_id] || '',
      buckets: b.map(function (x) { return [x.loc, x.cond, x.qty]; })
    };
  });
  const result = { version: version, asOf: trFmt_(trNow_(), 'yyyy-MM-dd HH:mm:ss'), as_of: asOf, late_included: includeLate, late_entries: lateEntries, tools: tools };
  writeCache_(cacheKey(version), result);
  return result;
}

function trLabel_(L, loc, cond) {
  const n = L.locs[loc] ? L.locs[loc].name : loc;
  const c = { READY: 'Ready', PENDING: 'Pending Inspection', REWORK: 'Needs Rework' }[cond];
  return c ? n + ' / ' + c : n;
}
function trDays_(stamp, now) {
  const d = new Date(String(stamp).replace(' ', 'T') + '+05:30');
  return isNaN(d.getTime()) ? 0 : Math.max(0, Math.floor((now.getTime() - d.getTime()) / 86400000));
}

/** p = { q, type, machine, tool_id, from, to (yyyy-MM-dd), limit, offset } */
function trHistoryBuild_(p) {
  p = p || {};
  const L = trLoadLedger_();
  const q = trStr_(p.q, 100).toLowerCase(), type = trStr_(p.type, 30).toUpperCase(), mc = trMc_(p.machine), tid = trStr_(p.tool_id, 40);
  const from = trStr_(p.from, 10), to = trStr_(p.to, 10);
  const limit = Math.min(Number(p.limit) || 200, 5000), offset = Math.max(Number(p.offset) || 0, 0);
  const rows = [];
  for (let i = L.committed.length - 1; i >= 0; i--) {
    const t = L.committed[i];
    if (type && t.type !== type) continue;
    const day = String(t.effective_at).substring(0, 10);
    if (from && day < from) continue;
    if (to && day > to) continue;
    (L.byTxn[t.txn_id] || []).forEach(function (l) {
      if (tid && l.tool_id !== tid) return;
      if (mc && l.from_machine !== mc && l.to_machine !== mc) return;
      const tool = L.toolById[l.tool_id], x = trExtra_(l);
      const detail = Object.keys(x).map(function (k) { return k + ': ' + x[k]; }).join('; ');
      const row = {
        txn_id: t.txn_id, line_id: l.line_id, type: t.type, effective_at: t.effective_at, recorded_at: t.recorded_at, recorded_by: t.recorded_by,
        tool_id: l.tool_id, tool: tool ? tool.display_name : l.tool_id, qty: l.qty,
        from: trLabel_(L, l.from_location, l.from_condition), to: trLabel_(L, l.to_location, l.to_condition),
        purpose: t.purpose, from_machine: l.from_machine, to_machine: l.to_machine, recipient: l.recipient, inspector: l.inspector, inspection_ref: l.inspection_ref,
        reference: t.reference, notes: t.notes, negative: l.negative_stock_at_posting === 'TRUE', removal_reason: l.removal_reason, detail: detail,
        late_reason: t.late_reason, reverses: t.reverses_txn_id, dispatch: l.dispatch_line_id,
        status: L.reversedBy[t.txn_id] ? 'REVERSED' : (t.type === 'REVERSAL' ? 'REVERSAL' : '')
      };
      if (q) {
        const hay = [row.txn_id, row.type, row.tool, row.from, row.to, row.purpose, row.from_machine, row.to_machine, row.recipient, row.inspector, row.inspection_ref, row.reference, row.notes, row.recorded_by, row.detail, row.removal_reason].join(' ').toLowerCase();
        if (q.split(/\s+/).some(function (w) { return hay.indexOf(w) < 0; })) return;
      }
      rows.push(row);
    });
  }
  return { version: trVersion_(), total: rows.length, rows: rows.slice(offset, offset + limit) };
}

function getHistory(p) {
  p = p || {};
  if (TR_CTX_.ssId) return trHistoryBuild_(p);
  const key = 'tr_hist_' + trVersion_() + '_' + trHash_(trStable_(p)).substring(0, 20);
  const cached = readCache_(key);
  if (cached) return cached;
  const res = trHistoryBuild_(p);
  writeCache_(key, res);
  return res;
}

function getPendingWork() {
  const version = trVersion_();
  const txnRows = trLastRow_('txns'), moveRows = trLastRow_('moves');
  const bomData = loadSheetData_(false);
  const dieEdits = getDieOverlays_().dbEdits || {};
  const cacheKey = 'tr_pending_' + version + '_' + txnRows + '_' + moveRows + '_' +
    trHash_(String(bomData.loadedAt || '') + '|' + trStable_(dieEdits)).substring(0, 16);
  const cached = readCache_(cacheKey);
  if (cached) return cached;

  const L = trLoadLedger_(), now = trNow_();
  const lots = [], dispatches = [], negatives = [];
  Object.keys(L.lots).forEach(function (k) {
    const o = L.lots[k];
    if (o.unprocessed <= 0) return;
    const t = L.txnById[o.line.txn_id], tool = L.toolById[o.line.tool_id];
    lots.push({ lot_id: o.id, txn_id: o.line.txn_id, type: t ? t.type : '', tool_id: o.line.tool_id, tool: tool ? tool.display_name : o.line.tool_id, qty: o.qty, unprocessed: o.unprocessed,
      location: o.line.to_location, location_name: L.locs[o.line.to_location].name, recorded_at: t ? t.recorded_at : '', age_days: t ? trDays_(t.recorded_at, now) : 0, reference: t ? t.reference : '', by: t ? t.recorded_by : '' });
  });
  Object.keys(L.dispatch).forEach(function (k) {
    const d = L.dispatch[k];
    if (d.outstanding <= 0) return;
    const t = L.txnById[d.line.txn_id], tool = L.toolById[d.line.tool_id];
    dispatches.push({ dispatch_id: d.id, txn_id: d.line.txn_id, tool_id: d.line.tool_id, tool: tool ? tool.display_name : d.line.tool_id, sent: d.sent, returned: d.returned, scrapped: d.scrapped, converted: d.converted,
      outstanding: d.outstanding, location: d.loc, location_name: L.locs[d.loc].name, recorded_at: t ? t.recorded_at : '', age_days: t ? trDays_(t.recorded_at, now) : 0, reference: t ? t.reference : '', purpose: t ? t.purpose : '', by: t ? t.recorded_by : '' });
  });
  Object.keys(L.bal).forEach(function (k) {
    if (L.bal[k] >= 0) return;
    const a = k.split('|'), tool = L.toolById[a[0]];
    negatives.push({ tool_id: a[0], tool: tool ? tool.display_name : a[0], location: a[1], condition: a[2], label: trLabel_(L, a[1], a[2]), qty: L.bal[k] });
  });
  const byAge = function (x, y) { return y.age_days - x.age_days; };
  lots.sort(byAge); dispatches.sort(byAge);
  let conflicts = [], incomplete = [];
  try { conflicts = trSyncPreview_(L).groups.filter(function (g) { return g.status === 'REVIEW'; }).slice(0, 100); } catch (e) {}
  L.txnRows.forEach(function (r) { if (r.commit_state !== 'COMMITTED') incomplete.push({ txn_id: r.txn_id, type: r.type, recorded_at: r.recorded_at, recorded_by: r.recorded_by, request_id: r.request_id, lines: r.expected_line_count }); });
  const result = { version: trVersion_(), lots: lots, dispatches: dispatches, negatives: negatives, conflicts: conflicts, incomplete: incomplete };
  writeCache_(cacheKey, result);
  return result;
}

// ------------------------------------------------------------------ catalogue (tools from the effective Fo Die BOM)
/** The Fo Die BOM as the app shows it: sheet values with the saved web edits (renamed parts etc.) applied. */
function trEffectiveDieLines_() {
  if (TR_CTX_.bomLines) return TR_CTX_.bomLines;
  const d = loadSheetData_(false), ov = (getDieOverlays_().dbEdits || {});
  const c = d.die.cols;
  return d.die.rows.map(function (r) {
    const o = {};
    c.forEach(function (k, i) { o[k] = r[i]; });
    o.sheetPart = o.part;
    const e = ov[o.row];
    if (e && e.chk && String(e.chk.item) === String(o.item) && String(e.chk.mc) === String(o.mc) && String(e.chk.part) === String(o.part) && String(e.chk.specs) === String(o.specs)) {
      ['part', 'specs', 'life', 'source'].forEach(function (k) { if (e.f[k] !== undefined) o[k] = e.f[k]; });
    }
    return o;
  });
}
function trLineId_(r) { return trKey_(r.item, r.sheetPart) + '#' + trNorm_(r.specs).toLowerCase() + '#' + trNorm_(r.mc).toLowerCase(); }
function trDistinct_(arr) {
  const m = {}, out = [];
  arr.forEach(function (v) { const s = trNorm_(v); if (s && s !== '-' && !m[s.toLowerCase()]) { m[s.toLowerCase()] = 1; out.push(s); } });
  return out;
}
function trSyncPreview_(L) {
  const lines = trEffectiveDieLines_(), g = {};
  let invalid = 0, blankCode = 0;
  lines.forEach(function (r) {
    if (!trNorm_(r.partCode)) blankCode++;
    const item = trNorm_(r.item), part = trNorm_(r.part);
    if (!item || !part) { invalid++; return; }
    const key = trKey_(item, part);
    (g[key] = g[key] || { key: key, product: item, name: part, lines: [] }).lines.push(r);
  });
  const groups = [];
  let mapped = 0, repeated = 0;
  Object.keys(g).forEach(function (key) {
    const x = g[key], ls = x.lines;
    if (ls.length > 1) repeated++;
    const alt = ls.map(function (r) { return trKey_(r.item, r.sheetPart); });
    const hit = L.toolByKey[key] || alt.map(function (k) { return L.toolByKey[k]; }).filter(Boolean)[0] || ls.map(function (r) { return L.bomMap[trLineId_(r)]; }).filter(Boolean)[0];
    if (hit) { mapped++; return; }
    const specs = trDistinct_(ls.map(function (r) { return r.specs; })), machines = trDistinct_(ls.map(function (r) { return r.mc; })), lives = trDistinct_(ls.map(function (r) { return r.life; }));
    groups.push({
      key: key, display: x.product + '/' + x.name, product: x.product, name: x.name, n: ls.length, specs: specs, machines: machines, lives: lives,
      sources: trDistinct_(ls.map(function (r) { return r.source; })), types: trDistinct_(ls.map(function (r) { return r.type; })),
      partCodes: trDistinct_(ls.map(function (r) { return r.partCode; })), bomRows: ls.map(function (r) { return { id: trLineId_(r), row: r.row, life: r.life, mc: r.mc, part: r.sheetPart }; }), rows: ls.slice(0, 12).map(function (r) { return r.row; }),
      status: ls.length > 1 ? 'REVIEW' : 'NEW', conflict: specs.length > 1 || machines.length > 1 || lives.length > 1
    });
  });
  groups.sort(function (a, b) { return a.display < b.display ? -1 : 1; });
  return { summary: { lines: lines.length, keys: Object.keys(g).length, repeated: repeated, blankPartCode: blankCode, invalid: invalid, mapped: mapped, newKeys: groups.filter(function (x) { return x.status === 'NEW'; }).length, review: groups.filter(function (x) { return x.status === 'REVIEW'; }).length }, groups: groups };
}
function previewBOMSync() {
  return trSyncPreview_(trLoadLedger_());
}
/** p = { keys: [..], decisions: { key: 'MERGE' } }.  Repeated keys need an explicit MERGE decision. */
function applyBOMMapping(p) {
  p = p || {};
  return trLocked_(function () {
    const actor = trActor_();
    trEnsureTab_('bommap');
    const L = trLoadLedger_(), pv = trSyncPreview_(L), by = {};
    pv.groups.forEach(function (g) { by[g.key] = g; });
    let seq = 0;
    L.tools.forEach(function (t) { const m = /^TL-(\d+)$/.exec(t.tool_id); if (m) seq = Math.max(seq, Number(m[1])); });
    const rows = [], skipped = [], maprows = [], seenMap = {}, stamp = trFmt_(trNow_(), 'yyyy-MM-dd HH:mm');
    (p.keys || []).forEach(function (key) {
      const g = by[key];
      if (!g) { skipped.push({ key: key, reason: 'Already in the catalogue or not in the BOM.' }); return; }
      if (g.status === 'REVIEW' && !(p.decisions && p.decisions[key] === 'MERGE')) { skipped.push({ key: key, reason: 'Review needed: repeated in the BOM. Choose Merge to make one stock type.' }); return; }
      seq++;
      g.bomRows.forEach(function (b) {
        if (seenMap[b.id]) return;
        seenMap[b.id] = 1;
        maprows.push({ stable_bom_line_id: b.id, tool_id: 'TL-' + trPad_(seq, 5), source_sheet_id: (typeof SHEET_ID !== 'undefined' ? SHEET_ID : ''), source_reference: 'Fo Die BOM row ' + b.row, aliases: trKey_(g.product, b.part), planned_life: b.life, life_unit: '', applicable_machine: b.mc });
      });
      rows.push({
        tool_id: 'TL-' + trPad_(seq, 5), key: g.key, product_code: g.product, tool_name: g.name, display_name: g.display,
        specs: g.specs.join(' | ').substring(0, 250), item_type: g.types[0] || '', default_source: g.sources[0] || '', machines: g.machines.join(', ').substring(0, 250),
        planned_life: g.lives.join(' / '), life_unit: '', aliases: '', part_code: g.partCodes.join(' ; ').substring(0, 250), active: 'TRUE', created_at: stamp, created_by: actor.email
      });
    });
    trAppend_('tools', rows);
    trAppend_('bommap', maprows);
    if (rows.length) trBump_();
    return { created: rows.length, skipped: skipped };
  });
}
function getToolCatalogue() {
  return trLoadLedger_().tools.map(function (t) { return { tool_id: t.tool_id, product_code: t.product_code, tool_name: t.tool_name, display_name: t.display_name, active: t.active !== 'FALSE', aliases: t.aliases }; });
}
/** Renaming keeps tool_id and all history. The old name stays as an alias so the BOM line still maps. p = { tool_id, product_code, tool_name } */
function renameTool(p) {
  p = p || {};
  return trLocked_(function () {
    const L = trLoadLedger_(), t = L.toolById[trStr_(p.tool_id, 40)];
    if (!t) throw new Error('Tool not found.');
    const prod = trNorm_(p.product_code || t.product_code), name = trNorm_(p.tool_name || t.tool_name);
    if (!prod || !name) throw new Error('Enter the product code and the tool name.');
    const key = trKey_(prod, name);
    if (key !== t.key && L.toolByKey[key]) throw new Error('Another tool already uses this name.');
    const row = trFindRow_('tools', 'tool_id', t.tool_id);
    const aliases = String(t.aliases || '').split(';;').filter(Boolean);
    if (key !== t.key && aliases.indexOf(t.key) < 0) aliases.push(t.key);
    trSetCell_('tools', row, 'key', key); trSetCell_('tools', row, 'product_code', prod); trSetCell_('tools', row, 'tool_name', name);
    trSetCell_('tools', row, 'display_name', prod + '/' + name); trSetCell_('tools', row, 'aliases', aliases.join(';;'));
    trBump_();
    return { ok: true, display_name: prod + '/' + name };
  });
}
function archiveTool(p) {
  p = p || {};
  return trLocked_(function () {
    const L = trLoadLedger_(), t = L.toolById[trStr_(p.tool_id, 40)];
    if (!t) throw new Error('Tool not found.');
    const active = p.active === true;
    if (!active) {
      const owned = Object.keys(L.bal).filter(function (k) { return k.split('|')[0] === t.tool_id && L.bal[k] !== 0; });
      if (owned.length) throw new Error('This tool still has stock or a negative balance. Clear it first (adjustment), then archive.');
    }
    trSetCell_('tools', trFindRow_('tools', 'tool_id', t.tool_id), 'active', active ? 'TRUE' : 'FALSE');
    trBump_();
    return { ok: true };
  });
}
function addVendor(p) {
  p = p || {};
  return trLocked_(function () {
    const actor = trActor_();
    const name = trNorm_(p.name).substring(0, 60);
    if (name.length < 2) throw new Error('Enter the vendor name.');
    if (['tool room', 'floor', 'internal rework'].indexOf(name.toLowerCase()) > -1) throw new Error('This name is reserved.');
    const locs = trRows_('locs');
    const hit = locs.filter(function (r) { return r.category === 'EXTERNAL' && r.name.toLowerCase() === name.toLowerCase(); })[0];
    if (hit) return { id: hit.location_id, name: hit.name, existed: true };
    const id = 'VEN_' + name.toUpperCase().replace(/[^A-Z0-9]+/g, '_').replace(/^_|_$/g, '').substring(0, 30);
    if (locs.some(function (r) { return r.location_id === id; })) throw new Error('A vendor with a very similar name exists. Use a different name.');
    trAppend_('locs', [{ location_id: id, name: name, category: 'EXTERNAL', vendor_id: id, included_in_owned_stock: 'TRUE', active: 'TRUE' }]);
    trBump_();
    return { id: id, name: name, existed: false };
  });
}
function saveToolRoomSettings(p) {
  p = p || {};
  return trLocked_(function () {
    trPutSetting_('inspectors', trList_(p.inspectors).join(','));
    trPutSetting_('allow_negative_stock', p.allow_negative_stock ? 'TRUE' : 'FALSE');
    trPutSetting_('use_ledger_for_planning', p.use_ledger_for_planning ? 'TRUE' : 'FALSE');
    trPutSetting_('cutover_time', trStr_(p.cutover_time, 30));
    trPutSetting_('cutover_ref', trStr_(p.cutover_ref, 60));
    trBump_();
    return { ok: true };
  });
}
function getPendingTransactions() {
  return trRows_('txns').filter(function (r) { return r.commit_state !== 'COMMITTED'; }).map(function (r) { return { txn_id: r.txn_id, type: r.type, recorded_at: r.recorded_at, recorded_by: r.recorded_by, lines: r.expected_line_count }; });
}
function recoverTransaction(p) {
  p = p || {};
  return trLocked_(function () {
    const r = trRows_('txns').filter(function (x) { return x.txn_id === trStr_(p.txn_id, 40); })[0];
    if (!r) throw new Error('Transaction not found.');
    if (r.commit_state === 'COMMITTED') return { ok: true, already: true };
    trRecover_(r);
    return { ok: true };
  });
}
/** Stock is always calculated from committed movements, so there is nothing to rebuild. This checks and refreshes every screen. */
function rebuildStock() {
  return trLocked_(function () {
    const L = trLoadLedger_();
    trBump_();
    return { lines: L.lines.length, transactions: L.committed.length, negative_buckets: Object.keys(L.bal).filter(function (k) { return L.bal[k] < 0; }).length };
  });
}

/** For the planning screens: which BOM names map to which tool, and the Tool Room Ready quantity. */
function getToolRoomPlanning() {
  const setup = trDbEnabled_() || !!(TR_CTX_.ssId || TR_CTX_.ss || PropertiesService.getScriptProperties().getProperty('TR_SS_ID'));
  if (!setup) return { enabled: false };
  const S = trSettings_();
  if (S.use_ledger_for_planning !== 'TRUE') return { enabled: false };
  const L = trLoadLedger_(), map = {}, stock = {};
  L.tools.forEach(function (t) {
    if (t.active === 'FALSE') return;
    map[t.key] = t.tool_id;
    String(t.aliases || '').split(';;').forEach(function (a) { if (a) map[a] = t.tool_id; });
    stock[t.tool_id] = { ready: Math.max(0, L.bal[t.tool_id + '|' + TR_ROOM + '|READY'] || 0), pending: L.bal[t.tool_id + '|' + TR_ROOM + '|PENDING'] || 0, floor: L.bal[t.tool_id + '|' + TR_FLOOR + '|READY'] || 0, migrated: !!L.opening[t.tool_id] };
  });
  return { enabled: true, version: Number(S.ledger_version) || 0, map: map, stock: stock };
}

// ------------------------------------------------------------------ Tool loss link and usage report
/** Recent rows of the Tool Loss tab so a scrap / loss entry can be linked to one loss event. */
function getLossEvents() {
  const rows = TR_CTX_.lossRows || (loadSheetData_(false).loss.rows.map(function (r) { const o = {}; loadSheetData_(false).loss.cols.forEach(function (c, i) { o[c] = r[i]; }); return o; }));
  const L = trLoadLedger_(), used = {};
  L.lines.forEach(function (x) { if (!L.excluded[x.txn_id]) { const e = trExtra_(x).loss_event; if (e) used[e] = x.txn_id; } });
  return rows.slice(-300).reverse().map(function (o) {
    return { id: String(o.row), label: [o.date, o.mc, o.tool, o.cause].filter(Boolean).join(' | '), used_by: used[String(o.row)] || '' };
  });
}

/** Issues, returns (with reasons), rework / job work sent and scrap by tool for a period. Reversal pairs are left out. p = { from, to } as yyyy-MM-dd */
function getUsageReport(p) {
  p = p || {};
  const L = trLoadLedger_(), from = trStr_(p.from, 10), to = trStr_(p.to, 10), by = {};
  const get = function (id) { return by[id] || (by[id] = { tool_id: id, tool: L.toolById[id] ? L.toolById[id].display_name : id, issued: 0, returned: 0, rework_sent: 0, job_work_sent: 0, scrapped: 0, lost: 0, reasons: {}, reported: [] }); };
  L.committed.forEach(function (t) {
    if (L.excluded[t.txn_id]) return;
    const day = String(t.effective_at).substring(0, 10);
    if ((from && day < from) || (to && day > to)) return;
    (L.byTxn[t.txn_id] || []).forEach(function (l) {
      const o = get(l.tool_id), f = L.locs[l.from_location], g = L.locs[l.to_location];
      if (t.type === 'ISSUE') o.issued += l.qty;
      else if (t.type === 'RETURN') {
        o.returned += l.qty;
        const why = l.removal_reason || 'NOT_RECORDED';
        o.reasons[why] = (o.reasons[why] || 0) + l.qty;
        const x = trExtra_(l);
        if (x.reported_life) o.reported.push(x.reported_life + ' ' + x.life_unit + ' (reported, ' + x.life_evidence + ')');
      } else if (t.type === 'TRANSFER' && f && !trAway_(f) && trAway_(g)) { if (t.purpose === 'JOB_WORK') o.job_work_sent += l.qty; else o.rework_sent += l.qty; }
      if (l.to_location === TR_ACC.SCRAP) o.scrapped += l.qty;
      if (l.to_location === TR_ACC.LOSS) o.lost += l.qty;
    });
  });
  const rows = Object.keys(by).map(function (k) { return by[k]; }).filter(function (o) { return o.issued || o.returned || o.rework_sent || o.job_work_sent || o.scrapped || o.lost; })
    .sort(function (a, b) { return (b.scrapped + b.lost + b.returned) - (a.scrapped + a.lost + a.returned); });
  return { from: from, to: to, rows: rows, note: 'Counts of movements by period. This is not proven individual tool life: without serial numbers, issues and scrap cannot show how long one piece lasted.' };
}
