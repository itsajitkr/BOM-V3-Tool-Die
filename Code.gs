// ============ SETTINGS (change only these) ============
const SHEET_ID = '1GoS4gW5wy5ZTx_0MMqwNnwvMdRAkBtK3y8yXEVYj1Us';
const HEADER_ROW = 2;          // header row number in all tabs
const CACHE_SECONDS = 300;     // sheet data cache (5 min)

// Daily alert e-mail recipients (leave empty to disable)
const ALERT_EMAILS = [];       // e.g. ['md@yourcompany.com', 'ajit@yourcompany.com']
const ALERT_HOUR = 8;          // 8 = 8 AM (script time zone)
// ======================================================

// [key used by web page, header text in sheet, options]
// options: { date: true } -> convert sheet date serial to YYYY-MM-DD
//          { offset: n }  -> take the column n places to the right of the matched header
//          { alt: [..] }  -> other header names accepted if the main one is not found
const TABS = {
  tool: {
    tab: 'Tool BOM', keyCol: 'item',
    cols: [
      ['item', 'Item Code'], ['name', 'Item Name'], ['seq', 'Opr Seq'],
      ['section', 'Section'], ['opr', 'Opr'], ['attr', 'Attributes'],
      ['schd', 'Schd Qty'], ['tool', 'Tool Name'], ['make', 'Make'],
      ['life', 'Total Life'], ['qty', 'Qty/ Setting'], ['req', 'Requirement'],
      ['remarks', 'Remarks'], ['supplier', 'Supplier']
    ]
  },
  die: {
    tab: 'Fo Die BOM', keyCol: 'item',
    cols: [
      ['mc', 'Machine No.'], ['planMc', 'M/C'], ['item', 'Item Code'], ['part', 'Part Name'], ['partCode', 'Part Code'],
      ['specs', 'Part Specs'], ['life', 'Life'], ['schd', 'Forging Plan Qty', { alt: ['Schedule Qty'] }],
      ['req', 'Required Qty'], ['stock', 'Available Stock'], ['adj', 'Manual Adj'], ['final', 'Final Rqmnt'],
      ['recvd', 'Received'], ['bal', 'Bal. Rqmnt'], ['type', 'Item Type'],
      ['source', 'Source'], ['target', 'Target Date', { date: true }], ['remarks', 'Remarks'],
      ['dieAvl', 'Die Avl'], ['spareAvl', 'Spare Avl'], ['setting', 'Setting No.']
    ]
  },
  reqd: {
    tab: 'Tool Reqd', keyCol: 'tool',
    cols: [
      ['tool', 'Tool Name'], ['make', 'Make'], ['section', 'Section'],
      ['min', 'Minimum Stock Level'], ['req', 'Requirement Qty'], ['stock', 'Available Stock'],
      ['adj', 'Manual Adjustment'], ['final', 'Final Calculation'], ['supplier', 'Supplier'],
      ['rate', 'Rate'], ['remarks', 'Remarks']
    ]
  },
  loss: {
    tab: 'Tool Loss', keyCol: 'tool',
    cols: [
      ['date', 'Date', { date: true }], ['mc', 'M/c No.'], ['item', 'Item Code'],
      ['tool', 'Tool Name'], ['targetLife', 'Tool Life'],
      ['achieved', 'Tool Life', { offset: 1 }],          // unnamed column right after "Tool Life"
      ['details', 'Loss details'], ['value', 'Loss Value'], ['downtime', 'Breakdown Time'],
      ['cause', 'Root Cause'], ['corrective', 'Corrective Action'], ['preventive', 'Preventive Action'],
      ['resp', 'Responsibility'], ['tdate', 'Target Date'], ['cdate', 'Closure Date'],
      ['status', 'Status'], ['remarks', 'Remarks']
    ]
  }
};

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function doGet() {
  return HtmlService.createTemplateFromFile('index').evaluate()
    .setTitle('Tool & Die BOM')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Called from the web page. forceRefresh = true skips the cache. */
function getBomData(forceRefresh) {
  const sheetData = loadSheetData_(!!forceRefresh);
  return {
    tool: sheetData.tool,
    die: sheetData.die,
    reqd: sheetData.reqd,
    loss: sheetData.loss,
    diedb: sheetData.diedb || [],
    dashdb: sheetData.dashdb || { rows: [], bomna: [] },
    warnings: sheetData.warnings,
    loadedAt: sheetData.loadedAt,
    user: getUser_(),
    edits: getEdits_(),
    reqs: listReqs_(),
    tb: getToolOverlays_(),
    db: getDieOverlays_()
  };
}

function loadSheetData_(force) {
  if (trDbEnabled_()) {
    if (force) syncGoogleSheetToCloudSql();
    else {
      const dbCached = readCache_('bom_db');
      if (dbCached) return dbCached;
    }
    const snapshot = trDbLoadSnapshot_();
    if (!snapshot) throw new Error('Cloud SQL has no Google Sheet snapshot yet. Run migrateExistingDataToCloudSql().');
    writeCache_('bom_db', snapshot);
    return snapshot;
  }
  return loadSheetDataFromSheets_(force);
}

function loadSheetDataFromSheets_(force) {
  if (!force) {
    const cached = readCache_('bom4');
    if (cached) return cached;
  }
  const warnings = [];
  const data = { warnings: warnings };
  Object.keys(TABS).forEach(function (k) {
    data[k] = readTab_(TABS[k], warnings);
  });
  data.diedb = readDieDbMachines_(warnings);
  data.dashdb = readDb3Data_(warnings);
  data.loadedAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
  writeCache_('bom4', data);
  return data;
}

/** The machines listed in the Die DB tab of the sheet (it only counts die availability for these). Empty list if the tab cannot be read. */
function readDieDbMachines_(warnings) {
  try {
    const res = Sheets.Spreadsheets.Values.get(SHEET_ID, "'Die DB'!B4:B80", { valueRenderOption: 'UNFORMATTED_VALUE' });
    const out = [], vals = res.values || [];
    for (let i = 0; i < vals.length; i++) {                       // only the first block: it ends at the first empty cell
      const r = vals[i], v = String(r && r[0] !== undefined && r[0] !== null ? r[0] : '').trim();
      if (!v) { if (out.length) break; continue; }
      if (!/^[A-Za-z]+[\s\-]*\d+$/.test(v)) { if (out.length) break; continue; }
      if (out.indexOf(v) === -1) out.push(v);
    }
    return out;
  } catch (e) {
    warnings.push('Could not read the machine list of the Die DB tab: ' + e.message);
    return [];
  }
}

/** Reads dashboard and BOM-NA source data from DB3. The spreadsheet is read-only. */
function readDb3Data_(warnings) {
  const out = { rows: [], bomna: [] };
  const seen = Object.create(null);
  function addBomNa(itemValue, statusValue) {
    const item = String(itemValue == null ? '' : itemValue).trim();
    const status = String(statusValue == null ? '' : statusValue).trim();
    if (!item || status.toUpperCase() !== 'BOM NA') return;
    const key = item.toUpperCase();
    if (!seen[key]) {
      seen[key] = true;
      out.bomna.push({ item: item, status: 'BOM NA' });
    }
  }

  // Main DB3 table: A:E = Seq, M/C, Item, Die Avl, Spare Avl.
  try {
    const res = Sheets.Spreadsheets.Values.get(SHEET_ID, "'DB3'!A2:E", {
      valueRenderOption: 'UNFORMATTED_VALUE',
      dateTimeRenderOption: 'SERIAL_NUMBER'
    });
    const vals = res.values || [];
    // First returned row is the header row (sheet row 2); data begins at sheet row 3.
    for (let i = 1; i < vals.length; i++) {
      const r = vals[i] || [];
      const seq = r[0], mc = String(r[1] == null ? '' : r[1]).trim();
      const item = String(r[2] == null ? '' : r[2]).trim();
      const dieAvl = r[3] == null ? '' : r[3];
      const spareAvl = r[4] == null ? '' : r[4];
      if (mc && item && seq !== '' && seq != null) {
        out.rows.push({ seq: seq, mc: mc, item: item, dieAvl: dieAvl, spareAvl: spareAvl });
      }
      // An item can be marked BOM NA in either DB3 availability column.
      addBomNa(item, dieAvl);
      addBomNa(item, spareAvl);
    }
  } catch (e) {
    warnings.push('Could not read DB3 dashboard data: ' + e.message);
  }

  // Summary list: O:P = Item Code, Availability. Include explicit BOM NA values too.
  try {
    const res = Sheets.Spreadsheets.Values.get(SHEET_ID, "'DB3'!O2:P", {
      valueRenderOption: 'UNFORMATTED_VALUE'
    });
    const vals = res.values || [];
    for (let i = 1; i < vals.length; i++) {
      const r = vals[i] || [];
      addBomNa(r[0], r[1]);
    }
  } catch (e) {
    warnings.push('Could not read DB3 BOM NA summary: ' + e.message);
  }

  out.bomna.sort(function (a, b) { return a.item.localeCompare(b.item, undefined, { numeric: true }); });
  return out;
}

/** Reads one tab (raw values, read-only) and keeps just the needed columns. */
function readTab_(def, warnings) {
  const keys = def.cols.map(c => c[0]).concat('row');       // last column = sheet row number
  const empty = { cols: keys, rows: [] };

  let values;
  try {
    const res = Sheets.Spreadsheets.Values.get(
      SHEET_ID,
      "'" + def.tab + "'!A" + HEADER_ROW + ':ZZ',
      { valueRenderOption: 'UNFORMATTED_VALUE', dateTimeRenderOption: 'SERIAL_NUMBER' }
    );
    values = res.values || [];
  } catch (e) {
    warnings.push('Could not read tab "' + def.tab + '": ' + e.message);
    return empty;
  }
  if (values.length <= 1) return empty;

  const headers = values[0].map(norm_);

  const idx = def.cols.map(function (c) {
    const want = norm_(c[1]);
    const opts = c[2] || {};
    let i = headers.indexOf(want);
    if (i === -1) i = headers.findIndex(h => h.indexOf(want) === 0);
    if (i === -1 && opts.alt) {                       // old header names are still accepted
      for (let a = 0; a < opts.alt.length && i === -1; a++) {
        const w2 = norm_(opts.alt[a]);
        i = headers.indexOf(w2);
        if (i === -1) i = headers.findIndex(h => h.indexOf(w2) === 0);
      }
    }
    if (i === -1) {
      warnings.push(def.tab + ': column not found -> ' + c[1]);
      return -1;
    }
    return i + (opts.offset || 0);
  });

  const keyPos = keys.indexOf(def.keyCol);
  const rows = [];
  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    const out = idx.map(function (i, n) {
      if (i === -1) return '';
      return cell_(row[i], (def.cols[n][2] || {}).date);
    });
    if (out[keyPos]) { out.push(String(HEADER_ROW + r)); rows.push(out); }
  }
  return { cols: keys, rows: rows };
}

/** Clean one cell value into a short string. */
function cell_(v, isDate) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'number') {
    if (isDate && v > 20000 && v < 80000) return serialToIso_(v);
    return String(Math.round(v * 1e6) / 1e6);
  }
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  const s = String(v).trim();
  if (/^#(REF|VALUE|N\/A|DIV\/0|NAME|NUM|NULL|ERROR)/i.test(s)) return '';  // formula errors
  return s;
}

function serialToIso_(n) {
  const d = new Date(Math.round((n - 25569) * 86400000));
  return d.toISOString().slice(0, 10);
}

/** Lowercase and remove whitespace so "Source \n(inhouse/ vendor)" is easy to match. */
function norm_(s) {
  return String(s).toLowerCase().replace(/\s+/g, '');
}

// ====================== Current user ======================
function getUser_() {
  let email = '';
  try { email = String(Session.getActiveUser().getEmail() || '').toLowerCase(); } catch (e) {}
  return { email: email };
}

// ================= Web edits (overlay, never touches the sheet) =================
const EDIT_PREFIX = 'e_';
const LOG_PREFIX = 'l_';
const MAX_LOG = 300;

function editKey_(p) {
  return [p.mc, p.item, p.part, p.specs]
    .map(s => String(s || '').trim().toUpperCase())
    .join('|');
}

function hashKey_(key) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, key, Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

function getEdits_() {
  const props = appProperties_().getProperties();
  const out = {};
  Object.keys(props).forEach(function (k) {
    if (k.indexOf(EDIT_PREFIX) !== 0) return;
    try {
      const e = JSON.parse(props[k]);
      out[e.k] = { remarks: e.remarks || '', target: e.target || '', note: e.note || '', by: e.by || '', at: e.at || '' };
    } catch (err) {}
  });
  return out;
}

/** Called from web page. Anyone with access can edit. Empty fields = remove the edit. */
function saveEdit(p) {
  const user = getUser_();
  if (!p || !p.item || !p.part) throw new Error('Missing item or part.');

  const clip = (s, n) => String(s || '').trim().substring(0, n);
  const edit = {
    remarks: clip(p.remarks, 300),
    target: clip(p.target, 40),
    note: clip(p.note, 300)
  };
  const key = editKey_(p);
  const prop = EDIT_PREFIX + hashKey_(key);
  const props = appProperties_();
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');

  // Lock is only a safety net for two people saving at the same second; never block saving if it is unavailable.
  let lock = null;
  try { lock = LockService.getScriptLock(); lock.waitLock(10000); } catch (e) { lock = null; }
  try {
    let before = {};
    const old = props.getProperty(prop);
    if (old) { try { before = JSON.parse(old); } catch (e) {} }

    const isEmpty = !edit.remarks && !edit.target && !edit.note;
    if (isEmpty) {
      props.deleteProperty(prop);
    } else {
      props.setProperty(prop, JSON.stringify({
        k: key, remarks: edit.remarks, target: edit.target, note: edit.note, by: user.email || 'unknown', at: now
      }));
    }

    // Logging must never break the save itself
    try {
      props.setProperty(LOG_PREFIX + Date.now() + '_' + Math.floor(Math.random() * 1000), JSON.stringify({
        at: now, by: user.email || 'unknown', key: key,
        from: { remarks: before.remarks || '', target: before.target || '', note: before.note || '' },
        to: edit
      }));
      trimLog_(props);
    } catch (e) {}
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
  return { key: key, edit: (!edit.remarks && !edit.target && !edit.note) ? null : { remarks: edit.remarks, target: edit.target, note: edit.note, by: user.email || 'unknown', at: now } };
}

function trimLog_(props) {
  const all = props.getKeys().filter(k => k.indexOf(LOG_PREFIX) === 0).sort();
  if (all.length > MAX_LOG + 20) {
    all.slice(0, all.length - MAX_LOG).forEach(k => props.deleteProperty(k));
  }
}

/** Latest edit log entries (newest first). Visible to everyone. */
function getEditLog() {
  const props = appProperties_().getProperties();
  return Object.keys(props)
    .filter(k => k.indexOf(LOG_PREFIX) === 0)
    .sort().reverse().slice(0, 200)
    .map(function (k) { try { return JSON.parse(props[k]); } catch (e) { return null; } })
    .filter(Boolean);
}

// ============ Web requirements (extra quantity for an item) ============
// Stored inside this script (Script Properties). The Google Sheet is NOT changed.
const REQ_PREFIX = 'q_';
const MAX_REQS = 300;

function listReqs_() {
  const props = appProperties_().getProperties();
  const out = [];
  Object.keys(props).forEach(function (k) {
    if (k.indexOf(REQ_PREFIX) !== 0) return;
    try {
      const q = JSON.parse(props[k]);
      q.id = k.substring(REQ_PREFIX.length);
      out.push(q);
    } catch (e) {}
  });
  out.sort((a, b) => (a.id < b.id ? 1 : -1));   // newest first
  return out;
}

/** All item codes that exist in the sheet (upper case -> real spelling). */
function knownItems_() {
  const d = loadSheetData_(false);
  const m = {};
  [d.tool, d.die].forEach(function (b) {
    const i = b.cols.indexOf('item');
    b.rows.forEach(function (r) { if (r[i]) m[String(r[i]).toUpperCase()] = r[i]; });
  });
  return m;
}

/** Anyone with access can add a requirement. */
function addRequirement(p) {
  const user = getUser_();
  p = p || {};
  const code = knownItems_()[String(p.item || '').trim().toUpperCase()];
  if (!code) throw new Error('Item code not found in the sheet: ' + String(p.item || ''));
  const qty = Number(p.qty);
  if (!(qty > 0) || qty > 1e9) throw new Error('Enter a quantity above 0.');
  if (listReqs_().length >= MAX_REQS) throw new Error('Too many saved requirements. Mark old ones as done and delete them.');

  const needBy = /^\d{4}-\d{2}-\d{2}$/.test(String(p.needBy || '')) ? String(p.needBy) : '';
  const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
  const rec = {
    item: code, qty: Math.round(qty * 1000) / 1000, needBy: needBy,
    note: String(p.note || '').trim().substring(0, 200),
    by: user.email || 'unknown', at: now, status: 'open'
  };
  const id = Date.now() + '_' + Math.floor(Math.random() * 1000);
  appProperties_().setProperty(REQ_PREFIX + id, JSON.stringify(rec));
  rec.id = id;
  return rec;
}

/** status: 'open' or 'done' */
function setRequirementStatus(id, status) {
  if (status !== 'open' && status !== 'done') throw new Error('Bad status.');
  const props = appProperties_();
  const raw = props.getProperty(REQ_PREFIX + id);
  if (!raw) throw new Error('This requirement no longer exists. Refresh the page.');
  const q = JSON.parse(raw);
  q.status = status;
  q.statusBy = getUser_().email || 'unknown';
  q.statusAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm');
  props.setProperty(REQ_PREFIX + id, JSON.stringify(q));
  q.id = id;
  return q;
}

function deleteRequirement(id) {
  appProperties_().deleteProperty(REQ_PREFIX + id);
  return { id: id };
}

// ============ Tool BOM edits and Tool stock (overlay, never touches the sheet) ============
const TB_EDIT = 'b_', TB_ADD = 'a_', TB_DEL = 'x_', TB_STOCK = 's_';
const MAX_ADDS = 500;

function nowText_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd MMM yyyy, HH:mm'); }

/** One line in the shared Edit log. */
function logEvent_(desc) {
  try {
    const props = appProperties_();
    props.setProperty(LOG_PREFIX + Date.now() + '_' + Math.floor(Math.random() * 1000),
      JSON.stringify({ at: nowText_(), by: getUser_().email || 'unknown', desc: String(desc).substring(0, 400) }));
    trimLog_(props);
  } catch (e) {}
}

/** '' stays '', otherwise it must be a number (min = smallest allowed value). */
function numOrBlank_(v, label, min) {
  if (v === undefined || v === null || String(v).trim() === '') return '';
  const n = Number(v);
  if (!isFinite(n)) throw new Error(label + ' must be a number.');
  if (min !== null && n < min) throw new Error(label + ' cannot be below ' + min + '.');
  return String(Math.round(n * 1e6) / 1e6);
}

function cleanLine_(f) {
  f = f || {};
  const s = (v, n) => String(v === undefined || v === null ? '' : v).trim().substring(0, n);
  const out = {
    tool: s(f.tool, 120), make: s(f.make, 60), attr: s(f.attr, 120), remarks: s(f.remarks, 300),
    life: numOrBlank_(f.life, 'Total life', 0), qty: numOrBlank_(f.qty, 'Qty per setting', 0)
  };
  return out;
}

function validRow_(row) {
  const n = Number(row);
  if (!(n > HEADER_ROW) || n !== Math.floor(n) || n > 200000) throw new Error('Bad row number.');
  return n;
}

function getToolOverlays_() {
  const props = appProperties_().getProperties();
  const out = { tbEdits: {}, tbAdds: [], tbDels: {}, stocks: {} };
  Object.keys(props).forEach(function (k) {
    let v;
    try { v = JSON.parse(props[k]); } catch (e) { return; }
    if (k.indexOf(TB_EDIT) === 0) out.tbEdits[v.row] = v;
    else if (k.indexOf(TB_DEL) === 0) out.tbDels[v.row] = v;
    else if (k.indexOf(TB_ADD) === 0) { v.id = k.substring(TB_ADD.length); out.tbAdds.push(v); }
    else if (k.indexOf(TB_STOCK) === 0) out.stocks[v.k] = v;
  });
  out.tbAdds.sort((a, b) => (a.id < b.id ? -1 : 1));
  return out;
}

/** Edit one existing Tool BOM line. p = { row, chk:{item,seq,tool}, f:{tool,make,life,qty,attr,remarks}, clear } */
function saveToolLine(p) {
  p = p || {};
  const row = validRow_(p.row);
  const chk = { item: String((p.chk || {}).item || '').substring(0, 60), seq: String((p.chk || {}).seq || '').substring(0, 20), tool: String((p.chk || {}).tool || '').substring(0, 120) };
  if (!chk.item) throw new Error('Missing item.');
  const props = appProperties_();
  const prop = TB_EDIT + hashKey_('TB|' + row);
  if (p.clear) {
    props.deleteProperty(prop);
    logEvent_('Tool BOM: ' + chk.item + ' seq ' + chk.seq + ' "' + chk.tool + '" reset to sheet values');
    return { row: row, edit: null };
  }
  const f = cleanLine_(p.f);
  const rec = { row: row, chk: chk, f: f, by: getUser_().email || 'unknown', at: nowText_() };
  props.setProperty(prop, JSON.stringify(rec));
  logEvent_('Tool BOM edit: ' + chk.item + ' seq ' + chk.seq + ' "' + chk.tool + '" -> tool "' + f.tool + '", make "' + f.make + '", life ' + f.life + ', qty/setting ' + f.qty + (f.remarks ? ', remarks "' + f.remarks + '"' : ''));
  return { row: row, edit: rec };
}

/** Add a new tool line to an item. p = { item, name, seq, section, opr, f:{...} } */
function addToolLine(p) {
  p = p || {};
  const code = knownItems_()[String(p.item || '').trim().toUpperCase()];
  if (!code) throw new Error('Item code not found in the sheet: ' + String(p.item || ''));
  const f = cleanLine_(p.f);
  if (!f.tool) throw new Error('Enter the tool name.');
  const props = appProperties_();
  if (Object.keys(props.getProperties()).filter(k => k.indexOf(TB_ADD) === 0).length >= MAX_ADDS) throw new Error('Too many added lines.');
  const s = (v, n) => String(v === undefined || v === null ? '' : v).trim().substring(0, n);
  const rec = { item: code, name: s(p.name, 120), seq: s(p.seq, 20), section: s(p.section, 60), opr: s(p.opr, 60),
                tool: f.tool, make: f.make, attr: f.attr, remarks: f.remarks, life: f.life, qty: f.qty, by: getUser_().email || 'unknown', at: nowText_() };
  const id = Date.now() + '_' + Math.floor(Math.random() * 1000);
  props.setProperty(TB_ADD + id, JSON.stringify(rec));
  logEvent_('Tool BOM add: ' + code + ' seq ' + rec.seq + ' ' + rec.opr + ' -> tool "' + rec.tool + '", make "' + rec.make + '", life ' + rec.life + ', qty/setting ' + rec.qty);
  rec.id = id;
  return rec;
}

/** Edit a line that was added in the web. */
function saveAddedLine(p) {
  p = p || {};
  const props = appProperties_();
  const raw = props.getProperty(TB_ADD + p.id);
  if (!raw) throw new Error('This added line no longer exists. Refresh the page.');
  const rec = JSON.parse(raw);
  const f = cleanLine_(p.f);
  if (!f.tool) throw new Error('Enter the tool name.');
  Object.keys(f).forEach(k => { rec[k] = f[k]; });
  rec.by = getUser_().email || 'unknown'; rec.at = nowText_();
  props.setProperty(TB_ADD + p.id, JSON.stringify(rec));
  logEvent_('Tool BOM edit (added line): ' + rec.item + ' seq ' + rec.seq + ' -> tool "' + rec.tool + '", make "' + rec.make + '", life ' + rec.life + ', qty/setting ' + rec.qty);
  rec.id = p.id;
  return rec;
}

function removeAddedLine(id) {
  const props = appProperties_();
  const raw = props.getProperty(TB_ADD + id);
  if (raw) { const r = JSON.parse(raw); logEvent_('Tool BOM remove (added line): ' + r.item + ' "' + r.tool + '"'); }
  props.deleteProperty(TB_ADD + id);
  return { id: id };
}

/** Hide an existing line from the web view (the sheet keeps it). p = { row, chk:{item,seq,tool} } */
function removeToolLine(p) {
  p = p || {};
  const row = validRow_(p.row);
  const chk = { item: String((p.chk || {}).item || '').substring(0, 60), seq: String((p.chk || {}).seq || '').substring(0, 20), tool: String((p.chk || {}).tool || '').substring(0, 120) };
  if (!chk.item) throw new Error('Missing item.');
  const rec = { row: row, chk: chk, by: getUser_().email || 'unknown', at: nowText_() };
  appProperties_().setProperty(TB_DEL + hashKey_('TB|' + row), JSON.stringify(rec));
  logEvent_('Tool BOM remove: ' + chk.item + ' seq ' + chk.seq + ' "' + chk.tool + '" hidden in the web');
  return rec;
}

function restoreToolLine(p) {
  const row = validRow_((p || {}).row);
  appProperties_().deleteProperty(TB_DEL + hashKey_('TB|' + row));
  logEvent_('Tool BOM restore: row ' + row + ' is visible again');
  return { row: row };
}

/** Available stock, manual adjustment and purchased qty for one unique tool name + make. p = { k, stock, adj, purchased } */
function saveToolStock(p) {
  p = p || {};
  const k = String(p.k || '').trim().substring(0, 200);
  if (!k) throw new Error('Missing tool.');
  const stock = numOrBlank_(p.stock, 'Available stock', 0);
  const adj = numOrBlank_(p.adj, 'Manual adjustment', null);
  const purchased = numOrBlank_(p.purchased, 'Purchased qty', 0);
  const props = appProperties_();
  const prop = TB_STOCK + hashKey_('S|' + k);
  if (stock === '' && adj === '' && purchased === '') { props.deleteProperty(prop); return { k: k, stock: '', adj: '', purchased: '' }; }
  const rec = { k: k, stock: stock, adj: adj, purchased: purchased, by: getUser_().email || 'unknown', at: nowText_() };
  props.setProperty(prop, JSON.stringify(rec));
  logEvent_('Tool stock: ' + k.replace('|', ' / ') + ' -> available stock ' + (stock === '' ? '(sheet)' : stock) + ', manual adjustment ' + (adj === '' ? '(sheet)' : adj) + ', purchased qty ' + (purchased === '' ? '-' : purchased));
  return rec;
}

// ============ Die BOM edits (overlay, never touches the sheet) ============
const DB_EDIT = 'd_', DB_NUM = 'n_';

/** The line is found again later by its sheet row number; item, machine, part and specs (as in the sheet) must still match. */
function dieChk_(c) {
  c = c || {};
  const s = (v, n) => String(v === undefined || v === null ? '' : v).substring(0, n);
  const out = { item: s(c.item, 60), mc: s(c.mc, 30), part: s(c.part, 120), specs: s(c.specs, 120) };
  if (!out.item) throw new Error('Missing item.');
  return out;
}

function getDieOverlays_() {
  const props = appProperties_().getProperties();
  const out = { dbEdits: {}, dbNums: {}, dbAdds: [] };
  Object.keys(props).forEach(function (k) {
    let v;
    try { v = JSON.parse(props[k]); } catch (e) { return; }
    if (k.indexOf(DB_EDIT) === 0) out.dbEdits[v.row] = v;
    else if (k.indexOf(DB_NUM) === 0) out.dbNums[v.row] = v;
    else if (k.indexOf(DB_ADD) === 0) { v.id = k.substring(DB_ADD.length); out.dbAdds.push(v); }
  });
  out.dbAdds.sort((a, b) => (a.id < b.id ? -1 : 1));
  return out;
}

/** Die BOM Master: change Part / Tool name, Specs, Life, Source of one line. p = { row, chk, f:{part,specs,life,source}, clear } */
function saveDieLine(p) {
  p = p || {};
  const row = validRow_(p.row);
  const chk = dieChk_(p.chk);
  const props = appProperties_();
  const prop = DB_EDIT + hashKey_('DB|' + row);
  if (p.clear) {
    props.deleteProperty(prop);
    logEvent_('Die BOM: ' + chk.item + ' ' + chk.mc + ' "' + chk.part + '" reset to sheet values');
    return { row: row, edit: null };
  }
  const s = (v, n) => String(v === undefined || v === null ? '' : v).trim().substring(0, n);
  const f = p.f || {};
  const clean = { part: s(f.part, 120), specs: s(f.specs, 120), source: s(f.source, 120), life: numOrBlank_(f.life, 'Life', 0) };
  if (!clean.part) throw new Error('Enter the part / tool name.');
  const rec = { row: row, chk: chk, f: clean, by: getUser_().email || 'unknown', at: nowText_() };
  props.setProperty(prop, JSON.stringify(rec));
  logEvent_('Die BOM edit: ' + chk.item + ' ' + chk.mc + ' "' + chk.part + '" -> part "' + clean.part + '", specs "' + clean.specs + '", life ' + clean.life + ', source "' + clean.source + '"');
  return { row: row, edit: rec };
}

/** Die Requirement: Stock, Manual adjustment, Purchased qty of one line. All three blank = back to the sheet values. */
function saveDieNums(p) {
  p = p || {};
  const row = validRow_(p.row);
  const chk = dieChk_(p.chk);
  const stock = numOrBlank_(p.stock, 'Stock qty', 0);
  const adj = numOrBlank_(p.adj, 'Manual adjustment', null);
  const purchased = numOrBlank_(p.purchased, 'Purchased qty', 0);
  const props = appProperties_();
  const prop = DB_NUM + hashKey_('DN|' + row);
  if (stock === '' && adj === '' && purchased === '') { props.deleteProperty(prop); return { row: row, rec: null }; }
  const rec = { row: row, chk: chk, stock: stock, adj: adj, purchased: purchased, by: getUser_().email || 'unknown', at: nowText_() };
  props.setProperty(prop, JSON.stringify(rec));
  logEvent_('Die requirement: ' + chk.item + ' ' + chk.mc + ' "' + chk.part + '" ' + chk.specs + ' -> stock ' + (stock === '' ? '(sheet)' : stock) + ', manual adjustment ' + (adj === '' ? '(sheet)' : adj) + ', purchased qty ' + (purchased === '' ? '-' : purchased));
  return { row: row, rec: rec };
}

// ============ Die BOM: new lines added from the web (overlay, never touches the sheet) ============
const DB_ADD = 'g_';
const MAX_DIE_ADDS = 1000;
const MAX_DIE_ADDS_PER_SAVE = 50;

/** Clean one die line typed in the Add form / Edit box. */
function cleanDieAdd_(f) {
  f = f || {};
  const s = (v, n) => String(v === undefined || v === null ? '' : v).trim().substring(0, n);
  return { type: s(f.type, 60), part: s(f.part, 120), specs: s(f.specs, 120), life: numOrBlank_(f.life, 'Life', 0), source: s(f.source, 120) };
}

/** Die BOM Master: add new die lines to an item. p = { item, mc, lines:[{type, part, specs, life, source}] } */
function addDieLines(p) {
  p = p || {};
  const code = knownItems_()[String(p.item || '').trim().toUpperCase()];
  if (!code) throw new Error('Item code not found in the sheet: ' + String(p.item || ''));
  const mc = String(p.mc === undefined || p.mc === null ? '' : p.mc).trim().substring(0, 30);
  if (!mc) throw new Error('Enter the machine no.');
  const lines = (Array.isArray(p.lines) ? p.lines : []).map(cleanDieAdd_).filter(function (f) { return f.part || f.specs || f.type || f.source || f.life !== ''; });
  if (!lines.length) throw new Error('Fill at least one line.');
  if (lines.length > MAX_DIE_ADDS_PER_SAVE) throw new Error('Too many lines in one save (max ' + MAX_DIE_ADDS_PER_SAVE + ').');
  lines.forEach(function (f, i) { if (!f.part) throw new Error('Line ' + (i + 1) + ': enter the tool name.'); });
  const props = appProperties_();
  const existing = Object.keys(props.getProperties()).filter(k => k.indexOf(DB_ADD) === 0).length;
  if (existing + lines.length > MAX_DIE_ADDS) throw new Error('Too many added die lines (max ' + MAX_DIE_ADDS + ').');
  const by = getUser_().email || 'unknown', at = nowText_(), out = [];
  lines.forEach(function (f, i) {
    // k = the first part / specs: target date and remarks stay linked to the line even after it is renamed
    const rec = { item: code, mc: mc, type: f.type, part: f.part, specs: f.specs, life: f.life, source: f.source,
                  k: { part: f.part, specs: f.specs }, nums: null, by: by, at: at };
    const id = Date.now() + '_' + i + '_' + Math.floor(Math.random() * 1000);
    props.setProperty(DB_ADD + id, JSON.stringify(rec));
    rec.id = id;
    out.push(rec);
  });
  logEvent_('Die BOM add: ' + code + ' / M/C ' + mc + ' -> ' + out.map(function (r) { return '"' + r.part + '"' + (r.specs ? ' ' + r.specs : '') + (r.life !== '' ? ', life ' + r.life : ''); }).join('; '));
  return out;
}

function getAddedDie_(props, id) {
  const raw = props.getProperty(DB_ADD + id);
  if (!raw) throw new Error('This added die line no longer exists. Refresh the page.');
  return JSON.parse(raw);
}

/** Edit a die line that was added in the web. p = { id, f:{type, part, specs, life, source} } */
function saveAddedDieLine(p) {
  p = p || {};
  const props = appProperties_();
  const rec = getAddedDie_(props, p.id);
  const f = cleanDieAdd_(p.f);
  if (!f.part) throw new Error('Enter the part / tool name.');
  if (!f.type) f.type = rec.type;                       // the Edit box has no type field
  Object.keys(f).forEach(k => { rec[k] = f[k]; });
  rec.by = getUser_().email || 'unknown'; rec.at = nowText_();
  props.setProperty(DB_ADD + p.id, JSON.stringify(rec));
  logEvent_('Die BOM edit (added line): ' + rec.item + ' / M/C ' + rec.mc + ' -> part "' + rec.part + '", specs "' + rec.specs + '", life ' + rec.life + ', source "' + rec.source + '"');
  rec.id = p.id;
  return rec;
}

/** Die Requirement numbers (stock, manual adj, purchased) of an added die line. All blank = cleared. */
function saveAddedDieNums(p) {
  p = p || {};
  const props = appProperties_();
  const rec = getAddedDie_(props, p.id);
  const stock = numOrBlank_(p.stock, 'Stock qty', 0);
  const adj = numOrBlank_(p.adj, 'Manual adjustment', null);
  const purchased = numOrBlank_(p.purchased, 'Purchased qty', 0);
  const by = getUser_().email || 'unknown', at = nowText_();
  rec.nums = (stock === '' && adj === '' && purchased === '') ? null : { stock: stock, adj: adj, purchased: purchased, by: by, at: at };
  props.setProperty(DB_ADD + p.id, JSON.stringify(rec));
  logEvent_('Die requirement (added line): ' + rec.item + ' ' + rec.mc + ' "' + rec.part + '" -> stock ' + (stock === '' ? '-' : stock) + ', manual adjustment ' + (adj === '' ? '-' : adj) + ', purchased qty ' + (purchased === '' ? '-' : purchased));
  return { id: p.id, rec: rec.nums };
}

function removeAddedDieLine(id) {
  const props = appProperties_();
  const raw = props.getProperty(DB_ADD + id);
  if (raw) { const r = JSON.parse(raw); logEvent_('Die BOM remove (added line): ' + r.item + ' / M/C ' + r.mc + ' "' + r.part + '"'); }
  props.deleteProperty(DB_ADD + id);
  return { id: id };
}

// ===================== Daily alert e-mail (optional) =====================
/** Run once from the editor to start the daily e-mail. */
function installDailyAlertTrigger() {
  removeAlertTriggers();
  ScriptApp.newTrigger('sendDailyAlert').timeBased().everyDays(1).atHour(ALERT_HOUR).create();
}

function removeAlertTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendDailyAlert') ScriptApp.deleteTrigger(t);
  });
}

function sendDailyAlert() {
  if (!ALERT_EMAILS.length) { Logger.log('ALERT_EMAILS is empty, nothing sent.'); return; }

  const data = loadSheetData_(true);
  const num = s => { const n = parseFloat(String(s).replace(/,/g, '')); return isNaN(n) ? 0 : n; };
  const die = data.die.rows.map(r => { const o = {}; data.die.cols.forEach((c, i) => o[c] = r[i]); return o; });
  const short = die.filter(r => num(r.bal) > 0);
  const todayIso = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd');
  const overdue = short.filter(r => r.target && r.target < todayIso);

  const byVendor = {};
  short.forEach(function (r) {
    const v = vendorKey_(r.source);
    byVendor[v] = byVendor[v] || { lines: 0, bal: 0, overdue: 0 };
    byVendor[v].lines++;
    byVendor[v].bal += num(r.bal);
    if (r.target && r.target < todayIso) byVendor[v].overdue++;
  });

  const esc = s => String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  let html = '<div style="font-family:Arial,sans-serif;font-size:14px">';
  html += '<h3>Tool &amp; Die short summary</h3>';
  html += '<p><b>' + short.length + '</b> die parts short, <b style="color:#c92a2a">' + overdue.length + '</b> overdue (target date passed).</p>';
  html += '<table border="1" cellpadding="6" style="border-collapse:collapse"><tr><th>Vendor / Source</th><th>Lines short</th><th>Balance qty</th><th>Overdue</th></tr>';
  Object.keys(byVendor).sort((a, b) => byVendor[b].bal - byVendor[a].bal).forEach(function (v) {
    html += '<tr><td>' + esc(v) + '</td><td>' + byVendor[v].lines + '</td><td>' + byVendor[v].bal + '</td><td>' + byVendor[v].overdue + '</td></tr>';
  });
  html += '</table>';

  html += '<h4>Top 15 short parts</h4><table border="1" cellpadding="6" style="border-collapse:collapse"><tr><th>M/C</th><th>Item</th><th>Part</th><th>Balance</th><th>Source</th><th>Target</th></tr>';
  short.sort((a, b) => num(b.bal) - num(a.bal)).slice(0, 15).forEach(function (r) {
    html += '<tr><td>' + esc(r.mc) + '</td><td>' + esc(r.item) + '</td><td>' + esc(r.part) + '</td><td>' + esc(r.bal) +
            '</td><td>' + esc(r.source) + '</td><td>' + esc(r.target) + '</td></tr>';
  });
  html += '</table><p style="color:#666">Data as of ' + esc(data.loadedAt) + '. Open the BOM web page for details.</p></div>';

  MailApp.sendEmail({
    to: ALERT_EMAILS.join(','),
    subject: 'Tool & Die alert: ' + short.length + ' short, ' + overdue.length + ' overdue',
    htmlBody: html
  });
}

function vendorKey_(s) {
  let v = String(s || '').trim();
  if (!v || v === '-') return '(not assigned)';
  v = v.toUpperCase().replace(/^VD\s*[-:.]*\s*/, '').replace(/\s+/g, ' ').trim();
  return v || '(not assigned)';
}

// ---------- Cache helpers (CacheService limit is ~100KB per key, so we split) ----------
const CHUNK_SIZE = 80000;

function writeCache_(key, obj) {
  try {
    const cache = CacheService.getScriptCache();
    const json = JSON.stringify(obj);
    const parts = Math.ceil(json.length / CHUNK_SIZE);
    const payload = {};
    for (let i = 0; i < parts; i++) {
      payload[key + '_' + i] = json.substr(i * CHUNK_SIZE, CHUNK_SIZE);
    }
    payload[key + '_n'] = String(parts);
    cache.putAll(payload, CACHE_SECONDS);
  } catch (e) {
    // Cache is only a speed-up; ignore failures
  }
}

function readCache_(key) {
  try {
    const cache = CacheService.getScriptCache();
    const n = Number(cache.get(key + '_n'));
    if (!n) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(key + '_' + i);
    const got = cache.getAll(keys);
    let json = '';
    for (let i = 0; i < n; i++) {
      if (!got[key + '_' + i]) return null;
      json += got[key + '_' + i];
    }
    return JSON.parse(json);
  } catch (e) {
    return null;
  }
}
