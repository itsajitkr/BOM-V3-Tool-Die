// Cloud SQL storage adapter. Set these Script Properties before setup/migration:
// TR_DB_INSTANCE = project:region:instance
// TR_DB_NAME, TR_DB_USER, TR_DB_PASSWORD
// The app remains on Sheets until migrateExistingDataToCloudSql() finishes.
const TR_DB_MODE_PROP_ = 'TR_DB_MODE';
const TR_DB_TABLES_ = ['tools', 'bommap', 'locs', 'txns', 'moves', 'settings'];
const TR_DB_APP_PREFIXES_ = ['e_', 'l_', 'q_', 'b_', 'a_', 'x_', 's_', 'd_', 'n_'];

function trDbConfig_() {
  const p = PropertiesService.getScriptProperties();
  return {
    instance: String(p.getProperty('TR_DB_INSTANCE') || '').trim(),
    database: String(p.getProperty('TR_DB_NAME') || '').trim(),
    user: String(p.getProperty('TR_DB_USER') || '').trim(),
    password: String(p.getProperty('TR_DB_PASSWORD') || '')
  };
}

function trDbConfigured_() {
  const c = trDbConfig_();
  return !!(c.instance && c.database && c.user && c.password);
}

function trDbEnabled_() {
  if (typeof TR_CTX_ !== 'undefined' && TR_CTX_.ss) return false;
  return PropertiesService.getScriptProperties().getProperty(TR_DB_MODE_PROP_) === 'MYSQL';
}

function trDbConnection_() {
  const c = trDbConfig_();
  if (!c.instance || !c.database || !c.user || !c.password) {
    throw new Error('Cloud SQL is not configured. Set TR_DB_INSTANCE, TR_DB_NAME, TR_DB_USER and TR_DB_PASSWORD in Script Properties.');
  }
  return Jdbc.getCloudSqlConnection('jdbc:google:mysql://' + c.instance, {
    database: c.database,
    user: c.user,
    password: c.password,
    connectTimeoutSeconds: 30,
    queryTimeoutSeconds: 60
  });
}

function trDbExec_(sql) {
  const c = trDbConnection_();
  let s;
  try {
    s = c.createStatement();
    s.execute(sql);
  } finally {
    if (s) try { s.close(); } catch (e) {}
    try { c.close(); } catch (e) {}
  }
}

function trDbRun_(sql, values) {
  const c = trDbConnection_();
  let s;
  try {
    s = c.prepareStatement(sql);
    (values || []).forEach(function (v, i) {
      s.setString(i + 1, v === null || v === undefined ? '' : String(v));
    });
    return s.executeUpdate();
  } finally {
    if (s) try { s.close(); } catch (e) {}
    try { c.close(); } catch (e) {}
  }
}

function trDbQuery_(sql, values) {
  const c = trDbConnection_();
  let s, r;
  try {
    s = c.prepareStatement(sql);
    (values || []).forEach(function (v, i) {
      s.setString(i + 1, v === null || v === undefined ? '' : String(v));
    });
    r = s.executeQuery();
    const out = [];
    while (r.next()) out.push(r.getString(1));
    return out;
  } finally {
    if (r) try { r.close(); } catch (e) {}
    if (s) try { s.close(); } catch (e) {}
    try { c.close(); } catch (e) {}
  }
}

function setupCloudSqlSchema() {
  if (!trDbConfigured_()) throw new Error('Set the four TR_DB_* Script Properties before setting up Cloud SQL.');
  [
    'CREATE TABLE IF NOT EXISTS app_kv (property_key VARCHAR(255) NOT NULL PRIMARY KEY, property_value LONGTEXT NOT NULL, updated_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4',
    'CREATE TABLE IF NOT EXISTS app_source_snapshot (snapshot_key VARCHAR(64) NOT NULL PRIMARY KEY, payload LONGTEXT NOT NULL, loaded_at VARCHAR(40) NOT NULL) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4',
    'CREATE TABLE IF NOT EXISTS tr_rows (row_id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT PRIMARY KEY, table_key VARCHAR(32) NOT NULL, record_key VARCHAR(700) NOT NULL, row_json LONGTEXT NOT NULL, UNIQUE KEY uq_table_record (table_key, record_key), KEY ix_table_order (table_key, row_id)) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4'
  ].forEach(trDbExec_);
  return { ok: true, tables: ['app_kv', 'app_source_snapshot', 'tr_rows'] };
}

function testCloudSqlConnection() {
  const rows = trDbQuery_('SELECT 1', []);
  return { ok: rows.length === 1 && String(rows[0]) === '1' };
}

function trDbRecordKey_(table, row) {
  const field = {
    tools: 'tool_id', bommap: 'stable_bom_line_id', locs: 'location_id',
    txns: 'txn_id', moves: 'line_id', settings: 'key'
  }[table];
  const key = field && row ? String(row[field] || '') : '';
  if (!key) throw new Error('Cloud SQL row is missing its key for ' + table + '.');
  if (key.length > 700) throw new Error('Cloud SQL row key is longer than 700 characters for ' + table + '.');
  return key;
}

function trDbReadRows_(table) {
  const raw = trDbQuery_('SELECT row_json FROM tr_rows WHERE table_key = ? ORDER BY row_id', [table]);
  return raw.map(function (s) { return JSON.parse(s); });
}

function trDbInsertRows_(table, rows, upsert) {
  if (!rows || !rows.length) return;
  const c = trDbConnection_();
  let s;
  try {
    c.setAutoCommit(false);
    const sql = 'INSERT INTO tr_rows (table_key, record_key, row_json) VALUES (?, ?, ?)' +
      (upsert ? ' ON DUPLICATE KEY UPDATE row_json = VALUES(row_json)' : '');
    s = c.prepareStatement(sql);
    rows.forEach(function (row) {
      s.setString(1, table);
      s.setString(2, trDbRecordKey_(table, row));
      s.setString(3, JSON.stringify(row));
      s.addBatch();
    });
    s.executeBatch();
    c.commit();
  } catch (e) {
    try { c.rollback(); } catch (ignored) {}
    throw e;
  } finally {
    if (s) try { s.close(); } catch (e) {}
    try { c.close(); } catch (e) {}
  }
}

function trDbFindRow_(table, field, value) {
  const allowed = TR_HEAD[table];
  if (!allowed || allowed.indexOf(field) < 0) throw new Error('Invalid database field.');
  const path = '$.' + field;
  const raw = trDbQuery_('SELECT row_id FROM tr_rows WHERE table_key = ? AND JSON_UNQUOTE(JSON_EXTRACT(row_json, ?)) = ? ORDER BY row_id LIMIT 1', [table, path, value]);
  return raw.length ? Number(raw[0]) : 0;
}

function trDbSetCell_(table, rowId, field, value) {
  if (!TR_HEAD[table] || TR_HEAD[table].indexOf(field) < 0) throw new Error('Invalid database field.');
  const raw = trDbQuery_('SELECT row_json FROM tr_rows WHERE table_key = ? AND row_id = ?', [table, rowId]);
  if (!raw.length) throw new Error('Database row not found in ' + table + '.');
  const row = JSON.parse(raw[0]);
  row[field] = String(value);
  trDbRun_('UPDATE tr_rows SET row_json = ? WHERE table_key = ? AND row_id = ?', [JSON.stringify(row), table, rowId]);
}

function trDbRowCount_(table) {
  const raw = trDbQuery_('SELECT COUNT(*) FROM tr_rows WHERE table_key = ?', [table]);
  return Number(raw[0]) || 0;
}

function trDbDeleteMoves_(txnId) {
  trDbRun_("DELETE FROM tr_rows WHERE table_key = 'moves' AND JSON_UNQUOTE(JSON_EXTRACT(row_json, '$.txn_id')) = ?", [txnId]);
}

function trDbStoreSnapshot_(data) {
  const s = JSON.stringify(data);
  trDbRun_('INSERT INTO app_source_snapshot (snapshot_key, payload, loaded_at) VALUES (?, ?, ?) ON DUPLICATE KEY UPDATE payload = VALUES(payload), loaded_at = VALUES(loaded_at)',
    ['bom', s, String(data.loadedAt || '')]);
}

function trDbLoadSnapshot_() {
  const raw = trDbQuery_("SELECT payload FROM app_source_snapshot WHERE snapshot_key = 'bom'", []);
  return raw.length ? JSON.parse(raw[0]) : null;
}

function trDbPropsObject_() {
  const raw = trDbQuery_("SELECT JSON_OBJECT('k', property_key, 'v', property_value) FROM app_kv", []);
  const o = {};
  raw.forEach(function (line) {
    const p = JSON.parse(line);
    o[p.k] = p.v;
  });
  return o;
}

function trDbPropGet_(key) {
  const raw = trDbQuery_('SELECT property_value FROM app_kv WHERE property_key = ?', [key]);
  return raw.length ? raw[0] : null;
}

function trDbPropSet_(key, value) {
  return trDbRun_('INSERT INTO app_kv (property_key, property_value) VALUES (?, ?) ON DUPLICATE KEY UPDATE property_value = VALUES(property_value)', [key, value]);
}

function trDbPropDelete_(key) {
  return trDbRun_('DELETE FROM app_kv WHERE property_key = ?', [key]);
}

function trDbAppProperties_() {
  return {
    getProperties: function () { return trDbPropsObject_(); },
    getKeys: function () { return Object.keys(trDbPropsObject_()); },
    getProperty: function (key) { return trDbPropGet_(String(key)); },
    setProperty: function (key, value) { trDbPropSet_(String(key), String(value)); return this; },
    deleteProperty: function (key) { trDbPropDelete_(String(key)); return this; }
  };
}

function appProperties_() {
  return trDbEnabled_() ? trDbAppProperties_() : PropertiesService.getScriptProperties();
}

function installCloudSqlSheetSyncTrigger() {
  if (!trDbConfigured_()) throw new Error('Configure Cloud SQL before installing the sync trigger.');
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncGoogleSheetToCloudSql') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('syncGoogleSheetToCloudSql').timeBased().everyMinutes(15).create();
  return { ok: true, intervalMinutes: 15 };
}

function removeCloudSqlSheetSyncTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'syncGoogleSheetToCloudSql') ScriptApp.deleteTrigger(t);
  });
  return { ok: true };
}

function syncGoogleSheetToCloudSql() {
  if (!trDbConfigured_()) throw new Error('Configure Cloud SQL before syncing.');
  setupCloudSqlSchema();
  const data = loadSheetDataFromSheets_(true);
  trDbAssertSnapshotHealthy_(data);
  trDbStoreSnapshot_(data);
  trRemoveCache_('bom_db');
  return { ok: true, loadedAt: data.loadedAt, warnings: data.warnings || [] };
}

function trDbAssertSnapshotHealthy_(data) {
  const warnings = data && data.warnings ? data.warnings : [];
  if (warnings.length) {
    throw new Error('Google Sheet sync stopped because source data could not be read completely: ' + warnings.join(' | '));
  }
}

function trRemoveCache_(key) {
  try {
    const c = CacheService.getScriptCache();
    const count = Number(c.get(key + '_n')) || 0;
    const keys = [key + '_n'];
    for (let i = 0; i < count; i++) keys.push(key + '_' + i);
    c.removeAll(keys);
  } catch (e) {}
}

function migrateExistingDataToCloudSql() {
  if (!trDbConfigured_()) throw new Error('Set TR_DB_INSTANCE, TR_DB_NAME, TR_DB_USER and TR_DB_PASSWORD in Script Properties first.');
  setupCloudSqlSchema();

  // Import the existing master data from the configured Google Sheet.
  const snapshot = loadSheetDataFromSheets_(true);
  trDbAssertSnapshotHealthy_(snapshot);
  trDbStoreSnapshot_(snapshot);

  // Preserve all existing Tool Room rows as a recoverable copy in SQL.
  const scriptProps = PropertiesService.getScriptProperties();
  const legacyId = scriptProps.getProperty('TR_SS_ID');
  if (legacyId) {
    const ss = SpreadsheetApp.openById(legacyId);
    Object.keys(TR_TABS).forEach(function (name) {
      const sh = ss.getSheetByName(TR_TABS[name]);
      if (!sh || sh.getLastRow() < 2) return;
      const head = TR_HEAD[name];
      const values = sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues();
      const rows = values.map(function (valuesRow) {
        const o = {};
        head.forEach(function (h, i) { o[h] = valuesRow[i] === null || valuesRow[i] === undefined ? '' : String(valuesRow[i]); });
        return o;
      });
      trDbInsertRows_(name, rows, true);
    });
  }

  // Move only application data; database credentials and deployment settings stay in Script Properties.
  const all = scriptProps.getProperties(), copy = [];
  Object.keys(all).forEach(function (key) {
    if (!TR_DB_APP_PREFIXES_.some(function (prefix) { return key.indexOf(prefix) === 0; })) return;
    copy.push({ k: key, v: all[key] });
  });
  const conn = trDbConnection_();
  let stmt;
  try {
    conn.setAutoCommit(false);
    stmt = conn.prepareStatement('INSERT INTO app_kv (property_key, property_value) VALUES (?, ?) ON DUPLICATE KEY UPDATE property_value = VALUES(property_value)');
    copy.forEach(function (p) { stmt.setString(1, p.k); stmt.setString(2, p.v); stmt.addBatch(); });
    if (copy.length) stmt.executeBatch();
    conn.commit();
  } catch (e) {
    try { conn.rollback(); } catch (ignored) {}
    throw e;
  } finally {
    if (stmt) try { stmt.close(); } catch (e) {}
    try { conn.close(); } catch (e) {}
  }

  // Activate SQL only after all imports above succeed. The legacy Sheets remain untouched as backup.
  installCloudSqlSheetSyncTrigger();
  scriptProps.setProperty(TR_DB_MODE_PROP_, 'MYSQL');
  trRemoveCache_('bom4');
  trRemoveCache_('bom_db');
  return {
    ok: true,
    sourceLoadedAt: snapshot.loadedAt,
    appPropertiesMigrated: copy.length,
    toolRoomLedgerIdRetainedAsBackup: !!legacyId,
    sheetSyncIntervalMinutes: 15,
    note: 'Cloud SQL is now the app store. The Google Sheet source sync trigger is installed.'
  };
}

function disableCloudSqlStorage() {
  PropertiesService.getScriptProperties().deleteProperty(TR_DB_MODE_PROP_);
  trRemoveCache_('bom_db');
  return { ok: true, mode: 'legacy Sheets / Script Properties' };
}
