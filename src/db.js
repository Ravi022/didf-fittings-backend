import { workerData } from 'node:worker_threads';
import { DatabaseSync } from 'node:sqlite';
import fs from 'node:fs';
import os from 'node:os';
import { createHash } from 'node:crypto';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
export const DATA_DIR = process.env.DATA_DIR || (process.env.VERCEL ? os.tmpdir() : path.join(root, 'data'));
export const SEED_DIR = path.join(root, 'seed');
fs.mkdirSync(DATA_DIR, { recursive: true });

const { TURSO_DATABASE_URL: syncUrl, TURSO_AUTH_TOKEN: authToken } = process.env;
export const usingTurso = Boolean(syncUrl && authToken);
if (!usingTurso && (syncUrl || authToken || process.env.VERCEL)) {
  throw new Error('Configure both TURSO_DATABASE_URL and TURSO_AUTH_TOKEN.');
}

async function openDatabase() {
  if (!usingTurso) {
    const local = new DatabaseSync(process.env.DB_FILE || path.join(DATA_DIR, 'plant.db'));
    local.exec('PRAGMA journal_mode=WAL; PRAGMA foreign_keys=ON; PRAGMA busy_timeout=5000;');
    return local;
  }
  // Each process owns its replica. Turso handles writes and transactions at the primary.
  const { default: Database } = await import('libsql');
  const databaseId = createHash('sha256').update(syncUrl).digest('hex').slice(0, 16);
  const role = workerData?.orderImport ? 'import' : 'api';
  const file = path.join(DATA_DIR, 'turso-' + databaseId + '-' + role + '.db');
  const replica = new Database(file, { syncUrl, authToken, readYourWrites: true });
  process.once('exit', () => replica.close());
  replica.sync();
  if (!replica.prepare("SELECT 1 FROM sqlite_master WHERE name='users'").get()) {
    throw new Error('Initialize Turso with scripts/migrate-turso.js --apply before starting.');
  }
  return replica;
}
export const db = await openDatabase();

// Databases made before the inspection role: the allowed roles are part of the table, so it has to be rebuilt once.
// The import worker shares the initialized database. Never rebuild views during a job.
if (!usingTurso && !workerData?.orderImport) initializeSchema();
function initializeSchema() {
db.exec(`CREATE TABLE IF NOT EXISTS import_jobs (
  id TEXT PRIMARY KEY, user_id INTEGER NOT NULL, actor TEXT NOT NULL,
  save INTEGER NOT NULL, status TEXT NOT NULL, result TEXT, error TEXT,
  created INTEGER DEFAULT (unixepoch())
)`);
const oldUsers = db.prepare("SELECT sql FROM sqlite_master WHERE type='table' AND name='users'").get()?.sql;
if (oldUsers && !oldUsers.includes("'inspection'")) {
  db.exec('PRAGMA foreign_keys=OFF; BEGIN IMMEDIATE');
  try {
    db.exec(oldUsers.replace(/^CREATE TABLE "?users"?/, 'CREATE TABLE users_new').replace("'plant',", "'plant','inspection',"));
    db.exec('INSERT INTO users_new SELECT * FROM users; DROP TABLE users; ALTER TABLE users_new RENAME TO users;');
    if (db.prepare('PRAGMA foreign_key_check').all().length) throw new Error('User table upgrade failed');
    db.exec('COMMIT');
  } catch (e) { db.exec('ROLLBACK'); throw e; }
  db.exec('PRAGMA foreign_keys=ON');
}

// Entries made before castings could move to and from idle stock: the allowed types are part of the table, so it is rebuilt once.
const oldEvents = db.prepare("SELECT sql FROM sqlite_master WHERE type='table' AND name='events'").get()?.sql;
if (oldEvents && !oldEvents.includes("'proc_in'")) {
  db.exec('PRAGMA foreign_keys=OFF; BEGIN IMMEDIATE');
  try {
    const names = db.prepare('PRAGMA table_info(events)').all().map((c) => c.name).join(','), n = db.prepare('SELECT COUNT(*) n FROM events').get().n;
    db.exec('DROP VIEW IF EXISTS line_status; DROP TRIGGER IF EXISTS ev_ins; DROP TRIGGER IF EXISTS ev_upd; DROP TRIGGER IF EXISTS ev_del;');
    db.exec(oldEvents.replace(/^CREATE TABLE "?events"?/, 'CREATE TABLE events_new').replace("'xfer_out'", "'xfer_out','proc_in','proc_out'").replace(/\)\s*$/, ', auto INTEGER NOT NULL DEFAULT 0)'));
    db.exec(`INSERT INTO events_new(${names}) SELECT ${names} FROM events; DROP TABLE events; ALTER TABLE events_new RENAME TO events;`);
    if (db.prepare('SELECT COUNT(*) n FROM events').get().n !== n || db.prepare('PRAGMA foreign_key_check').all().length) throw new Error('Entry table upgrade failed');
    db.exec('COMMIT');
  } catch (e) { db.exec('ROLLBACK'); throw e; }
  db.exec('PRAGMA foreign_keys=ON');
}

db.exec(`
CREATE TABLE IF NOT EXISTS users(
  id INTEGER PRIMARY KEY, username TEXT UNIQUE NOT NULL, name TEXT NOT NULL,
  role TEXT NOT NULL CHECK(role IN ('sales','pricing','plant','inspection','admin')),
  pass TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1);
CREATE TABLE IF NOT EXISTS sessions(token TEXT PRIMARY KEY, user_id INTEGER NOT NULL REFERENCES users(id), expires INTEGER NOT NULL);
CREATE TABLE IF NOT EXISTS audit(id INTEGER PRIMARY KEY, at TEXT NOT NULL DEFAULT (datetime('now')), user TEXT, action TEXT NOT NULL, entity TEXT, entity_id INTEGER);

CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT NOT NULL);
CREATE TABLE IF NOT EXISTS gasket_rates(dn INTEGER PRIMARY KEY, rate REAL NOT NULL);
CREATE TABLE IF NOT EXISTS categories(name TEXT PRIMARY KEY, main_gaskets INTEGER NOT NULL, branch_gaskets INTEGER NOT NULL, cost_per_kg REAL NOT NULL);
CREATE TABLE IF NOT EXISTS barrels(class TEXT, dn INTEGER, rate REAL NOT NULL, kg_m REAL NOT NULL, gasket_pct REAL NOT NULL DEFAULT 0, PRIMARY KEY(class,dn));
CREATE TABLE IF NOT EXISTS process_costs(process TEXT, dn INTEGER, cost REAL NOT NULL, PRIMARY KEY(process,dn));
CREATE TABLE IF NOT EXISTS flange_weights(dn INTEGER, pn INTEGER, kg REAL NOT NULL, PRIMARY KEY(dn,pn));
CREATE TABLE IF NOT EXISTS items(id INTEGER PRIMARY KEY, code TEXT, description TEXT NOT NULL UNIQUE, match_key TEXT, weight REAL, unit TEXT);
CREATE INDEX IF NOT EXISTS items_key ON items(match_key);

CREATE TABLE IF NOT EXISTS counters(name TEXT PRIMARY KEY, value INTEGER NOT NULL);
CREATE TABLE IF NOT EXISTS enquiries(
  id INTEGER PRIMARY KEY, enq_no TEXT UNIQUE NOT NULL, received TEXT NOT NULL, market TEXT NOT NULL CHECK(market IN ('EXPORT','DOMESTIC')),
  customer TEXT NOT NULL, place TEXT, contact TEXT, email TEXT, project TEXT, sales_person TEXT, sales_email TEXT,
  created_by INTEGER REFERENCES users(id), created_at TEXT NOT NULL DEFAULT (datetime('now')));
CREATE TABLE IF NOT EXISTS quotations(
  id INTEGER PRIMARY KEY, enquiry_id INTEGER NOT NULL REFERENCES enquiries(id), rev INTEGER NOT NULL DEFAULT 0,
  status TEXT NOT NULL DEFAULT 'draft' CHECK(status IN ('draft','approved','sent','ordered','lost','superseded')),
  quote_date TEXT, params TEXT NOT NULL, snapshot TEXT, lost_reason TEXT, approved_by TEXT, UNIQUE(enquiry_id,rev));
CREATE TABLE IF NOT EXISTS quote_lines(
  id INTEGER PRIMARY KEY, quotation_id INTEGER NOT NULL REFERENCES quotations(id), pos INTEGER NOT NULL, boq_no TEXT,
  description TEXT NOT NULL, qty REAL NOT NULL CHECK(qty>0), coating TEXT,
  weight REAL, target_nr REAL, manual_rate REAL);
CREATE INDEX IF NOT EXISTS ql_q ON quote_lines(quotation_id);

CREATE TABLE IF NOT EXISTS orders(
  id INTEGER PRIMARY KEY, order_no TEXT UNIQUE NOT NULL, kind TEXT NOT NULL DEFAULT 'order' CHECK(kind IN ('order','idle')),
  source TEXT NOT NULL DEFAULT 'app', enquiry_id INTEGER UNIQUE REFERENCES enquiries(id), quotation_id INTEGER,
  status TEXT NOT NULL DEFAULT 'pending_sap' CHECK(status IN ('pending_sap','raised')),
  so_no TEXT, po_no TEXT, po_date TEXT, customer TEXT NOT NULL, country TEXT, project TEXT, market TEXT, incoterm TEXT,
  sales_person TEXT, inspection_agency TEXT, currency TEXT, delivery_date TEXT, raised_at TEXT, created_at TEXT NOT NULL DEFAULT (datetime('now')));
CREATE TABLE IF NOT EXISTS order_lines(
  id INTEGER PRIMARY KEY, order_id INTEGER NOT NULL REFERENCES orders(id) ON DELETE CASCADE, line_no INTEGER, batch_no TEXT, material_code TEXT,
  description TEXT NOT NULL, unit TEXT, coating TEXT, qty REAL NOT NULL DEFAULT 0, weight REAL NOT NULL DEFAULT 0, rate REAL,
  open_dispatch REAL NOT NULL DEFAULT 0, open_finish REAL NOT NULL DEFAULT 0, open_process REAL NOT NULL DEFAULT 0, open_short REAL NOT NULL DEFAULT 0);
CREATE INDEX IF NOT EXISTS ol_o ON order_lines(order_id);
CREATE INDEX IF NOT EXISTS ol_b ON order_lines(batch_no);
CREATE INDEX IF NOT EXISTS ol_m ON order_lines(material_code);

CREATE TABLE IF NOT EXISTS dispatches(
  id INTEGER PRIMARY KEY, disp_no TEXT UNIQUE NOT NULL, order_id INTEGER NOT NULL REFERENCES orders(id), date TEXT NOT NULL,
  vehicle TEXT, container TEXT, invoice_no TEXT, remarks TEXT, voided INTEGER NOT NULL DEFAULT 0, created_by TEXT);
CREATE TABLE IF NOT EXISTS uploads(id INTEGER PRIMARY KEY, sha TEXT NOT NULL, date TEXT NOT NULL, filename TEXT, rows INTEGER, user TEXT, at TEXT DEFAULT (datetime('now')), UNIQUE(sha,date));
CREATE TABLE IF NOT EXISTS events(
  id INTEGER PRIMARY KEY, line_id INTEGER NOT NULL REFERENCES order_lines(id), date TEXT NOT NULL,
  type TEXT NOT NULL CHECK(type IN ('cast','reject','finish','accept','insp_reject','rework_ok','rework_scrap','dispatch','short_close','xfer_in','xfer_out','proc_in','proc_out')),
  qty REAL NOT NULL CHECK(qty>0), remark TEXT, dispatch_id INTEGER REFERENCES dispatches(id), pair_id INTEGER,
  user TEXT, at TEXT NOT NULL DEFAULT (datetime('now')), voided INTEGER NOT NULL DEFAULT 0,
  auto INTEGER NOT NULL DEFAULT 0);
CREATE INDEX IF NOT EXISTS ev_l ON events(line_id, voided);
CREATE INDEX IF NOT EXISTS ev_d ON events(date);

DROP VIEW IF EXISTS line_status;
`);
// the encrypted copy of a password that an administrator can look up
if (!db.prepare('PRAGMA table_info(users)').all().some((c) => c.name === 'sealed')) db.exec('ALTER TABLE users ADD COLUMN sealed TEXT');

// set while the plant has the order ticked as live; live orders are listed first
if (!db.prepare('PRAGMA table_info(orders)').all().some((c) => c.name === 'live_at')) db.exec('ALTER TABLE orders ADD COLUMN live_at TEXT');
// the same for one item; it stays until somebody unticks it
if (!db.prepare('PRAGMA table_info(order_lines)').all().some((c) => c.name === 'item_live')) db.exec('ALTER TABLE order_lines ADD COLUMN item_live TEXT');

// paint for one item, Rs per MT. Empty means the standard paint; 0 means no paint.
if (!db.prepare('PRAGMA table_info(quote_lines)').all().some((c) => c.name === 'paint_mt')) db.exec('ALTER TABLE quote_lines ADD COLUMN paint_mt REAL');

// Running totals per order line, kept by the database itself on every entry, so screens never add up the whole history.
// Rebuilt from the entries at each start: the entries stay the only source of truth.
const TOTALS = { cast_q: "'cast'", reject_q: "'reject'", finish_q: "'finish'", accept_q: "'accept'", irej_q: "'insp_reject'", rok_q: "'rework_ok'", rscrap_q: "'rework_scrap'", disp_q: "'dispatch'", short_q: "'short_close'" };
const cols = [...Object.keys(TOTALS), 'xfer_q', 'proc_q'];
const parts = (e) => [...Object.values(TOTALS).map((t) => `CASE WHEN ${e}type=${t} THEN ${e}qty ELSE 0 END`), `CASE ${e}type WHEN 'xfer_in' THEN ${e}qty WHEN 'xfer_out' THEN -${e}qty ELSE 0 END`, `CASE ${e}type WHEN 'proc_in' THEN ${e}qty WHEN 'proc_out' THEN -${e}qty ELSE 0 END`];
const move = (row, sign) => `INSERT INTO line_totals(line_id,${cols.join(',')}) SELECT ${row}.line_id,${parts(`${row}.`).map((x) => `${sign}(${x})`).join(',')} WHERE ${row}.voided=0
  ON CONFLICT(line_id) DO UPDATE SET ${cols.map((c) => `${c}=${c}+excluded.${c}`).join(',')};`;
db.exec(`BEGIN IMMEDIATE;
DROP TRIGGER IF EXISTS ev_ins; DROP TRIGGER IF EXISTS ev_upd; DROP TRIGGER IF EXISTS ev_del; DROP TABLE IF EXISTS line_totals;
CREATE TABLE line_totals(line_id INTEGER PRIMARY KEY REFERENCES order_lines(id) ON DELETE CASCADE, ${cols.map((c) => `${c} REAL NOT NULL DEFAULT 0`).join(', ')});
INSERT INTO line_totals SELECT line_id,${parts('').map((x) => `SUM(${x})`).join(',')} FROM events WHERE voided=0 GROUP BY line_id;
CREATE TRIGGER ev_ins AFTER INSERT ON events BEGIN ${move('NEW', '+')} END;
CREATE TRIGGER ev_upd AFTER UPDATE OF line_id,type,qty,voided ON events BEGIN ${move('OLD', '-')} ${move('NEW', '+')} END;
CREATE TRIGGER ev_del AFTER DELETE ON events BEGIN ${move('OLD', '-')} END;
COMMIT;`);

db.exec(`
CREATE VIEW line_status AS
WITH b AS (SELECT l.*, COALESCE(cast_q,0) cast_q, COALESCE(reject_q,0) reject_q, COALESCE(irej_q,0) insp_rejected, COALESCE(accept_q,0) accepted,
  l.open_process+COALESCE(cast_q-reject_q-finish_q+proc_q,0) process,
  l.open_finish+COALESCE(finish_q+rok_q+xfer_q-accept_q-irej_q,0) awaiting,
  COALESCE(irej_q-rok_q-rscrap_q,0) rework, COALESCE(accept_q-disp_q,0) ready,
  l.open_dispatch+COALESCE(disp_q,0) dispatched, l.open_short+COALESCE(short_q,0) short_closed
  FROM order_lines l LEFT JOIN line_totals e ON e.line_id=l.id)
SELECT b.*, b.qty-b.dispatched-b.short_closed balance,
  MAX(0, b.qty-b.dispatched-b.short_closed-b.process-b.awaiting-b.rework-b.ready) to_cast FROM b;
`);

}

const cache = new Map();
const prep = (sql) => { let s = cache.get(sql); if (!s) cache.set(sql, (s = db.prepare(sql))); return s; };
function cleanRow(row) {
  if (row) delete row._metadata;
  return row;
}
export const all = (sql, ...p) => prep(sql).all(...p).map(cleanRow);
export const get = (sql, ...p) => cleanRow(prep(sql).get(...p));
export const run = (sql, ...p) => prep(sql).run(...p);

let depth = 0;
export function tx(fn) {
  if (depth) return fn();
  db.exec('BEGIN IMMEDIATE'); depth++;
  try { const r = fn(); db.exec('COMMIT'); return r; }
  catch (e) { db.exec('ROLLBACK'); throw e; }
  finally { depth--; }
}

export class HttpError extends Error { constructor(status, msg, extra) { super(msg); this.status = status; this.extra = extra; } }
export const bad = (msg, extra) => new HttpError(400, msg, extra);
export const audit = (user, action, entity, id) => run('INSERT INTO audit(user,action,entity,entity_id) VALUES(?,?,?,?)', user?.name ?? 'system', action, entity ?? null, id ?? null);

export const today = () => { const d = new Date(); return new Date(d - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10); };
export const finYear = (date) => { const [y, m] = date.split('-').map(Number); const s = m >= 4 ? y : y - 1; return `${s % 100}${(s + 1) % 100}`; };
export function nextNo(name) {
  run('INSERT INTO counters(name,value) VALUES(?,1) ON CONFLICT(name) DO UPDATE SET value=value+1', name);
  return get('SELECT value FROM counters WHERE name=?', name).value;
}
export const isDate = (s) => typeof s === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(s) && !Number.isNaN(Date.parse(s)) && new Date(s).toISOString().startsWith(s);

export const DEFAULT_SETTINGS = {
  guideline: { minFittingNr: 151, minPipeFactor: 1.19 },
  EXPORT: {
    currency: 'USD', fx: 87, fobMarkup: 1, mode: 'Water', freightAir: null, freightWater: 750, freightRoad: null, containers: null, containerMt: 7.8, packAllowancePct: 10,
    incoterm: 'CIF', port: 'Colombo Port', process: 'EXPORT', gstPct: 0
  },
  DOMESTIC: { currency: 'INR', fx: 1, fobMarkup: 1, mode: 'Road', freightAir: null, freightWater: null, freightRoad: null, containers: null, containerMt: 7.8, packAllowancePct: 0, incoterm: 'FOR', port: 'Site', process: 'DOMESTIC', gstPct: 18 },
  common: {
    fittingNr: 151, baseCategoryCost: 92, transportFitting: 5000, tpiPct: 1, packingPerKg: 0.5, paintPerMt: 3100,
    gasket: true, gasketFactor: 1.3, boltsPct: 0, commissionPct: 0, commissionBasis: 'Basic', payment: 'Advance', creditDays: 0,
    pipeFactor: 1.35, fullLengthFactor: 1.2, fullLengthFrom: 5000, flangeRate: 95, transportPipe: 5000, pipeClass: 'K9', pipeGasket: false,
    standard: 'ISO2531', coating: 'Bitumen'
  },
  terms: {
    material: 'All quoted materials are made of Ductile Iron. Includes EPDM Gasket for Socket Fittings (Push-on Joints) only.',
    coating: 'Int. PLC & Ext. Zinc 150 g/m² + Bitumen 70µm.',
    drilling: 'Flange drilling as per EN 1092-2. PN as mentioned in the material description.',
    payment: '100% in advance with the order. Price valid for 30 Days.',
    loadingPort: 'Kolkata / Haldia, India'
  }
};
export const setting = (k) => { const r = get('SELECT value FROM settings WHERE key=?', k); return r ? { ...DEFAULT_SETTINGS[k], ...JSON.parse(r.value) } : DEFAULT_SETTINGS[k]; };

if (!usingTurso && !get('SELECT 1 x FROM categories LIMIT 1')) tx(() => {
  const m = JSON.parse(fs.readFileSync(path.join(SEED_DIR, 'masters.json')));
  for (const [t, rows] of Object.entries(m)) for (const r of rows) {
    const k = Object.keys(r);
    run(`INSERT INTO ${t}(${k.join(',')}) VALUES(${k.map(() => '?').join(',')})`, ...Object.values(r));
  }
  // EXP/26-27 is already at 375 in the existing Excel register
  run("INSERT INTO counters(name,value) VALUES('EXP-2627',375)");
});
