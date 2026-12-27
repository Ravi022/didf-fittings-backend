import { DatabaseSync } from 'node:sqlite';
import { createClient } from '@libsql/client/web';

const remote = createClient({ url: process.env.TURSO_DATABASE_URL, authToken: process.env.TURSO_AUTH_TOKEN });
const local = new DatabaseSync(process.env.DB_FILE || 'data/plant.db', { readOnly: true });
const quote = name => '"' + name.replaceAll('"', '""') + '"';
const schema = "SELECT type,name,sql FROM sqlite_master WHERE sql IS NOT NULL AND name NOT LIKE 'sqlite_%' ORDER BY rowid";
const transient = new Set(['sessions', 'import_jobs']);

try {
  local.exec('BEGIN');
  const objects = local.prepare(schema).all();
  // Older installations rebuilt users after enquiries during the role migration.
  const tables = objects.filter(o => o.type === 'table')
    .sort((a, b) => Number(b.name === 'users') - Number(a.name === 'users'));
  if (!tables.some(t => t.name === 'orders')) throw Error('Check the local database path');
  if (local.prepare('PRAGMA foreign_key_check').get()) throw Error('Invalid local references');
  const statements = tables.map(t => t.sql);
  const checks = [];
  for (const { name } of tables) {
    if (transient.has(name)) continue;
    const table = quote(name);
    const columns = local.prepare('PRAGMA table_info(' + table + ')').all().map(c => quote(c.name));
    const sql = 'SELECT ' + columns.join(',') + ' FROM ' + table + ' ORDER BY rowid';
    const rows = local.prepare(sql).all().map(row => Object.values(row));
    checks.push({ name, sql, rows });
    const tuple = '(' + columns.map(() => '?').join(',') + ')';
    for (let i = 0; i < rows.length; i += 40) {
      const group = rows.slice(i, i + 40);
      statements.push({
        sql: 'INSERT INTO ' + table + ' VALUES ' + group.map(() => tuple).join(','),
        // Preserve precision across the HTTP JSON parser using SQLite column affinity.
        args: group.flat().map(value => typeof value === 'number' && !Number.isInteger(value)
          ? value.toPrecision(17) : value)
      });
    }
  }
  // Install event triggers after loading the existing totals to avoid double counting.
  statements.push(...objects.filter(o => o.type !== 'table').map(o => o.sql));
  const existing = await remote.execute(schema);
  if (!existing.rows.length && process.argv.includes('--apply')) {
    await remote.batch(statements, 'write');
  } else if (!existing.rows.length) {
    throw Error('Empty database. Use --apply for initial migration.');
  }
  const differences = [];
  for (const { name, sql, rows } of checks) {
    const result = await remote.execute(sql);
    const actual = result.rows.map(row => result.columns.map(column => row[column]));
    if (JSON.stringify(actual) !== JSON.stringify(rows)) differences.push(name);
    console.log(name, actual.length);
  }
  if (differences.length) throw Error('Differences in ' + differences.join(', '));
  if ((await remote.execute('PRAGMA foreign_key_check')).rows.length) throw Error('Invalid remote references');
  console.log('All persistent records match.');
} finally {
  local.close();
  remote.close();
}
