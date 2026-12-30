import { DatabaseSync } from 'node:sqlite';
import { isDeepStrictEqual } from 'node:util';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import { all, db, get, initializeSchema, insertRows, tx } from '../src/db.js';
import { lookUp } from '../src/auth.js';

const columns = ['id', 'username', 'name', 'role', 'pass', 'active', 'sealed'];
const fields = columns.join(',');
const select = 'SELECT ' + fields + ' FROM users ORDER BY id';

async function readUsers(file) {
  if (file) {
    const source = new DatabaseSync(file, { readOnly: true });
    try { return source.prepare(select).all(); } finally { source.close(); }
  }
  const { TURSO_DATABASE_URL: url, TURSO_AUTH_TOKEN: authToken } = process.env;
  if (!url || !authToken) throw new Error('Supply a SQLite file or set both Turso credentials for this one-time copy.');
  const { createClient } = await import('@libsql/client/web');
  const source = createClient({ url, authToken });
  try { return (await source.execute(select)).rows; } finally { source.close(); }
}

export async function migrateUsers(file) {
  const source = await readUsers(file);
  if (!source.length) throw new Error('The source has no users.');
  if (source.some((user) => user.sealed !== null && lookUp(user) === null)) {
    throw new Error('PASSWORD_KEY could not verify all sealed passwords.');
  }
  const values = source.map((user) => columns.map((column) => user[column]));
  return tx(async () => {
    await initializeSchema();
    if (await get('SELECT 1 FROM users LIMIT 1')) throw new Error('The PostgreSQL database already has users.');
    await insertRows('users(' + fields + ')', values);
    const copied = (await all(select)).map((user) => columns.map((column) => user[column]));
    if (!isDeepStrictEqual(values, copied)) throw new Error('Copied users differ from the source.');
    await get("SELECT setval(pg_get_serial_sequence('users','id'), (SELECT max(id) FROM users))");
    return copied.length;
  });
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try {
    console.log('Migrated and verified ' + await migrateUsers(process.argv[2]) + ' user accounts.');
  } catch (error) {
    console.error(error.message);
    process.exitCode = 1;
  } finally {
    await db.end();
  }
}
