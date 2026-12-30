import './setup.js';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { DatabaseSync } from 'node:sqlite';
const { get, run } = await import('../src/db.js');
const { hash, login, seal } = await import('../src/auth.js');
const { migrateUsers } = await import('../scripts/migrate-users.js');

test('copies only users, preserves sign-in, and refuses to overwrite accounts', async () => {
  const file = path.join(process.env.DATA_DIR, 'source.db');
  const source = new DatabaseSync(file);
  source.exec(`CREATE TABLE users(id INTEGER, username TEXT, name TEXT, role TEXT, pass TEXT, active INTEGER, sealed TEXT);
    CREATE TABLE orders(id INTEGER); INSERT INTO orders VALUES(1);
    CREATE TABLE sessions(token TEXT); INSERT INTO sessions VALUES('old');`);
  const pass = hash('copied-password'), sealed = seal('copied-password');
  const insert = source.prepare('INSERT INTO users VALUES(?,?,?,?,?,?,?)');
  insert.run(7, 'existing', 'Existing user', 'admin', pass, 1, 'invalid');
  await assert.rejects(migrateUsers(file), /PASSWORD_KEY/);
  assert.equal((await get("SELECT to_regclass('users') AS users")).users, null);
  source.prepare('UPDATE users SET sealed=? WHERE id=7').run(sealed);
  source.close();

  assert.equal(await migrateUsers(file), 1);
  assert.deepEqual(await get('SELECT * FROM users'), { id: 7, username: 'existing', name: 'Existing user', role: 'admin', pass, active: 1, sealed });
  assert.equal((await get('SELECT COUNT(*) n FROM orders')).n, 0);
  assert.equal((await get('SELECT COUNT(*) n FROM sessions')).n, 0);
  const signedIn = await login('existing', 'copied-password', { cookie() {} });
  assert.equal(signedIn.id, 7);
  assert.equal((await run("INSERT INTO users(username,name,role,pass) VALUES('next','Next','plant',?)", pass)).lastInsertRowid, 8);
  await assert.rejects(migrateUsers(file), /already has users/);
});
