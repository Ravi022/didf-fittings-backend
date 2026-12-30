import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { randomBytes } from 'node:crypto';
import { after } from 'node:test';
import pg from 'pg';

if (!process.env.TEST_DATABASE_URL) throw new Error('Set TEST_DATABASE_URL to a disposable PostgreSQL database.');
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'ffp-'));
const schema = 'ffp_' + randomBytes(8).toString('hex');
const admin = new pg.Pool({ connectionString: process.env.TEST_DATABASE_URL });
await admin.query('CREATE SCHEMA ' + schema);
const url = new URL(process.env.TEST_DATABASE_URL);
url.searchParams.set('options', '-c search_path=' + schema);
process.env.DATABASE_URL = url.href;
process.env.DATA_DIR = dir;
process.env.PASSWORD_KEY = randomBytes(32).toString('hex');
delete process.env.VERCEL;
delete process.env.COOKIE_SECURE;
const { db, initializeSchema, insertRows, run } = await import('../src/db.js');
after(async () => {
  try { await db.end(); await admin.query('DROP SCHEMA ' + schema + ' CASCADE'); }
  finally { await admin.end(); fs.rmSync(dir, { recursive: true, force: true }); }
});

export const fixture = JSON.parse(fs.readFileSync(new URL('./quotation-375.json', import.meta.url)));
export async function seedUsers() {
  await initializeSchema();
  const { hash, seal } = await import('../src/auth.js');
  const password = 'test-password';
  const roles = { admin: 'Administrator', sales: 'Sales', pricing: 'Pricing desk', plant: 'Plant', inspection: 'Inspection' };
  await insertRows('users(username,name,role,pass,sealed)', Object.entries(roles).map(([role, name]) =>
    [role, name, role, hash(password), role === 'sales' ? null : seal(password)]));
}
export async function seedItems() {
  await initializeSchema();
  const { parseItem } = await import('../src/parse.js');
  for (const [d, , w] of fixture) if (!/PIPE/.test(d) && d !== 'FLANGED ADAPTOR 500 PN-16') {
    await run('INSERT INTO items(description,match_key,weight) VALUES(?,?,?) ON CONFLICT DO NOTHING', d, parseItem(d).key, w);
  }
}
