import fs from 'node:fs'; import os from 'node:os'; import path from 'node:path';
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'ffp-'));
process.env.DATA_DIR = dir; process.on('exit', () => fs.rmSync(dir, { recursive: true, force: true }));
export const fixture = JSON.parse(fs.readFileSync(new URL('./quotation-375.json', import.meta.url)));
export async function seedItems() {
  const { run } = await import('../src/db.js'); const { parseItem } = await import('../src/parse.js');
  for (const [d, , w] of fixture) if (!/PIPE/.test(d) && d !== 'FLANGED ADAPTOR 500 PN-16') run('INSERT INTO items(description,match_key,weight) VALUES(?,?,?) ON CONFLICT DO NOTHING', d, parseItem(d).key, w);
}
