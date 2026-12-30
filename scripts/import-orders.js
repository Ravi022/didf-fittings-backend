// Usage: npm run import-orders -- "/path/to/Order & Idle File.xlsx"
import { db } from '../src/db.js';
import { importOrderFile } from '../src/excel/read.js';
const f = process.argv[2];
if (!f) { console.error('Give the path of the Order & Idle workbook.'); process.exit(1); }
try {
  const r = await importOrderFile(f);
  console.log({ ...r, warnings: r.warnings.length });
  r.warnings.slice(0, 40).forEach((w) => console.log(' -', w));
} finally {
  await db.end();
}
