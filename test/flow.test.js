import { test, after } from 'node:test'; import assert from 'node:assert/strict'; import ExcelJS from 'exceljs';
import { fixture, seedItems } from './setup.js';
const { app } = await import('../src/app.js'); const { run, get, today } = await import('../src/db.js'); const { hash } = await import('../src/auth.js');
await seedItems(); run('UPDATE users SET pass=?', hash('test-password'));
const srv = app.listen(0, '127.0.0.1'); await new Promise((r) => srv.once('listening', r)); after(() => { srv.close(); srv.closeAllConnections(); });
const base = `http://127.0.0.1:${srv.address().port}/api`;
const as = async (username) => {
  const r = await fetch(base + '/login', { method: 'POST', headers: { 'content-type': 'application/json', 'x-app': 'ffp' }, body: JSON.stringify({ username, password: 'test-password' }) });
  const cookie = r.headers.get('set-cookie').split(';')[0];
  return async (method, url, body) => { const form = body instanceof FormData; const q = await fetch(base + url, { method, headers: { cookie, 'x-app': 'ffp', ...(form ? {} : { 'content-type': 'application/json' }) }, body: form ? body : body && JSON.stringify(body) }); const t = q.headers.get('content-type') ?? ''; return { s: q.status, d: t.includes('json') ? await q.json() : Buffer.from(await q.arrayBuffer()) }; };
};
const [sales, pricing, plant, inspection, admin] = await Promise.all(['sales', 'pricing', 'plant', 'inspection', 'admin'].map(as));
const ok = (r, s = 200) => { assert.equal(r.s, s, JSON.stringify(r.d).slice(0, 300)); return r.d; };
const T = today(); let qid, eid, oid, L;

test('enquiry to approved quotation', async () => {
  eid = ok(await sales('POST', '/enquiries', { customer: 'Test Buyer', received: T, market: 'EXPORT', lines: fixture.map(([description, qty]) => ({ description, qty })) }), 201).id;
  let d = ok(await sales('GET', `/enquiries/${eid}`)); qid = d.quotation.id; assert.equal(d.quotation.problems, 1); assert.match(d.enquiry.enq_no, /^EXP-\d{4}-\d{3}$/);
  assert.equal((await pricing('POST', `/quotations/${qid}/approve`)).s, 409);
  const bad = d.quotation.lines.find((l) => l.problem); ok(await sales('PATCH', `/quotations/${qid}/lines/${bad.id}`, { weight: 111.13 }));
  assert.equal((await sales('PATCH', `/quotations/${qid}/lines/${bad.id}`, { target_nr: 140 })).s, 403);
  ok(await pricing('PATCH', `/quotations/${qid}/lines/${bad.id}`, { target_nr: 140 }));
  assert.equal((await pricing('POST', `/quotations/${qid}/approve`)).s, 403, 'below guideline needs admin');
  ok(await pricing('PATCH', `/quotations/${qid}/lines/${bad.id}`, { target_nr: null })); ok(await pricing('POST', `/quotations/${qid}/approve`));
  assert.equal((await pricing('PATCH', `/quotations/${qid}`, { params: { fx: 80 } })).s, 409, 'approved quotation is locked');
});
test('Excel quotation opens and can be read back as a BOQ', async () => {
  const buf = ok(await sales('GET', `/quotations/${qid}/quotation.xlsx`)); const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf); assert.equal(wb.worksheets[0].getCell('C15').value, fixture[0][0]);
  const f = new FormData(); f.set('file', new Blob([buf]), 'q.xlsx'); const r = ok(await sales('POST', '/enquiries/read-items', f)); assert.equal(r.lines.length, 63); assert.equal(r.lines.reduce((s, l) => s + l.qty, 0), 133);
  assert.ok(ok(await sales('GET', `/quotations/${qid}/costsheet.xlsx`)).length > 5000);
});
test('PO, SAP number, raise', async () => {
  const lines = ok(await sales('GET', `/quotations/${qid}`)).quotation.lines; const po = lines.map((l, i) => ({ id: l.id, qty: i === 0 ? 18 : i === 1 ? 5 : 0 }));
  oid = ok(await sales('POST', `/quotations/${qid}/order`, { po_no: 'PO-1', po_date: T, lines: po }), 201).id;
  assert.equal((await sales('POST', `/quotations/${qid}/order`, { po_no: 'PO-1', po_date: T })).s, 409, 'no double order');
  const d = ok(await plant('GET', `/orders/${oid}`)); L = d.lines; assert.equal(L.length, 2); assert.ok(!('rate' in L[0]), 'plant login never sees rates');
  assert.equal((await plant('POST', '/events', { date: T, entries: [{ line_id: L[0].id, type: 'cast', qty: 1 }] })).s, 409, 'not raised yet');
  assert.equal((await sales('POST', `/orders/${oid}/raise`)).s, 400); ok(await sales('PATCH', `/orders/${oid}`, { so_no: '2000123123' })); ok(await sales('POST', `/orders/${oid}/raise`));
});
const st = async () => ok(await plant('GET', `/orders/${oid}`)).lines[0];
const ev = (...e) => (e.some(([t]) => ['accept', 'insp_reject'].includes(t)) ? inspection : plant)('POST', '/events', { date: T, entries: e.map(([type, qty]) => ({ line_id: L[0].id, type, qty })) });
test('18 inspected: 16 packed, 2 re-processed, then all 18 dispatched', async () => {
  ok(await ev(['cast', 20], ['reject', 2]), 201); ok(await ev(['finish', 18]), 201); assert.equal((await ev(['finish', 1])).s, 409);
  ok(await ev(['accept', 16], ['insp_reject', 2]), 201); let s = await st(); assert.deepEqual([s.ready, s.rework, s.awaiting, s.process], [16, 2, 0, 0]);
  const disp = (qty) => plant('POST', '/dispatches', { order_id: oid, date: T, vehicle: 'WB-01', lines: [{ line_id: L[0].id, qty }] });
  assert.equal((await disp(17)).s, 409); ok(await disp(16), 201);
  ok(await ev(['rework_ok', 2]), 201); ok(await ev(['accept', 2]), 201); const d2 = ok(await disp(2), 201).id; s = await st(); assert.deepEqual([s.dispatched, s.balance, s.ready], [18, 0, 0]);
  assert.ok(ok(await plant('GET', `/dispatches/${d2}/packing-list.xlsx`)).length > 3000);
  ok(await plant('POST', `/dispatches/${d2}/cancel`)); s = await st(); assert.deepEqual([s.dispatched, s.balance, s.ready], [16, 2, 2]);
  const finish = ok(await plant('GET', `/lines/${L[0].id}/events`)).find((e) => e.type === 'finish'); assert.equal((await plant('POST', `/events/${finish.id}/cancel`)).s, 409, 'cannot cancel an entry later steps rely on');
});
test('plant sheet: preview, all-or-nothing, no double upload', async () => {
  const fill = async (vals) => { const wb = new ExcelJS.Workbook(); await wb.xlsx.load(ok(await plant('GET', `/plant-sheet.xlsx?order=${oid}`))); const ws = wb.worksheets[0]; ws.eachRow((r) => { if (r.getCell(1).value === L[1].id) for (const [c, v] of Object.entries(vals)) r.getCell(Number(c)).value = v; }); return Buffer.from(await wb.xlsx.writeBuffer()); };
  const send = (buf, commit) => { const f = new FormData(); f.set('date', T); f.set('commit', commit ? '1' : '0'); f.set('file', new Blob([buf]), 'p.xlsx'); return plant('POST', '/plant-sheet', f); };
  const wrong = ok(await send(await fill({ 11: 3, 13: 5 }), true)); assert.equal(wrong.saved, false); assert.match(wrong.errors[0], /only 0 pcs in process|in process/); assert.equal(get('SELECT COUNT(*) n FROM events WHERE line_id=?', L[1].id).n, 0);
  const good = await fill({ 11: 6, 12: 1, 13: 5 }); assert.equal(ok(await send(good, false)).saved, false); assert.equal(get('SELECT COUNT(*) n FROM events WHERE line_id=?', L[1].id).n, 0);
  assert.equal(ok(await send(good, true)).saved, true); assert.equal((await send(good, true)).s, 409); assert.equal(get('SELECT awaiting FROM line_status WHERE id=?', L[1].id).awaiting, 5);
});
test('access and request checks', async () => {
  assert.equal((await fetch(base + '/orders')).status, 401); assert.equal((await plant('GET', `/quotations/${qid}`)).s, 403); assert.equal((await sales('POST', '/events', { date: T, entries: [] })).s, 403); assert.equal((await pricing('GET', '/users')).s, 403); ok(await admin('GET', '/users')); ok(await plant('GET', '/dashboard'));
  assert.equal((await ev(['cast', 1.5])).s, 400); assert.equal((await plant('POST', '/events', { date: '2999-01-01', entries: [{ line_id: L[0].id, type: 'cast', qty: 1 }] })).s, 400);
});

test('order workbook jobs preview and commit across batch boundaries', { timeout: 15000 }, async () => {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Summary');
  sheet.getRow(3).values = ['Batch No','Sales Order No','Line No','Material Code','Material Description','Unit','Unit','Sales','Total Order pcs','Total Dispatch','Short Closed','Finish','Finish','Process','Coating','Doc Created Date','Wt./Pcs','Customer Name','Country','INSPECTION AGENCY','PO No.','PO Date','IncoTerms','Rate/Pcs','Sales Person'];
  for (let i = 1; i <= 130; i++) {
    sheet.addRow(['B'+i,'SO'+i,i,'M','Test fitting','pc','pc','Domestic',2,0,0,0,0,0,null,null,1,'Customer']);
  }
  const file = new Blob([await book.xlsx.writeBuffer()]);
  for (const save of [false, true]) {
    const form = new FormData();
    form.append('file', file, 'orders.xlsx');
    form.append('commit', save ? '1' : '0');
    const { jobId } = ok(await admin('POST', '/import/order-file', form), 202);
    const url = '/import/order-file/' + jobId;
    assert.equal((await sales('GET', url)).s, 403);
    let job;
    do {
      await new Promise(resolve => setTimeout(resolve, 50));
      job = ok(await admin('GET', url));
    } while (['queued', 'running'].includes(job.status));
    assert.equal(job.status, 'completed', job.error);
    assert.equal(job.result.lines, 130);
    assert.equal(job.result.saved, save);
    assert.equal(get("SELECT count(*) n FROM orders o JOIN order_lines l ON o.id=l.order_id WHERE o.source='import' AND o.so_no='SO'||l.line_no").n, save ? 130 : 0);
  }
  run("DELETE FROM orders WHERE source='import'");
});

test('a cut-off workbook is refused at once instead of hanging', async () => {
  const wb = new ExcelJS.Workbook(); wb.addWorksheet('Summary').addRow(['x']); const whole = Buffer.from(await wb.xlsx.writeBuffer());
  for (const bytes of [whole.subarray(0, whole.length / 2), Buffer.from('not a workbook')]) {
    const f = new FormData(); f.append('commit', '0'); f.append('file', new Blob([bytes]), 'a.xlsx');
    const r = await admin('POST', '/import/order-file', f); assert.equal(r.s, 400); assert.match(r.d.error, /could not be read/);
  }
});

test('plant cannot pass its own work, inspection cannot make plant entries', async () => {
  const line = L[1].id, one = (who, type, qty = 1) => who('POST', '/events', { date: T, entries: [{ line_id: line, type, qty }] });
  for (const t of ['accept', 'insp_reject']) assert.equal((await one(plant, t)).s, 403, t);
  for (const t of ['cast', 'reject', 'finish', 'rework_ok', 'rework_scrap', 'short_close']) assert.equal((await one(inspection, t)).s, 403, t);
  for (const who of [sales, pricing]) assert.equal((await one(who, 'accept')).s, 403);
  assert.equal((await plant('POST', '/events', { date: T, entries: [{ line_id: line, type: 'cast', qty: 1 }, { line_id: line, type: 'accept', qty: 1 }] })).s, 403, 'mixed entry');
  const id = ok(await one(inspection, 'accept', 2), 201).ids[0]; assert.equal((await plant('POST', `/events/${id}/cancel`)).s, 403); ok(await inspection('POST', `/events/${id}/cancel`));
  const cast = ok(await plant('GET', `/lines/${line}/events`)).find((e) => e.type === 'cast'); assert.equal((await inspection('POST', `/events/${cast.id}/cancel`)).s, 403);
  assert.equal((await inspection('POST', '/dispatches', { order_id: oid, date: T, vehicle: 'X', lines: [{ line_id: line, qty: 1 }] })).s, 403); assert.equal((await inspection('POST', '/idle/transfer', {})).s, 403);
  for (const url of [`/quotations/${qid}`, '/users', '/masters']) assert.equal((await inspection('GET', url)).s, 403, url);
  assert.ok(ok(await inspection('GET', `/orders/${oid}`)).lines.every((l) => !('rate' in l))); assert.equal(ok(await inspection('GET', '/dashboard')).counts, null);
});
test('inspection sheet has only inspection columns, and plant cannot upload it', async () => {
  const sheet = async (who) => { const wb = new ExcelJS.Workbook(); await wb.xlsx.load(ok(await who('GET', `/plant-sheet.xlsx?order=${oid}`))); return wb; };
  const heads = (wb) => wb.worksheets[0].getRow(1).values.slice(11); assert.ok(!heads(await sheet(plant)).some((h) => /inspection/i.test(h)));
  const wb = await sheet(inspection); assert.deepEqual(heads(wb), ['Inspection accepted', 'Inspection rejected', 'Remark']);
  wb.worksheets[0].eachRow((r) => { if (r.getCell(1).value === L[1].id) { r.getCell(11).value = 4; r.getCell(12).value = 1; } }); const buf = Buffer.from(await wb.xlsx.writeBuffer());
  const send = (who) => { const f = new FormData(); f.set('date', T); f.set('commit', '1'); f.set('file', new Blob([buf]), 'i.xlsx'); return who('POST', '/plant-sheet', f); };
  const no = ok(await send(plant)); assert.equal(no.saved, false); assert.match(no.errors[0], /entered by the inspection team/);
  assert.equal(ok(await send(inspection)).saved, true); assert.deepEqual({ ...get('SELECT ready,rework,awaiting FROM line_status WHERE id=?', L[1].id) }, { ready: 4, rework: 1, awaiting: 0 });
});
test('an older database gets the role and keeps its users and sign-ins', async () => {
  const { DatabaseSync } = await import('node:sqlite'), { spawnSync } = await import('node:child_process'); const file = `${process.env.DATA_DIR}/old.db`, d = new DatabaseSync(file);
  d.exec("CREATE TABLE users(id INTEGER PRIMARY KEY, username TEXT UNIQUE NOT NULL, name TEXT NOT NULL, role TEXT NOT NULL CHECK(role IN ('sales','pricing','plant','admin')), pass TEXT NOT NULL, active INTEGER NOT NULL DEFAULT 1); CREATE TABLE sessions(token TEXT PRIMARY KEY, user_id INTEGER NOT NULL REFERENCES users(id), expires INTEGER NOT NULL); INSERT INTO users VALUES(7,'a','A','plant','p',0); INSERT INTO sessions VALUES('t',7,1)"); d.close();
  for (let i = 0; i < 2; i++) { const p = spawnSync(process.execPath, ['--input-type=module', '-e', `await import(${JSON.stringify(new URL('../src/db.js', import.meta.url).href)})`], { env: { ...process.env, DB_FILE: file }, encoding: 'utf8' }); assert.equal(p.status, 0, p.stderr); }
  const x = new DatabaseSync(file); assert.deepEqual({ ...x.prepare('SELECT * FROM users').get() }, { id: 7, username: 'a', name: 'A', role: 'plant', pass: 'p', active: 0, sealed: null });
  assert.match(x.prepare("SELECT sql FROM sqlite_master WHERE name='sessions'").get().sql, /REFERENCES "?users"?\(id\)/); x.exec("INSERT INTO users(username,name,role,pass) VALUES('i','I','inspection','p')"); assert.throws(() => x.exec("INSERT INTO users(username,name,role,pass) VALUES('z','Z','boss','p')")); x.close();
});

test('running totals always equal the entries', async () => {
  const { db, all: rows } = await import('../src/db.js');
  const kinds = ['cast', 'reject', 'finish', 'accept', 'insp_reject', 'rework_ok', 'rework_scrap', 'dispatch', 'short_close', 'xfer_in', 'xfer_out', 'proc_in', 'proc_out'];
  const same = () => { for (const l of rows('SELECT * FROM line_status')) {
    const n = Object.fromEntries(kinds.map((k) => [k, get('SELECT COALESCE(SUM(qty),0) n FROM events WHERE line_id=? AND type=? AND voided=0', l.id, k).n]));
    assert.deepEqual([l.process, l.awaiting, l.rework, l.ready, l.dispatched, l.short_closed], [l.open_process + n.cast - n.reject - n.finish + n.proc_in - n.proc_out, l.open_finish + n.finish + n.rework_ok + n.xfer_in - n.xfer_out - n.accept - n.insp_reject, n.insp_reject - n.rework_ok - n.rework_scrap, n.accept - n.dispatch, l.open_dispatch + n.dispatch, l.open_short + n.short_close]);
  } };
  same(); db.exec('BEGIN');
  for (let i = 0; i < 300; i++) run('INSERT INTO events(line_id,date,type,qty,voided) VALUES(?,?,?,?,?)', L[i % L.length].id, T, kinds[i % 13], 1 + i % 7, i % 17 ? 0 : 1); same();
  run('UPDATE events SET voided=1-voided WHERE id%3=0'); same(); run('UPDATE events SET qty=qty+2 WHERE id%5=0'); same(); run('DELETE FROM events WHERE id%4=0 AND pair_id IS NULL'); same(); db.exec('ROLLBACK'); same();
});
test('a change answers with the updated enquiry', async () => {
  const id = ok(await sales('POST', '/enquiries', { customer: 'B', received: T, market: 'EXPORT', lines: [{ description: fixture[0][0], qty: 1 }] }), 201).id, a = ok(await sales('GET', `/enquiries/${id}`)), q = a.quotation;
  const b = ok(await sales('PATCH', `/quotations/${q.id}/lines/${q.lines[0].id}`, { qty: 3 })); assert.deepEqual(b, ok(await sales('GET', `/enquiries/${id}`))); assert.equal(b.quotation.totals.qty, 3);
  assert.equal(ok(await sales('GET', '/enquiries')).find((e) => e.id === id).qty, 3); assert.equal(ok(await pricing('POST', `/quotations/${q.id}/approve`)).quotation.status, 'approved');
  assert.equal(ok(await sales('GET', '/enquiries')).find((e) => e.id === id).qty, 3); const rev = ok(await sales('POST', `/quotations/${q.id}/revise`)); assert.equal(rev.quotation.rev, 1); assert.equal(rev.quotation.status, 'draft');
});

test('footer lines in a BOQ are not taken as items', async () => {
  const wb = new ExcelJS.Workbook(), ws = wb.addWorksheet('A'); for (const r of [['Sl No', 'Description', 'Qty'], [1, 'ALL FLANGED TEE 500 X 80 PN-16', 2], [2, 'NUT & BOLT SET 80', 4], [null, 'Total', 6], [null, 'Approx Container', 3], [null, 'Freight', 2250]]) ws.addRow(r);
  const f = new FormData(); f.set('file', new Blob([await wb.xlsx.writeBuffer()]), 'b.xlsx'); const r = ok(await sales('POST', '/enquiries/read-items', f));
  assert.deepEqual(r.lines.map((l) => l.qty), [2, 4]); assert.equal(r.skipped.length, 2);
});

test('dashboard drill-down adds up at every level', async () => {
  const d = ok(await admin('GET', '/dashboard')), top = ok(await admin('GET', '/dashboard/drill')), near = (a, b) => assert.ok(Math.abs(a - b) < 1e-6, `${a} ${b}`), add = (rows, k) => rows.reduce((s, x) => s + x[k], 0);
  for (const k of ['balance', 'balance_mt', 'to_cast', 'process', 'awaiting', 'rework', 'ready_mt']) near(add(top.rows, k), d.plant[k]);
  for (const c of top.rows) {
    const l2 = ok(await admin('GET', `/dashboard/drill?customer=${encodeURIComponent(c.id)}`)); near(add(l2.rows, 'balance_mt'), c.balance_mt); near(l2.total.awaiting, c.awaiting);
    const l3 = ok(await admin('GET', `/dashboard/drill?customer=${encodeURIComponent(c.id)}&order=${l2.rows[0].id}`)); near(add(l3.rows, 'balance'), l2.rows[0].balance);
  }
  assert.equal((await admin('GET', '/dashboard/drill?order=99999')).s, 404);
  const t = ok(await plant('GET', `/dashboard/trend?from=2026-01-01&to=${T}`)), m = ok(await plant('GET', `/dashboard/trend?from=2026-01-01&to=${T}&by=month`));
  for (const k of ['cast', 'finish', 'accept', 'dispatch', 'reject']) { assert.equal(add(t, k), add(m, k)); assert.equal(add(ok(await plant('GET', `/dashboard/entries?measure=${k}&from=2026-01-01&to=${T}`)), 'qty'), add(t, k)); }
  assert.ok(add(t, 'cast') > 0); assert.equal((await plant('GET', '/dashboard/trend?from=x&to=y')).s, 400);
});
test('activity says who did what to which record', async () => {
  const a = ok(await admin('GET', '/activity')), p = ok(await plant('GET', '/activity')); assert.ok(a.rows.some((x) => x.enquiry_id && x.no)); assert.ok(p.rows.every((x) => !x.enquiry_id && x.kind !== 'setup'));
  for (const k of ['sales', 'production', 'inspection', 'dispatch', 'setup']) assert.ok(ok(await admin('GET', `/activity?kind=${k}`)).rows.every((x) => x.kind === k));
  const c = ok(await admin('GET', '/activity?kind=production')).rows.find((x) => /^Casting \d+/.test(x.action)); assert.equal(ok(await plant('GET', `/activity/${c.id}`)).reduce((s, e) => s + (e.type === 'cast' ? e.qty : 0), 0) >= Number(c.action.match(/\d+/)[0]), true);
  const u = ok(await admin('GET', '/activity?kind=setup')).rows[0]; if (u) assert.equal((await plant('GET', `/activity/${u.id}`)).s, 404);
  if (a.more) { const n = ok(await admin('GET', `/activity?before=${a.rows.at(-1).id}`)); assert.ok(n.rows.every((x) => x.id < a.rows.at(-1).id)); }
});

const TEE = 'ALL FLANGED TEE 500 X 80 PN-16';
const template = async (rows) => { const wb = new ExcelJS.Workbook(); await wb.xlsx.load(ok(await sales('GET', '/enquiries/template.xlsx'))); rows.forEach((r, i) => r.forEach((v, c) => { wb.worksheets[0].getRow(i + 2).getCell(c + 1).value = v; })); const f = new FormData(); f.set('file', new Blob([await wb.xlsx.writeBuffer()]), 't.xlsx'); return sales('POST', '/enquiries/read-items', f); };
test('template: filled in, uploaded and priced with its own weight, NR, coating and paint', async () => {
  assert.equal((await plant('GET', '/enquiries/template.xlsx')).s, 403);
  const none = await template([]); assert.equal(none.s, 400); assert.match(none.d.error, /Fill in a Description/);
  const r = ok(await template([['1.1', TEE, 2, 300, 160, 'Epoxy blue', 5000], ['1.2', TEE, 1], ['1.3', TEE, 1, null, null, null, 0], ['1.4', TEE, null, 10], ['1.5', null, 3], ['1.6', TEE, 1, 'abc', '151,000', null, -4]]));
  assert.deepEqual(r.lines[0], { boq_no: '1.1', description: TEE, qty: 2, weight: 300, target_nr: 160, coating: 'Epoxy blue', paint_mt: 5000 });
  assert.deepEqual(r.lines[1], { boq_no: '1.2', description: TEE, qty: 1, weight: null, target_nr: null, coating: null, paint_mt: null }); assert.equal(r.lines[2].paint_mt, 0);
  assert.equal(r.lines.length, 4); assert.equal(r.skipped.length, 2); assert.equal(r.warnings.length, 3); assert.deepEqual([r.lines[3].weight, r.lines[3].target_nr, r.lines[3].paint_mt], [null, null, null]);
  const id = ok(await sales('POST', '/enquiries', { customer: 'T', received: T, market: 'EXPORT', lines: r.lines }), 201).id, q = ok(await sales('GET', `/enquiries/${id}`)).quotation, [a, b, c] = q.lines;
  assert.deepEqual([a.weight, a.nr_kg, a.coating, a.paint_rate, a.pw.coating], [300, 160, 'Epoxy blue', 5000, 1500]); assert.deepEqual([b.nr_kg, b.coating, b.paint_rate], [151, 'Bitumen', 3100]); assert.equal(c.pw.coating, 0); assert.ok(c.rate < b.rate);
  assert.equal((await sales('PATCH', `/quotations/${q.id}/lines/${a.id}`, { paint_mt: 0 })).s, 403); ok(await sales('PATCH', `/quotations/${q.id}/lines/${a.id}`, { coating: 'Zinc' }));
  assert.equal(ok(await pricing('PATCH', `/quotations/${q.id}/lines/${a.id}`, { paint_mt: 0 })).quotation.lines[0].pw.coating, 0); assert.equal((await pricing('PATCH', `/quotations/${q.id}/lines/${a.id}`, { target_nr: 151000 })).s, 400);
  assert.match(ok(await pricing('PATCH', `/quotations/${q.id}/lines/${a.id}`, { paint_mt: 3.1 })).quotation.lines[0].warning, /per kg/);
  ok(await pricing('POST', `/quotations/${q.id}/approve`)); const rev = ok(await sales('POST', `/quotations/${q.id}/revise`)).quotation; assert.deepEqual([rev.lines[0].paint_mt, rev.lines[0].target_nr, rev.lines[0].coating], [3.1, 160, 'Zinc']);
});
test('a low NR given by sales still needs an administrator', async () => {
  const id = ok(await sales('POST', '/enquiries', { customer: 'L', received: T, market: 'EXPORT', lines: [{ description: TEE, qty: 1, target_nr: 120 }] }), 201).id, q = ok(await sales('GET', `/enquiries/${id}`)).quotation;
  assert.equal(q.below, 1); assert.equal((await pricing('POST', `/quotations/${q.id}/approve`)).s, 403); ok(await admin('POST', `/quotations/${q.id}/approve`));
  assert.equal((await sales('POST', '/enquiries', { customer: 'L', received: T, market: 'EXPORT', lines: [{ description: TEE, qty: 1, target_nr: -5 }] })).s, 400);
});
test('freight goes by mode, and a missing one stops approval', async () => {
  const id = ok(await sales('POST', '/enquiries', { customer: 'F', received: T, market: 'EXPORT', lines: [{ description: TEE, qty: 1 }] }), 201).id, q = ok(await sales('GET', `/enquiries/${id}`)).quotation, set = async (params) => ok(await pricing('PATCH', `/quotations/${q.id}`, { params })).quotation;
  assert.equal(q.totals.freight, 750); assert.match(q.terms[4][1], /via SEA \(Loading Port/);
  const air = await set({ mode: 'Air' }); assert.equal(air.freight_missing, true); assert.match((await pricing('POST', `/quotations/${q.id}/approve`)).d.error, /by air/);
  const paid = await set({ freightAir: 4000 }); assert.equal(paid.totals.freight, 4000); assert.equal(paid.freight_missing, false); assert.match(paid.terms[4][1], /via AIR/);
  assert.equal((await set({ mode: 'Water' })).totals.freight, 750); assert.equal((await set({ mode: 'Air', incoterm: 'FOB', freightAir: '' })).freight_missing, false); assert.equal((await pricing('PATCH', `/quotations/${q.id}`, { params: { mode: 'Rail' } })).s, 400);
});
test('inputs saved in the old form give the same price', async () => {
  const { modern, priceLine, defaultParams } = await import('../src/quote.js'), now = defaultParams('EXPORT'), { mode, freightAir, freightWater, freightRoad, paintPerMt, ...rest } = now, old = { ...rest, freightPerContainer: 750, extraCharges: 0, paint: true, paintPerKg: 3.1, zinc: false, zincPerKg: 0.5, cement: false, cementPerKg: 3 };
  assert.deepEqual(modern(old), now); assert.equal(modern({ ...old, paint: false }).paintPerMt, 0); const l = { description: TEE, qty: 1 }; assert.equal(priceLine(l, modern(old)).rate, priceLine(l, now).rate);
});

test('PO sheet: items changed, added and removed end up in the order', async () => {
  const D = [TEE, 'DOUBLE SOCKET BEND 500 X 45', 'BLANK FLANGE 300 PN-16', 'BLANK FLANGE 500 PN-16'];
  const id = ok(await sales('POST', '/enquiries', { customer: 'PO', received: T, market: 'EXPORT', lines: D.map((description) => ({ description, qty: 10 })) }), 201).id, q = ok(await sales('GET', `/enquiries/${id}`)).quotation, url = `/quotations/${q.id}`;
  assert.equal((await sales('GET', `${url}/po-sheet.xlsx`)).s, 409, 'not approved yet'); ok(await pricing('POST', `${url}/approve`)); assert.equal((await plant('GET', `${url}/po-sheet.xlsx`)).s, 403);
  const buf = ok(await sales('GET', `${url}/po-sheet.xlsx`)), send = async (edit) => { const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf); edit(wb.worksheets[0]); const f = new FormData(); f.set('file', new Blob([await wb.xlsx.writeBuffer()]), 'p.xlsx'); return sales('POST', `${url}/po-sheet`, f); };
  const same = ok(await send(() => {})); assert.deepEqual([same.errors, same.added, same.removed, same.changed, same.lines.length], [[], 0, 0, 0, 4]); assert.equal(Math.round(same.lines.reduce((s, l) => s + l.qty * l.rate, 0) * 100), Math.round(q.totals.amount * 100));
  const po = ok(await send((ws) => { ws.getCell('E6').value = 25; ws.getCell('H6').value = 1; ws.getCell('F7').value = 99; ws.getCell('G7').value = 'Epoxy'; ws.getCell('E8').value = 0; ws.spliceRows(9, 1); ws.getCell('C10').value = 'BLANK FLANGE 300 PN-16'; ws.getCell('E10').value = 3; ws.getCell('H10').value = '1,050.5'; }));
  assert.deepEqual([po.errors, po.added, po.removed, po.changed, po.cheaper], [[], 1, 2, 2, 1]); assert.equal(get('SELECT COUNT(*) n FROM orders WHERE quotation_id=?', q.id).n, 0, 'a preview saves nothing');
  const bad = ok(await send((ws) => { ws.getCell('E6').value = 2.5; ws.getCell('E7').value = null; ws.getCell('A8').value = 999999; ws.getCell('C12').value = 'NEW THING 80'; ws.getCell('E12').value = 1; })); assert.equal(bad.errors.length, 4); assert.match(bad.errors[0], /^Row 6: .*whole number/);
  const f = new FormData(); f.set('file', new Blob([ok(await sales('GET', '/enquiries/template.xlsx'))]), 'x.xlsx'); assert.match((await sales('POST', `${url}/po-sheet`, f)).d.error, /not the PO sheet/);
  assert.equal((await sales('POST', `${url}/order`, { po_no: 'P', po_date: T, lines: [{ id: q.lines[0].id, qty: 1, rate: -1 }] })).s, 400); assert.equal((await sales('POST', `${url}/order`, { po_no: 'P', po_date: T, lines: [] })).s, 400);
  const oid = ok(await sales('POST', `${url}/order`, { po_no: 'P', po_date: T, lines: po.lines }), 201).id, L = (await import('../src/db.js')).all('SELECT * FROM order_lines WHERE order_id=? ORDER BY line_no', oid);
  assert.deepEqual(L.map((l) => [l.description, l.qty, l.weight, l.coating, l.rate]), [[TEE, 25, q.lines[0].weight, 'Bitumen', 1], [D[1], 10, 99, 'Epoxy', q.lines[1].unit], [D[2], 3, q.lines[2].weight, 'Bitumen', 1050.5]]);
  assert.ok(ok(await admin('GET', '/activity?kind=sales')).rows.some((x) => x.action === 'Received customer PO (items: 1 added, 2 removed, 2 changed)')); assert.equal((await sales('GET', `${url}/po-sheet.xlsx`)).s, 409);
});

const raise = async (qtys, so) => { // a raised order of one item per quantity
  const id = ok(await sales('POST', '/enquiries', { customer: so, received: T, market: 'EXPORT', lines: qtys.map((qty) => ({ description: TEE, qty })) }), 201).id, q = ok(await sales('GET', `/enquiries/${id}`)).quotation;
  ok(await pricing('POST', `/quotations/${q.id}/approve`)); const o = ok(await sales('POST', `/quotations/${q.id}/order`, { po_no: so, po_date: T }), 201).id; ok(await sales('PATCH', `/orders/${o}`, { so_no: so })); ok(await sales('POST', `/orders/${o}/raise`));
  return ok(await plant('GET', `/orders/${o}`)).lines.map((l) => l.id);
};
const enter = (line_id, ...e) => plant('POST', '/events', { date: T, entries: e.map(([type, qty]) => ({ line_id, type, qty })) });
const at = (id) => { const s = get('SELECT * FROM line_status WHERE id=?', id); return [s.to_cast, s.process, s.awaiting, s.rework, s.ready]; };
const idle = () => { const s = get("SELECT s.* FROM line_status s JOIN orders o ON o.id=s.order_id WHERE o.order_no='IDLE-EXTRA' AND s.description=?", TEE); return s ? [s.process, s.awaiting] : null; };
test('extra castings go to idle stock and only the needed ones reach inspection', async () => {
  const [a, b] = await raise([8, 5], '2000011111');
  const c = ok(await enter(a, ['cast', 10]), 201); assert.equal(c.extra, 2); assert.deepEqual([at(a), idle()], [[0, 8, 0, 0, 0], [2, 0]]);
  assert.equal((await enter(a, ['finish', 10])).s, 409, 'only 8 stay on the order'); ok(await enter(a, ['finish', 8]), 201); assert.deepEqual(at(a), [0, 0, 8, 0, 0]);
  // an order that needs them takes the idle castings; nothing is counted twice
  assert.equal((await plant('POST', '/idle/transfer', { from_id: a, to_id: b, qty: 1, date: T, stage: 'process' })).s, 400);
  const I = ok(await plant('GET', '/idle')).find((l) => l.description === TEE); assert.equal(I.needed_by, 1); assert.ok(ok(await plant('GET', `/idle/${I.id}/matches`)).some((m) => m.id === b && m.to_cast === 5));
  assert.equal((await plant('POST', '/idle/transfer', { from_id: I.id, to_id: b, qty: 3, date: T, stage: 'process' })).s, 409); ok(await plant('POST', '/idle/transfer', { from_id: I.id, to_id: b, qty: 2, date: T, stage: 'process' }), 201); assert.deepEqual([at(b), idle()], [[3, 2, 0, 0, 0], [0, 0]]);
  // the pieces are used, so the casting entry can no longer be cancelled
  assert.equal((await plant('POST', `/events/${c.ids[0]}/cancel`)).s, 409); assert.deepEqual([at(a), at(b)], [[0, 0, 8, 0, 0], [3, 2, 0, 0, 0]]);
  // cast 4 where 3 are needed, then finish the extra one inside idle stock and use it: the casting it replaces goes idle
  assert.equal(ok(await enter(b, ['cast', 4]), 201).extra, 1); ok(await enter(I.id, ['finish', 1]), 201); assert.deepEqual(idle(), [0, 1]);
  ok(await plant('POST', '/idle/transfer', { from_id: I.id, to_id: b, qty: 1, date: T }), 201); assert.deepEqual([at(b), idle()], [[0, 4, 1, 0, 0], [1, 0]]);
});
test('extra pieces come back when the order becomes short, and cancelling restores everything', async () => {
  const start = idle(), [a, n, z] = await raise([8, 6, 5], '2000022222'), rel = () => idle().map((x, i) => x - start[i]);
  ok(await enter(a, ['cast', 10]), 201); assert.deepEqual(rel(), [2, 0]); assert.equal(ok(await enter(a, ['reject', 1]), 201).extra, -1); assert.deepEqual([at(a), rel()], [[0, 8, 0, 0, 0], [1, 0]]);
  const more = ok(await enter(a, ['reject', 3]), 201); assert.equal(more.extra, -1); assert.deepEqual([at(a), rel()], [[2, 6, 0, 0, 0], [0, 0]]);
  ok(await plant('POST', `/events/${more.ids[0]}/cancel`)); assert.deepEqual([at(a), rel()], [[0, 8, 0, 0, 0], [1, 0]]);
  // cast and reject in one save count together; a mistyped casting is undone completely
  assert.equal(ok(await enter(n, ['cast', 8], ['reject', 2]), 201).extra, 0); const typo = ok(await enter(z, ['cast', 500]), 201); assert.equal(typo.extra, 495);
  const auto = ok(await plant('GET', `/lines/${z}/events`)).find((e) => e.auto); assert.equal(auto.type, 'proc_out'); assert.equal((await plant('POST', `/events/${auto.id}/cancel`)).s, 400);
  ok(await plant('POST', `/events/${typo.ids[0]}/cancel`)); assert.deepEqual([at(z), rel()], [[5, 0, 0, 0, 0], [1, 0]]);
  // finished in the same save: the extra ones are idle as finished pieces, not sent to inspection
  ok(await enter(z, ['cast', 7], ['finish', 7]), 201); assert.deepEqual([at(z), rel()], [[0, 0, 5, 0, 0], [1, 2]]);
  assert.equal(ok(await inspection('POST', '/events', { date: T, entries: [{ line_id: z, type: 'accept', qty: 4 }, { line_id: z, type: 'insp_reject', qty: 1 }] }), 201).extra, 0); ok(await enter(z, ['rework_scrap', 1]), 201); assert.deepEqual([at(z), rel()], [[0, 0, 1, 0, 4], [1, 1]], 'a scrapped piece is replaced by a finished extra one');
  // the customer needs fewer: what is not needed goes idle
  assert.equal(ok(await enter(n, ['short_close', 2]), 201).extra, 2); assert.deepEqual([at(n), rel()], [[0, 4, 0, 0, 0], [3, 1]]);
});
test('plant sheet says how many pieces are extra', async () => {
  const start = idle(), [a] = await raise([3], '2000033333'), wb = new ExcelJS.Workbook(); await wb.xlsx.load(ok(await plant('GET', '/plant-sheet.xlsx'))); wb.worksheets[0].eachRow((r) => { if (r.getCell(1).value === a) r.getCell(11).value = 9; }); const buf = Buffer.from(await wb.xlsx.writeBuffer());
  const send = (c) => { const f = new FormData(); f.set('date', T); f.set('commit', c); f.set('file', new Blob([buf]), 's.xlsx'); return plant('POST', '/plant-sheet', f); };
  const look = ok(await send('0')); assert.deepEqual([look.errors, look.extra, look.saved], [[], 6, false]); assert.deepEqual([at(a), idle()], [[3, 0, 0, 0, 0], start]); assert.equal(ok(await send('1')).saved, true); assert.deepEqual([at(a), idle()], [[0, 3, 0, 0, 0], [start[0] + 6, start[1]]]);
});
test('any mix of entries and cancellations leaves no extra piece on an order and loses none', async () => {
  const lines = await raise([6, 9, 4], '2000044444'); let seed = 7; const rnd = (n) => (seed = (seed * 1103515245 + 12345) % 2147483648) % n, done = [], base = idle().reduce((x, y) => x + y);
  for (let i = 0; i < 400; i++) {
    const id = lines[rnd(3)];
    if (rnd(4) === 0 && done.length) await plant('POST', `/events/${done[rnd(done.length)]}/cancel`); else { const r = await enter(id, [['cast', 'reject', 'finish', 'finish', 'cast'][rnd(5)], 1 + rnd(9)]); if (r.s === 201) done.push(...r.d.ids); }
    let held = 0; for (const l of lines) { const s = get('SELECT * FROM line_status WHERE id=?', l); assert.ok([s.process, s.awaiting].every((x) => x >= 0)); assert.ok(s.process + s.awaiting <= s.qty, `line ${l} holds ${s.process + s.awaiting} of ${s.qty}`); held += s.process + s.awaiting; }
    const made = get(`SELECT SUM(CASE type WHEN 'cast' THEN qty WHEN 'reject' THEN -qty ELSE 0 END) n FROM events WHERE voided=0 AND line_id IN (${lines})`).n ?? 0; assert.equal(held + idle().reduce((x, y) => x + y) - base, made, 'cast = on orders + idle');
  }
});
test('an older entry table is upgraded without losing entries', async () => {
  const { DatabaseSync } = await import('node:sqlite'), { spawnSync } = await import('node:child_process'), file = `${process.env.DATA_DIR}/old-events.db`, go = () => { const p = spawnSync(process.execPath, ['--input-type=module', '-e', `await import(${JSON.stringify(new URL('../src/db.js', import.meta.url).href)})`], { env: { ...process.env, DB_FILE: file }, encoding: 'utf8' }); assert.equal(p.status, 0, p.stderr); };
  go(); let d = new DatabaseSync(file); const sql = d.prepare("SELECT sql FROM sqlite_master WHERE name='events'").get().sql.replace(",'proc_in','proc_out'", '').replace(/,\s*auto INTEGER NOT NULL DEFAULT 0/, '');
  d.exec(`DROP VIEW line_status; DROP TABLE line_totals; DROP TABLE events; ${sql}; INSERT INTO orders(id,order_no,customer,status) VALUES(1,'O','C','raised'); INSERT INTO order_lines(id,order_id,description,qty) VALUES(1,1,'X',5); INSERT INTO events(id,line_id,date,type,qty) VALUES(3,1,'2026-01-01','cast',4)`); d.close(); go(); go();
  d = new DatabaseSync(file); assert.deepEqual({ ...d.prepare('SELECT id,type,qty,auto FROM events').get() }, { id: 3, type: 'cast', qty: 4, auto: 0 }); assert.equal(d.prepare('SELECT process FROM line_status').get().process, 4); d.exec("INSERT INTO events(line_id,date,type,qty) VALUES(1,'2026-01-01','proc_out',1)"); assert.equal(d.prepare('SELECT process FROM line_status').get().process, 3); d.close();
});

test('the plant ticks an order as live and it is listed first everywhere it works', async () => {
  const [a] = await raise([4], '2000055555'), [b] = await raise([4], '2000066666'), of = (l) => get('SELECT order_id FROM order_lines WHERE id=?', l).order_id, A = of(a), B = of(b), first = async () => ok(await plant('GET', '/orders'))[0].id;
  const tick = (who, id, live) => who('PUT', `/orders/${id}/live`, { live });
  for (const who of [sales, pricing, inspection]) assert.equal((await tick(who, A, true)).s, 403); assert.equal((await tick(plant, A, 'yes')).s, 400); assert.equal((await tick(plant, get("SELECT id FROM orders WHERE order_no='IDLE-EXTRA'").id, true)).s, 409);
  run("UPDATE orders SET delivery_date='2020-01-01' WHERE id=?", B); ok(await tick(plant, A, true)); ok(await tick(plant, A, true)); assert.equal(get("SELECT COUNT(*) n FROM audit WHERE action='Marked order live' AND entity_id=?", A).n, 1);
  assert.equal(await first(), A); assert.deepEqual(ok(await plant('GET', '/orders?live=1')).map((o) => [o.id, o.live]), [[A, 1]]); assert.equal(ok(await plant('GET', '/lines?stage=open')).rows[0].id, a, 'before an earlier delivery date');
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(ok(await plant('GET', '/plant-sheet.xlsx'))); assert.equal(wb.worksheets[0].getCell('A2').value, a);
  // inspection keeps its own order of work
  ok(await enter(a, ['cast', 4], ['finish', 4]), 201); ok(await enter(b, ['cast', 4], ['finish', 4]), 201); assert.equal(ok(await inspection('GET', '/lines?stage=awaiting')).rows[0].id, b);
  // complete: no longer live; dispatch cancelled: live again; unticked: gone
  ok(await inspection('POST', '/events', { date: T, entries: [{ line_id: a, type: 'accept', qty: 4 }] }), 201); assert.equal(ok(await plant('GET', '/orders?ready=1'))[0].id, A);
  const d = ok(await plant('POST', '/dispatches', { order_id: A, date: T, vehicle: 'X', lines: [{ line_id: a, qty: 4 }] }), 201).id; assert.equal(ok(await plant('GET', '/orders?live=1')).length, 0);
  ok(await plant('POST', `/dispatches/${d}/cancel`)); assert.equal(ok(await plant('GET', '/orders?live=1')).length, 1); ok(await tick(admin, A, false)); assert.equal(ok(await plant('GET', '/orders?live=1')).length, 0);
});

test('the plant ticks one item as live and it stays first until it is unticked', async () => {
  const [a, b, c] = await raise([4, 5, 6], '2000077777'), [z] = await raise([3], '2000088888'), O = get('SELECT order_id FROM order_lines WHERE id=?', a).order_id, Z = get('SELECT order_id FROM order_lines WHERE id=?', z).order_id;
  const tick = (who, id, live) => who('PUT', `/lines/${id}/live`, { live }), inOrder = async (who = plant) => ok(await who('GET', `/orders/${O}`)).lines.map((l) => l.id), top = async (n) => ok(await plant('GET', '/lines?stage=open')).rows.slice(0, n).map((l) => l.id);
  for (const who of [sales, pricing, inspection]) assert.equal((await tick(who, c, true)).s, 403); assert.equal((await tick(plant, c, 1)).s, 400); assert.equal((await tick(plant, 999999, true)).s, 404);
  assert.equal((await tick(plant, get("SELECT l.id FROM order_lines l JOIN orders o ON o.id=l.order_id WHERE o.kind='idle' LIMIT 1").id, true)).s, 404);
  ok(await plant('PUT', `/orders/${Z}/live`, { live: true })); ok(await tick(plant, c, true)); assert.deepEqual(await inOrder(), [c, a, b]); assert.deepEqual(await inOrder(sales), [c, a, b]); assert.deepEqual(await top(2), [c, z], 'a live item comes before a live order');
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(ok(await plant('GET', '/plant-sheet.xlsx'))); assert.equal(wb.worksheets[0].getCell('A2').value, c);
  // still pinned after entries and even when nothing is left of it
  ok(await enter(c, ['cast', 6], ['finish', 6]), 201); ok(await enter(c, ['short_close', 6]), 201); assert.deepEqual(await inOrder(), [c, a, b]);
  ok(await tick(admin, c, false)); assert.deepEqual(await inOrder(), [a, b, c]); ok(await plant('PUT', `/orders/${Z}/live`, { live: false }));
});

test('dispatch sheet: template, matching, and what is wrong with a row', async () => {
  const id = ok(await sales('POST', '/enquiries', { customer: 'Sheet Buyer', received: T, market: 'EXPORT', lines: fixture.slice(0, 4).map(([description]) => ({ description, qty: 10, weight: 50 })) }), 201).id, quote = ok(await sales('GET', `/enquiries/${id}`)).quotation;
  ok(await pricing('POST', `/quotations/${quote.id}/approve`)); const O = ok(await sales('POST', `/quotations/${quote.id}/order`, { po_no: 'SB', po_date: T }), 201).id;
  assert.equal((await plant('GET', `/orders/${O}/ready`)).s, 409, 'not raised yet'); ok(await sales('PATCH', `/orders/${O}`, { so_no: '2000098765' })); ok(await sales('POST', `/orders/${O}/raise`));
  assert.equal((await plant('GET', `/orders/${O}/dispatch-sheet.xlsx`)).s, 409, 'nothing ready');
  const [a, b, c, d] = ok(await plant('GET', `/orders/${O}`)).lines; for (const l of [a, b, c]) { ok(await enter(l.id, ['cast', 10], ['finish', 10]), 201); ok(await inspection('POST', '/events', { date: T, entries: [{ line_id: l.id, type: 'accept', qty: 6 }] }), 201); }
  for (const who of [sales, inspection]) assert.equal((await who('GET', `/orders/${O}/dispatch-sheet.xlsx`)).s, 403);
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(ok(await plant('GET', `/orders/${O}/dispatch-sheet.xlsx`))); const ws = wb.worksheets[0];
  assert.deepEqual([5, 6, 7, 8].map((r) => ws.getCell(`A${r}`).value), [a.id, b.id, c.id, null]); assert.equal(ws.getCell('I5').value, 6);
  const send = async (who = plant, order = O) => { const f = new FormData(); f.set('file', new Blob([Buffer.from(await wb.xlsx.writeBuffer())]), 'd.xlsx'); return who('POST', `/orders/${order}/dispatch-sheet`, f); };
  assert.equal((await send()).s, 400, 'nothing filled in'); ws.getCell('J6').value = 4; assert.deepEqual(ok(await send()), { lines: [{ line_id: b.id, qty: 4 }], problems: [] }); assert.equal((await send(sales)).s, 403);
  // more than is ready, not ready yet, matched by name, unknown, twice, wrong Line ID
  ws.getCell('J5').value = 9; const add = (r, id, name, qty) => { ws.getCell(`A${r}`).value = id; ws.getCell(`E${r}`).value = name; ws.getCell(`J${r}`).value = qty; };
  add(8, null, d.description, 1); add(9, null, ` ${c.description.toLowerCase()} `, 2); add(10, null, 'SOMETHING ELSE 80', 1); add(11, b.id, b.description, 1); add(12, a.id, b.description, 1); add(13, null, a.description, 1.5);
  const r = ok(await send()); assert.deepEqual(r.lines, [{ line_id: a.id, qty: 6 }, { line_id: b.id, qty: 4 }, { line_id: c.id, qty: 2 }]);
  assert.deepEqual(r.problems.map((p) => p.split(':')[0]), ['Row 5', 'Row 8', 'Row 10', 'Row 11', 'Row 12', 'Row 13']); assert.match(r.problems[0], /9 asked, only 6 can go now/); assert.match(r.problems[1], /no accepted pieces yet/);
  // the import saves nothing; the dispatch does, and the rest stays ready
  assert.equal(ok(await plant('GET', `/orders/${O}/ready`)).length, 3); ok(await plant('POST', '/dispatches', { order_id: O, date: T, vehicle: 'X1', lines: [{ line_id: b.id, qty: 6 }] }), 201);
  assert.deepEqual(ok(await plant('GET', `/orders/${O}/ready`)).map((l) => [l.id, l.can]), [[a.id, 6], [c.id, 6]]);
});

test('administrator can see and set passwords, nobody else can', async () => {
  const list = ok(await admin('GET', '/users')), u = list.find((x) => x.username === 'sales'); assert.equal(u.viewable, false, 'set before copies were kept'); assert.ok(list.every((x) => !('pass' in x) && !('sealed' in x)));
  assert.equal((await admin('POST', `/users/${u.id}/password`)).s, 409);
  ok(await admin('PATCH', `/users/${u.id}`, { password: 'brand-new-one' })); assert.equal((await sales('GET', '/me')).s, 401, 'old session ends');
  assert.equal(ok(await admin('POST', `/users/${u.id}/password`)).password, 'brand-new-one');
  assert.ok(!JSON.stringify(get('SELECT * FROM users WHERE id=?', u.id)).includes('brand-new-one'), 'never stored readable');
  for (const x of [pricing, plant, inspection]) { assert.equal((await x('POST', `/users/${u.id}/password`)).s, 403); assert.equal((await x('PATCH', `/users/${u.id}`, { password: 'another-one' })).s, 403); assert.equal((await x('GET', '/users')).s, 403); }
  const p = list.find((x) => x.username === 'pricing'); ok(await pricing('POST', '/me/password', { current: 'test-password', password: 'my-own-choice' })); assert.equal(ok(await admin('POST', `/users/${p.id}/password`)).password, 'my-own-choice');
  assert.ok(ok(await admin('GET', '/activity?kind=setup')).rows.some((x) => x.action === 'Viewed the password of sales'));
});
