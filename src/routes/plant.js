import { Router } from 'express';
import crypto from 'node:crypto';
import { all, get, run, tx, bad, HttpError, audit, nextNo, finYear, isDate, today } from '../db.js';
import { allow } from '../auth.js';
import { addEvents, voidEvent, transferIdle, EVENT_LABEL, mayEnter, refusal, check, lineStatus } from '../ledger.js';
import { readPlantSheet, readDispatch } from '../excel/read.js';
import { readyLines, matchDispatch } from '../dispatch.js';
import { dispatchSheet, plantSheet, simple } from '../excel/write.js';
import { upload, sendBook } from './sales.js';

const r = Router(), plant = allow('plant'), floor = allow('plant', 'inspection');
const text = (v) => { const s = String(v ?? '').trim(); return s ? s.slice(0, 300) : null; };
const order = (id) => get('SELECT * FROM orders WHERE id=?', id) ?? (() => { throw new HttpError(404, 'Order not found'); })();
const hide = (req, rows) => { if (['plant', 'inspection'].includes(req.user.role)) for (const l of rows) delete l.rate; return rows; };
const LINE = `SELECT s.*, o.order_no, o.so_no, o.po_no, o.customer, o.inspection_agency, o.delivery_date, o.live_at FROM line_status s JOIN orders o ON o.id=s.order_id`;

const LIVE = "(o.live_at IS NOT NULL AND o.status='raised' AND SUM(MAX(0,s.balance))>0)"; // a finished order stops being live by itself
r.get('/orders', (req, res) => res.json(all(`SELECT ${LIVE} live, o.id,o.order_no,o.so_no,o.po_no,o.po_date,o.customer,o.country,o.status,o.sales_person,o.delivery_date,o.source, COUNT(s.id) lines,
  SUM(s.qty) qty, SUM(s.qty*s.weight)/1000 mt, SUM(s.dispatched) dispatched, SUM(MAX(0,s.balance)) balance, SUM(MAX(0,s.balance)*s.weight)/1000 balance_mt, SUM(s.to_cast) to_cast, SUM(s.process) process, SUM(s.awaiting) awaiting, SUM(s.rework) rework, SUM(s.ready) ready
  FROM orders o JOIN line_status s ON s.order_id=o.id WHERE o.kind='order' GROUP BY o.id ${req.query.ready ? "HAVING o.status='raised' AND SUM(s.ready)>0" : req.query.live ? `HAVING ${LIVE}` : ''} ORDER BY ${LIVE} DESC, o.status='raised', SUM(MAX(0,s.balance))=0, o.id DESC`)));

r.get('/orders/order-file.xlsx', async (req, res) => {
  const rows = hide(req, all(`${LINE} WHERE o.kind='order' ORDER BY o.id, s.line_no`));
  await sendBook(res, simple('Summary', [
    { h: 'Batch No', v: (l) => l.batch_no }, { h: 'Sales Order No', w: 14, v: (l) => l.so_no }, { h: 'Order No', w: 16, v: (l) => l.order_no }, { h: 'Line No', w: 8, v: (l) => l.line_no }, { h: 'Material Code', w: 18, v: (l) => l.material_code }, { h: 'Material Description', w: 44, v: (l) => l.description }, { h: 'Unit', v: (l) => l.unit },
    ...[['Total Order pcs', 'qty'], ['Total Dispatch', 'dispatched'], ['Short Closed', 'short_closed'], ['Balance Order', 'balance'], ['Balance To Cast', 'to_cast'], ['Process', 'process'], ['Awaiting Inspection', 'awaiting'], ['Re-process', 'rework'], ['Accepted Ready', 'ready']].map(([h, k]) => ({ h, v: (l) => l[k] })),
    { h: 'Wt./Pcs', v: (l) => l.weight }, { h: 'Balance MT', f: '#,##0.000', v: (l) => Math.max(0, l.balance) * l.weight / 1000 }, { h: 'Coating', v: (l) => l.coating }, { h: 'Customer Name', w: 30, v: (l) => l.customer }, { h: 'PO No.', w: 20, v: (l) => l.po_no }, { h: 'Inspection Agency', v: (l) => l.inspection_agency }], rows), `Order File ${today()}`);
});
r.get('/orders/:id', (req, res) => {
  const o = order(req.params.id);
  res.json({ order: o, lines: hide(req, all('SELECT * FROM line_status WHERE order_id=? ORDER BY item_live IS NULL,line_no,id', o.id)), dispatches: all('SELECT d.*, (SELECT SUM(qty) FROM events e WHERE e.dispatch_id=d.id) qty FROM dispatches d WHERE order_id=? ORDER BY id DESC', o.id) });
});
r.patch('/orders/:id', allow('sales', 'pricing'), (req, res) => {
  const o = order(req.params.id), b = req.body, set = {};
  for (const k of ['customer', 'so_no', 'po_no', 'inspection_agency']) if (k in b) set[k] = text(b[k]);
  if ('delivery_date' in b) { if (b.delivery_date && !isDate(b.delivery_date)) throw bad('Delivery date is not valid'); set.delivery_date = b.delivery_date || null; }
  if ('customer' in set && !set.customer) throw bad('Enter the customer name');
  if (set.so_no) { const d = get("SELECT order_no FROM orders WHERE so_no=? AND id<>? AND source='app'", set.so_no, o.id) ?? (o.source === 'app' ? get('SELECT order_no FROM orders WHERE so_no=? AND id<>?', set.so_no, o.id) : null); if (d) throw new HttpError(409, `SAP order ${set.so_no} is already used on ${d.order_no}`); }
  if ('so_no' in set && !set.so_no && o.source === 'app' && o.status === 'raised') throw bad('The SAP order number cannot be removed after the order is raised');
  const k = Object.keys(set); if (k.length) run(`UPDATE orders SET ${k.map((x) => x + '=?').join(',')} WHERE id=?`, ...Object.values(set), o.id);
  audit(req.user, 'Changed order details', 'order', o.id); res.json({ ok: true });
});
r.put('/orders/:id/live', plant, (req, res) => {
  const o = order(req.params.id), live = req.body.live;
  if (typeof live !== 'boolean') throw bad('Choose live or not live');
  if (live && (o.kind !== 'order' || o.status !== 'raised')) throw new HttpError(409, 'Only an order raised to the plant can be live');
  if (live !== !!o.live_at) { run('UPDATE orders SET live_at=? WHERE id=?', live ? new Date().toISOString() : null, o.id); audit(req.user, live ? 'Marked order live' : 'Removed live mark', 'order', o.id); }
  res.json({ ok: true });
});
r.put('/lines/:id/live', plant, (req, res) => {
  const l = lineStatus(req.params.id), live = req.body.live;
  if (!l || l.kind !== 'order') throw new HttpError(404, 'Item not found');
  if (typeof live !== 'boolean') throw bad('Choose live or not live');
  if (live && l.order_status !== 'raised') throw new HttpError(409, 'Only items of an order raised to the plant can be live');
  if (live !== !!l.item_live) { run('UPDATE order_lines SET item_live=? WHERE id=?', live ? new Date().toISOString() : null, l.id); audit(req.user, `${live ? 'Marked item live' : 'Removed live mark from item'}: ${l.description}`, 'order', l.order_id); }
  res.json({ ok: true });
});
r.post('/orders/:id/raise', allow('sales', 'pricing'), (req, res) => {
  const o = order(req.params.id);
  if (o.status === 'raised') throw new HttpError(409, 'Already raised to the plant');
  if (!o.so_no) throw bad('Enter the SAP sales order number first');
  run("UPDATE orders SET status='raised', raised_at=datetime('now') WHERE id=?", o.id); audit(req.user, 'Raised order to plant', 'order', o.id); res.json({ ok: true });
});
r.get('/orders/:id/sap.xlsx', allow('sales', 'pricing'), async (req, res) => {
  const o = order(req.params.id), rows = all('SELECT * FROM order_lines WHERE order_id=? ORDER BY line_no,id', o.id);
  await sendBook(res, simple('SAP order', [{ h: 'Line No', w: 8, v: (l) => l.line_no }, { h: 'Material Code', w: 18, v: (l) => l.material_code }, { h: 'Material Description', w: 44, v: (l) => l.description }, { h: 'Order Qty', v: (l) => l.qty }, { h: 'UOM', v: () => 'NOS' }, { h: 'Wt./Pcs', v: (l) => l.weight }, { h: `Rate/Pcs (${o.currency ?? ''})`, v: (l) => l.rate }, { h: 'Coating', v: (l) => l.coating }, { h: 'Customer', w: 30, v: () => o.customer }, { h: 'PO No.', w: 18, v: () => o.po_no }, { h: 'PO Date', v: () => o.po_date }, { h: 'IncoTerms', w: 18, v: () => o.incoterm }], rows), `SAP order ${o.order_no}`);
});

/** Lines for the shop-floor screens. stage: open | awaiting | rework | ready */
const STAGE = { open: '(s.balance>0 OR s.process>0)', awaiting: 's.awaiting>0', rework: 's.rework>0', ready: 's.ready>0' };
r.get('/lines', (req, res) => {
  const w = [`o.kind='order'`, `o.status='raised'`, STAGE[req.query.stage] ?? STAGE.open], a = [];
  for (const t of String(req.query.q ?? '').trim().split(/\s+/).filter(Boolean).slice(0, 8)) { w.push(`(s.description||' '||COALESCE(o.so_no,'')||' '||o.order_no||' '||o.customer||' '||COALESCE(s.batch_no,'')||' '||COALESCE(s.material_code,'')||' '||COALESCE(o.po_no,'')) LIKE ? ESCAPE '\\'`); a.push(`%${t.replace(/[\\%_]/g, '\\$&')}%`); }
  if (req.query.order) { w.push('o.id=?'); a.push(Number(req.query.order)); }
  const where = w.join(' AND '), page = Math.max(0, Number(req.query.page) || 0), size = 50;
  const t = get(`SELECT COUNT(*) n, SUM(s.awaiting) awaiting, SUM(s.rework) rework, SUM(s.ready) ready, SUM(s.process) process, SUM(s.to_cast) to_cast FROM line_status s JOIN orders o ON o.id=s.order_id WHERE ${where}`, ...a);
  res.json({ total: t, size, rows: hide(req, all(`${LINE} WHERE ${where} ORDER BY ${req.query.stage === 'awaiting' ? '' : 's.item_live IS NULL,o.live_at IS NULL,'} o.delivery_date IS NULL, o.delivery_date, o.id, s.line_no LIMIT ${size} OFFSET ?`, ...a, page * size)) });
});
r.get('/lines/:id/events', (req, res) => res.json(all('SELECT * FROM events WHERE line_id=? ORDER BY date DESC,id DESC', req.params.id)));

const ENTRY = ['cast', 'reject', 'finish', 'accept', 'insp_reject', 'rework_ok', 'rework_scrap', 'short_close'];
r.post('/events', floor, (req, res) => {
  const { date, entries } = req.body;
  if (!Array.isArray(entries) || !entries.length) throw bad('Enter a quantity');
  if (entries.some((e) => !ENTRY.includes(e.type))) throw bad('Unknown entry type');
  const no = entries.find((e) => !mayEnter(req.user, e.type)); if (no) throw new HttpError(403, refusal(no.type));
  const out = addEvents(entries, req.user, date);
  audit(req.user, entries.map((e) => `${EVENT_LABEL[e.type]} ${e.qty}`).join(', '), 'order', out.lines[0].order_id); res.status(201).json(out);
});
r.get('/events', (req, res) => {
  const d = isDate(req.query.date) ? req.query.date : today();
  res.json(all(`SELECT e.*, l.description, o.so_no, o.order_no, o.customer FROM events e JOIN order_lines l ON l.id=e.line_id JOIN orders o ON o.id=l.order_id WHERE e.date=? ORDER BY e.id DESC LIMIT 300`, d));
});
r.post('/events/:id/cancel', floor, (req, res) => { voidEvent(req.params.id, req.user); audit(req.user, 'Cancelled plant entry', 'event', Number(req.params.id)); res.json({ ok: true }); });

r.get('/plant-sheet.xlsx', floor, async (req, res) => {
  const f = Number(req.query.order) || 0, insp = req.user.role === 'inspection';
  await sendBook(res, plantSheet(all(`${LINE} WHERE o.kind='order' AND o.status='raised' AND ${insp ? 's.awaiting>0' : '(s.balance>0 OR s.process>0 OR s.awaiting>0 OR s.rework>0)'} ${f ? 'AND o.id=?' : ''} ORDER BY ${insp ? '' : 's.item_live IS NULL,o.live_at IS NULL,'} o.id,s.line_no`, ...(f ? [f] : [])), (type) => mayEnter(req.user, type)), `${insp ? 'Inspection' : 'Plant'} entry ${today()}`);
});
r.post('/plant-sheet', floor, upload.single('file'), async (req, res) => {
  if (!req.file) throw bad('Choose the filled plant sheet');
  const date = req.body.date, commit = req.body.commit === '1', sha = crypto.createHash('sha256').update(req.file.buffer).digest('hex');
  if (!isDate(date)) throw bad('Choose the production date');
  const prev = get('SELECT * FROM uploads WHERE sha=? AND date=?', sha, date);
  if (prev) throw new HttpError(409, `This same file was already uploaded for ${date} by ${prev.user}`);
  const { entries, errors } = await readPlantSheet(req.file.buffer);
  if (!entries.length && !errors.length) throw bad('No quantities are filled in on this sheet');
  for (const e of entries) if (!mayEnter(req.user, e.type)) errors.push(`Row ${e.row}: ${refusal(e.type)}`);
  const ROLLBACK = Symbol(), totals = {}; let extra = 0;
  for (const e of entries) totals[EVENT_LABEL[e.type]] = (totals[EVENT_LABEL[e.type]] ?? 0) + e.qty;
  try {
    tx(() => {
      const byRow = Map.groupBy(entries, (e) => e.row);
      const before = new Map(entries.map((e) => [e.line_id, lineStatus(e.line_id)]));
      for (const [row, es] of byRow) {
        run('SAVEPOINT row_');
        try { const n = addEvents(es, req.user, date).extra; for (const e of es) check(e.line_id, before.get(e.line_id)); run('RELEASE row_'); extra += n; }
        catch (e) { run('ROLLBACK TO row_'); run('RELEASE row_'); errors.push(`Row ${row}: ${e.message}`); }
      }
      if (!commit || errors.length) throw ROLLBACK;
      run('INSERT INTO uploads(sha,date,filename,rows,user) VALUES(?,?,?,?,?)', sha, date, req.file.originalname, byRow.size, req.user.name);
      audit(req.user, `Uploaded plant sheet (${byRow.size} rows)`, 'upload', null);
    });
  } catch (e) { if (e !== ROLLBACK) throw e; }
  res.json({ rows: new Set(entries.map((e) => e.row)).size, totals, errors, extra, saved: commit && !errors.length });
});

r.get('/dispatches', (_q, res) => res.json(all(`SELECT d.*, o.so_no,o.order_no,o.customer, SUM(e.qty) qty, SUM(e.qty*l.weight) kg FROM dispatches d JOIN orders o ON o.id=d.order_id JOIN events e ON e.dispatch_id=d.id JOIN order_lines l ON l.id=e.line_id GROUP BY d.id ORDER BY d.id DESC LIMIT 200`)));
const sendable = (id) => { const o = order(id); if (o.kind !== 'order' || o.status !== 'raised') throw new HttpError(409, 'This order is not raised to the plant yet'); return o; };
r.get('/orders/:id/ready', plant, (req, res) => res.json(readyLines(sendable(req.params.id).id)));
r.get('/orders/:id/dispatch-sheet.xlsx', plant, async (req, res) => {
  const o = sendable(req.params.id), lines = readyLines(o.id).filter((l) => l.can > 0);
  if (!lines.length) throw new HttpError(409, 'Nothing on this order is ready to dispatch');
  await sendBook(res, dispatchSheet(o, lines), `Dispatch ${o.so_no ?? o.order_no}`);
});
/** Finds the sheet's items on the order. Nothing is saved until the dispatch itself is saved. */
r.post('/orders/:id/dispatch-sheet', plant, upload.single('file'), async (req, res) => { const o = sendable(req.params.id); if (!req.file) throw bad('Choose the dispatch sheet'); res.json(matchDispatch(o.id, await readDispatch(req.file.buffer))); });
r.post('/dispatches', plant, (req, res) => {
  const b = req.body, o = order(b.order_id);
  if (!text(b.vehicle)) throw bad('Enter the vehicle number');
  if (!Array.isArray(b.lines) || !b.lines.length) throw bad('Choose at least one item to dispatch');
  if (!isDate(b.date)) throw bad('Choose the dispatch date');
  const id = tx(() => {
    if (b.lines.some((l) => get('SELECT order_id FROM order_lines WHERE id=?', l.line_id)?.order_id !== o.id)) throw bad('All items must belong to the same order');
    const fy = finYear(b.date), no = `DSP-${fy}-${String(nextNo(`DSP-${fy}`)).padStart(4, '0')}`;
    const id = Number(run('INSERT INTO dispatches(disp_no,order_id,date,vehicle,container,invoice_no,remarks,created_by) VALUES(?,?,?,?,?,?,?,?)', no, o.id, b.date, text(b.vehicle), text(b.container), text(b.invoice_no), text(b.remarks), req.user.name).lastInsertRowid);
    addEvents(b.lines.map((l) => ({ line_id: l.line_id, type: 'dispatch', qty: l.qty })), req.user, b.date, { dispatch_id: id });
    audit(req.user, `Dispatched ${no}`, 'order', o.id); return id;
  });
  res.status(201).json({ id });
});
r.post('/dispatches/:id/cancel', plant, (req, res) => {
  tx(() => {
    const d = get('SELECT * FROM dispatches WHERE id=? AND voided=0', req.params.id); if (!d) throw new HttpError(404, 'Dispatch not found or already cancelled');
    run('UPDATE dispatches SET voided=1 WHERE id=?', d.id); run('UPDATE events SET voided=1 WHERE dispatch_id=?', d.id); audit(req.user, `Cancelled ${d.disp_no}`, 'order', d.order_id);
  });
  res.json({ ok: true });
});
r.get('/dispatches/:id/packing-list.xlsx', async (req, res) => {
  const d = get('SELECT d.*,o.so_no,o.po_no,o.customer FROM dispatches d JOIN orders o ON o.id=d.order_id WHERE d.id=?', req.params.id); if (!d) throw new HttpError(404, 'Dispatch not found');
  const rows = all('SELECT l.*, e.qty dq FROM events e JOIN order_lines l ON l.id=e.line_id WHERE e.dispatch_id=? ORDER BY l.line_no', d.id);
  const wb = simple('Packing list', [{ h: 'Sl No', w: 7, v: (l, n) => l.total ? 'Total' : n + 1 }, { h: 'Material Code', w: 18, v: (l) => l.material_code }, { h: 'Material Description', w: 44, v: (l) => l.description }, { h: 'Batch No', w: 14, v: (l) => l.batch_no }, { h: 'Qty', w: 8, v: (l) => l.dq }, { h: 'Wt./Pc kg', v: (l) => l.weight }, { h: 'Total kg', f: '#,##0.00', v: (l) => l.kg ?? l.dq * l.weight }], [...rows, { total: 1, dq: rows.reduce((s, l) => s + l.dq, 0), kg: rows.reduce((s, l) => s + l.dq * l.weight, 0) }]);
  const ws = wb.worksheets[0]; ws.views = [];
  ws.spliceRows(1, 0, [`Packing list ${d.disp_no}${d.voided ? ' (CANCELLED)' : ''}`], [`Customer: ${d.customer}`], [`SAP order: ${d.so_no ?? ''}   PO: ${d.po_no ?? ''}`], [`Date: ${d.date}   Vehicle: ${d.vehicle ?? ''}   Container: ${d.container ?? ''}   Invoice: ${d.invoice_no ?? ''}`], []);
  ws.getCell('A1').font = { bold: true, size: 14 };
  await sendBook(res, wb, `Packing list ${d.disp_no}`);
});

// finished stock can replace castings an order still has in process; idle castings only help where something is still to be cast
const needed = (same) => `SELECT COUNT(*) FROM line_status n JOIN orders q ON q.id=n.order_id WHERE q.kind='order' AND q.status='raised' AND ${same} AND CASE WHEN s.awaiting>0 THEN n.balance-n.awaiting-n.ready-n.rework>0 ELSE n.to_cast>0 END`;
r.get('/idle', (req, res) => {
  const a = [], w = ["o.kind='idle'", '(s.awaiting>0 OR s.process>0)'];
  for (const t of String(req.query.q ?? '').trim().split(/\s+/).filter(Boolean).slice(0, 8)) { w.push(`(s.description||' '||COALESCE(s.material_code,'')||' '||COALESCE(s.coating,'')) LIKE ? ESCAPE '\\'`); a.push(`%${t.replace(/[\\%_]/g, '\\$&')}%`); }
  res.json(hide(req, all(`SELECT s.id,s.description,s.material_code,s.batch_no,s.coating,s.weight,s.awaiting,s.process, CASE WHEN s.material_code IS NULL THEN (${needed('n.description=s.description')}) ELSE (${needed('n.material_code=s.material_code')}) END needed_by FROM line_status s JOIN orders o ON o.id=s.order_id WHERE ${w.join(' AND ')} ORDER BY needed_by=0, s.awaiting*s.weight DESC LIMIT 600`, ...a)));
});
r.get('/idle/:id/matches', (req, res) => { const s = lineStatus(req.params.id); if (!s) throw new HttpError(404, 'Not found'); res.json(all(`${LINE} WHERE o.kind='order' AND o.status='raised' AND ${s.material_code ? 's.material_code' : 's.description'}=? AND s.balance-s.awaiting-s.ready-s.rework>0 ORDER BY o.delivery_date IS NULL,o.delivery_date,o.id LIMIT 50`, s.material_code ?? s.description).map((l) => { delete l.rate; return { ...l, need: l.balance - l.awaiting - l.ready - l.rework }; })); });
r.post('/idle/transfer', plant, (req, res) => { if (!isDate(req.body.date) || !(Number(req.body.qty) > 0)) throw bad('Enter a quantity and a date'); transferIdle(req.body, req.user); audit(req.user, `Used ${req.body.qty} pcs of idle stock`, 'line', Number(req.body.to_id)); res.status(201).json({ ok: true }); });
export default r;
