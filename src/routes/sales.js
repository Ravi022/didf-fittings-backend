import { Router } from 'express';
import multer from 'multer';
import { all, get, run, insertRows, tx, bad, HttpError, audit, nextNo, finYear, isDate, today } from '../db.js';
import { allow } from '../auth.js';
import { addLines, defaultParams, itemNumber, latest, modern, priceQuotation, priceQuotations, quoteNo, summaries } from '../quote.js';
import { loadPoMasters, resolvePo } from '../po.js';
import { readBoq, readPo, readText } from '../excel/read.js';
import { buffer, costBook, enquiryTemplate, poSheet, quotationBook, simple, terms } from '../excel/write.js';

export const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 40e6, files: 1 } });
export const sendBook = async (res, wb, name) => {
  const safe = name.replace(/[^\w .()-]+/g, '-');
  res.set({ 'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'Content-Disposition': `attachment; filename="${safe}.xlsx"` }).send(await buffer(wb));
};
const r = Router();
const office = allow('sales', 'pricing');
r.use(['/enquiries', '/quotations'], office);

const FIELDS = ['received', 'customer', 'place', 'contact', 'email', 'project', 'sales_person', 'sales_email'];
const enquiry = async (id) => await get('SELECT * FROM enquiries WHERE id=?', id) ?? (() => { throw new HttpError(404, 'Enquiry not found'); })();
const quotation = async (id) => await get('SELECT * FROM quotations WHERE id=?', id) ?? (() => { throw new HttpError(404, 'Quotation not found'); })();
const draft = async (id) => { const q = await quotation(id); if (q.status !== 'draft') throw new HttpError(409, 'This quotation is approved. Make a revision to change it.'); return q; };
const view = async (e, q) => { const priced = await priceQuotation(q); return { ...q, params: undefined, snapshot: undefined, quote_no: quoteNo(e, q), ...priced, terms: terms(priced) }; };
const text = (v) => { const s = String(v ?? '').trim(); return s ? s.slice(0, 300) : null; };

r.get('/enquiries', async (_q, res) => {
  const rows = await all(`SELECT e.*, q.id quotation_id, q.rev, q.status, o.order_no, o.id order_id, q.params, q.snapshot FROM enquiries e
    JOIN quotations q ON q.enquiry_id=e.id AND q.rev=(SELECT MAX(rev) FROM quotations WHERE enquiry_id=e.id) LEFT JOIN orders o ON o.enquiry_id=e.id ORDER BY e.received DESC, e.id DESC`);
  const sums = await summaries(rows.map((e) => ({ id: e.quotation_id, params: e.params, snapshot: e.snapshot })));
  res.json(rows.map(({ params, snapshot, ...e }) => ({ ...e, ...sums.get(e.quotation_id) })));
});
r.get('/enquiries/register.xlsx', async (_q, res) => {
  const found = await all('SELECT e.*, q.id qid, q.status, q.params, q.snapshot FROM enquiries e JOIN quotations q ON q.enquiry_id=e.id AND q.rev=(SELECT MAX(rev) FROM quotations WHERE enquiry_id=e.id) ORDER BY e.id');
  const priced = await priceQuotations(found.map((e) => ({ id: e.qid, params: e.params, snapshot: e.snapshot })));
  const rows = found.flatMap((e, i) => priced[i].lines.map((l) => ({ ...l, e, q: e })));
  await sendBook(res, simple('Enquiry register', [
    { h: 'Enquiry No', w: 16, v: (l) => l.e.enq_no }, { h: 'Date', v: (l) => l.e.received }, { h: 'Customer', w: 30, v: (l) => l.e.customer }, { h: 'Place', w: 20, v: (l) => l.e.place }, { h: 'Project', w: 26, v: (l) => l.e.project }, { h: 'Sales person', w: 18, v: (l) => l.e.sales_person },
    { h: 'BOQ No', v: (l) => l.boq_no }, { h: 'Item', w: 44, v: (l) => l.description }, { h: 'Quantity', v: (l) => l.qty }, { h: 'Weight/Pc kg', v: (l) => l.weight }, { h: 'Total weight kg', v: (l) => l.weight ? l.weight * l.qty : null }, { h: 'Unit rate', v: (l) => l.unit }, { h: 'Amount', v: (l) => l.amount }, { h: 'Quotation status', v: (l) => l.q.status }], rows), `Enquiry register ${today()}`);
});
r.get('/enquiries/template.xlsx', async (_q, res) => sendBook(res, enquiryTemplate(), 'Enquiry template'));
r.post('/enquiries/read-items', upload.single('file'), async (req, res) => {
  res.json(req.file ? await readBoq(req.file.buffer) : readText(req.body.text ?? ''));
});
r.post('/enquiries', async (req, res) => {
  const b = req.body, market = b.market === 'DOMESTIC' ? 'DOMESTIC' : 'EXPORT';
  if (!text(b.customer)) throw bad('Enter the customer name');
  if (!isDate(b.received)) throw bad('Choose the enquiry date');
  if (!Array.isArray(b.lines) || !b.lines.length) throw bad('Add at least one item');
  const id = await tx(async () => {
    const prefix = `${market === 'EXPORT' ? 'EXP' : 'DOM'}-${finYear(b.received)}`;
    const id = Number((await run(`INSERT INTO enquiries(enq_no,market,created_by,${FIELDS.join(',')}) VALUES(?,?,?,${FIELDS.map(() => '?').join(',')})`, `${prefix}-${String(await nextNo(prefix)).padStart(3, '0')}`, market, req.user.id, ...FIELDS.map((f) => text(b[f])))).lastInsertRowid);
    const params = await defaultParams(market); if (text(b.port)) params.port = text(b.port); if (text(b.incoterm)) params.incoterm = text(b.incoterm);
    const q = Number((await run('INSERT INTO quotations(enquiry_id,params,quote_date) VALUES(?,?,?)', id, JSON.stringify(params), today())).lastInsertRowid);
    await addLines(q, b.lines); await audit(req.user, 'Added enquiry', 'enquiry', id); return id;
  });
  res.status(201).json({ id });
});
/** Everything the enquiry screen shows. Changes answer with it too, so the screen does not have to ask again. */
const full = async (id) => {
  const e = await enquiry(id), q = await latest(e.id);
  return { enquiry: e, quotation: await view(e, q), revisions: await all('SELECT id,rev,status,quote_date FROM quotations WHERE enquiry_id=? ORDER BY rev DESC', e.id), order: await get('SELECT id,order_no,status FROM orders WHERE enquiry_id=?', e.id) ?? null };
};
r.get('/enquiries/:id', async (req, res) => res.json(await full(req.params.id)));
r.patch('/enquiries/:id', async (req, res) => {
  const e = await enquiry(req.params.id), keys = FIELDS.filter((f) => f in req.body);
  if ((await latest(e.id)).status !== 'draft') throw new HttpError(409, 'The quotation is approved. Make a revision to change these details.');
  if ('customer' in req.body && !text(req.body.customer)) throw bad('Enter the customer name');
  if ('received' in req.body && !isDate(req.body.received)) throw bad('Choose the enquiry date');
  if (keys.length) await run(`UPDATE enquiries SET ${keys.map((k) => k + '=?').join(',')} WHERE id=?`, ...keys.map((k) => text(req.body[k])), e.id);
  res.json(await full(e.id));
});

r.get('/quotations/:id', async (req, res) => { const q = await quotation(req.params.id), e = await enquiry(q.enquiry_id); res.json({ enquiry: e, quotation: await view(e, q) }); });
r.post('/quotations/:id/lines', async (req, res) => { const q = await draft(req.params.id); if (!Array.isArray(req.body.lines) || !req.body.lines.length) throw bad('Nothing to add'); await addLines(q.id, req.body.lines); res.status(201).json(await full(q.enquiry_id)); });

r.patch('/quotations/:id/lines/:line', async (req, res) => {
  const q = await draft(req.params.id), b = req.body;
  if (!(await get('SELECT 1 x FROM quote_lines WHERE id=? AND quotation_id=?', req.params.line, q.id))) throw new HttpError(404, 'Item not found');
  if (['target_nr', 'paint_mt', 'manual_rate'].some((k) => k in b)) allow('pricing')(req, res, () => {});
  const set = {};
  if ('qty' in b) { if (!(Number(b.qty) > 0) || !Number.isInteger(Number(b.qty))) throw bad('Quantity must be a whole number above 0'); set.qty = Number(b.qty); }
  if ('description' in b) { if (!text(b.description)) throw bad('Description cannot be empty'); set.description = text(b.description); }
  if ('boq_no' in b) set.boq_no = text(b.boq_no); if ('coating' in b) set.coating = text(b.coating);
  for (const k of ['weight', 'target_nr', 'paint_mt']) if (k in b) set[k] = itemNumber(k, b[k]);
  if ('manual_rate' in b) { const v = b.manual_rate === '' || b.manual_rate == null ? null : Number(b.manual_rate); if (v !== null && !(v > 0 && v < 1e8)) throw bad('Enter a number above 0'); set.manual_rate = v; }
  const k = Object.keys(set); if (k.length) await run(`UPDATE quote_lines SET ${k.map((x) => x + '=?').join(',')} WHERE id=?`, ...Object.values(set), req.params.line);
  res.json(await full(q.enquiry_id));
});
r.delete('/quotations/:id/lines/:line', async (req, res) => { const q = await draft(req.params.id); await run('DELETE FROM quote_lines WHERE id=? AND quotation_id=?', req.params.line, q.id); res.json(await full(q.enquiry_id)); });

const NUM = { fx: [0.0001, 1e5], fobMarkup: [0.1, 10], containerMt: [0.1, 100], packAllowancePct: [0, 100], gstPct: [0, 50], fittingNr: [1, 1e4], transportFitting: [0, 1e6], transportPipe: [0, 1e6], tpiPct: [0, 20], packingPerKg: [0, 100], paintPerMt: [0, 1e5], gasketFactor: [0, 10], boltsPct: [0, 50], commissionPct: [0, 30], creditDays: [0, 365], pipeFactor: [0.5, 5], fullLengthFactor: [0.5, 5], fullLengthFrom: [100, 1e5], flangeRate: [1, 1e4], baseCategoryCost: [0, 1e4] };
const BOOL = ['gasket', 'pipeGasket'], FREIGHT = ['freightAir', 'freightWater', 'freightRoad'], PICK = { mode: ['Air', 'Water', 'Road'], commissionBasis: ['Basic', 'FOR'], payment: ['Advance', 'LC', 'BG', 'Credit'], pipeClass: ['K9', 'K12'], process: ['EXPORT', 'DOMESTIC'], currency: ['USD', 'EUR', 'GBP', 'INR'] };
export function cleanParams(cur, b) {
  const p = { ...cur };
  for (const [k, v] of Object.entries(b)) {
    if (NUM[k]) { const n = Number(v); if (v === '' || !(n >= NUM[k][0] && n <= NUM[k][1])) throw bad(`Value for ${k} must be between ${NUM[k][0]} and ${NUM[k][1]}`); p[k] = n; }
    else if (BOOL.includes(k)) p[k] = !!v;
    else if (PICK[k]) { if (!PICK[k].includes(v)) throw bad(`${v} is not allowed for ${k}`); p[k] = v; }
    else if (FREIGHT.includes(k)) { const n = v === '' || v == null ? null : Number(v); if (n !== null && !(n >= 0 && n <= 1e7)) throw bad('Freight per container must be a number from 0'); p[k] = n; }
    else if (k === 'containers') { const n = v === '' || v == null ? null : Number(v); if (n !== null && !(Number.isInteger(n) && n > 0 && n < 1000)) throw bad('Containers must be a whole number'); p.containers = n; }
    else if (['incoterm', 'port', 'standard', 'coating'].includes(k)) p[k] = text(v) ?? '';
    else if (k === 'terms' && v && typeof v === 'object') p.terms = { ...p.terms, ...Object.fromEntries(Object.keys(p.terms ?? {}).filter((t) => t in v).map((t) => [t, String(v[t] ?? '').slice(0, 1000)])) };
  }
  if (p.currency === 'INR') p.fx = 1;
  return p;
}
r.patch('/quotations/:id', allow('pricing'), async (req, res) => {
  const q = await draft(req.params.id);
  if (req.body.quote_date !== undefined) { if (!isDate(req.body.quote_date)) throw bad('Choose the quotation date'); await run('UPDATE quotations SET quote_date=? WHERE id=?', req.body.quote_date, q.id); }
  if (req.body.params) await run('UPDATE quotations SET params=? WHERE id=?', JSON.stringify(cleanParams(modern(JSON.parse(q.params)), req.body.params)), q.id);
  res.json(await full(q.enquiry_id));
});
r.post('/quotations/:id/approve', allow('pricing'), async (req, res) => {
  const q = await draft(req.params.id), p = await priceQuotation(q);
  if (!p.lines.length) throw bad('The quotation has no items');
  if (p.problems) throw new HttpError(409, `${p.problems} item(s) still need attention before approval`);
  if (p.freight_missing) throw new HttpError(409, `Enter the freight per container by ${p.params.mode.toLowerCase()} before approval`);
  if (p.below && req.user.role !== 'admin') throw new HttpError(403, `${p.below} item(s) are below the price guideline or priced by hand. An administrator must approve this quotation.`);
  await run("UPDATE quotations SET status='approved',approved_by=?,snapshot=? WHERE id=?", req.user.name, JSON.stringify(p), q.id);
  await audit(req.user, 'Approved quotation', 'enquiry', q.enquiry_id); res.json(await full(q.enquiry_id));
});
r.post('/quotations/:id/sent', async (req, res) => { const q = await quotation(req.params.id); if (q.status !== 'approved') throw new HttpError(409, 'Only an approved quotation can be marked as sent'); await run("UPDATE quotations SET status='sent' WHERE id=?", q.id); await audit(req.user, 'Sent quotation', 'enquiry', q.enquiry_id); res.json(await full(q.enquiry_id)); });
r.post('/quotations/:id/lost', async (req, res) => { const q = await quotation(req.params.id); if (['ordered', 'lost', 'superseded'].includes(q.status)) throw new HttpError(409, 'This quotation is already closed'); await run("UPDATE quotations SET status='lost',lost_reason=? WHERE id=?", text(req.body.reason), q.id); await audit(req.user, 'Marked lost', 'enquiry', q.enquiry_id); res.json(await full(q.enquiry_id)); });
r.post('/quotations/:id/revise', async (req, res) => {
  const q = await quotation(req.params.id);
  if ((await latest(q.enquiry_id)).id !== q.id || !['approved', 'sent', 'lost'].includes(q.status)) throw new HttpError(409, 'This quotation cannot be revised');
  await tx(async () => {
    const id = Number((await run('INSERT INTO quotations(enquiry_id,rev,params,quote_date) VALUES(?,?,?,?)', q.enquiry_id, q.rev + 1, q.params, today())).lastInsertRowid);
    await run('INSERT INTO quote_lines(quotation_id,pos,boq_no,description,qty,coating,weight,target_nr,paint_mt,manual_rate) SELECT ?,pos,boq_no,description,qty,coating,weight,target_nr,paint_mt,manual_rate FROM quote_lines WHERE quotation_id=?', id, q.id);
    await run("UPDATE quotations SET status='superseded' WHERE id=?", q.id); await audit(req.user, 'Revised quotation', 'enquiry', q.enquiry_id);
  });
  res.json(await full(q.enquiry_id));
});
r.get('/quotations/:id/quotation.xlsx', async (req, res) => { const q = await quotation(req.params.id), e = await enquiry(q.enquiry_id); if (!q.snapshot) throw new HttpError(409, 'Approve the quotation before downloading it'); await sendBook(res, quotationBook(e, q, await priceQuotation(q), quoteNo(e, q)), `RML QTN-${e.enq_no}${q.rev ? `-R${q.rev}` : ''}-${e.customer}`); });
r.get('/quotations/:id/costsheet.xlsx', async (req, res) => { const q = await quotation(req.params.id), e = await enquiry(q.enquiry_id); await sendBook(res, costBook(e, await priceQuotation(q)), `Cost Sheet-${e.enq_no}${q.rev ? `-R${q.rev}` : ''}-${e.customer}`); });

const orderable = async (id) => { const q = await quotation(id); if (!['approved', 'sent'].includes(q.status)) throw new HttpError(409, 'Only an approved quotation can become an order'); return q; };
r.get('/quotations/:id/po-sheet.xlsx', async (req, res) => { const q = await orderable(req.params.id), e = await enquiry(q.enquiry_id); await sendBook(res, poSheet(e, quoteNo(e, q), await priceQuotation(q)), `PO sheet-${e.enq_no}${q.rev ? `-R${q.rev}` : ''}-${e.customer}`); });
/** Reads the edited sheet and answers with what changed. Nothing is saved until the order is created. */
r.post('/quotations/:id/po-sheet', upload.single('file'), async (req, res) => {
  const q = await orderable(req.params.id);
  if (!req.file) throw bad('Choose the PO sheet');
  const priced = await priceQuotation(q), input = await readPo(req.file.buffer);
  res.json(resolvePo(priced, input, await loadPoMasters(priced, input)));
});
/** Customer PO received: the quotation becomes an order waiting for its SAP sales order number. */
r.post('/quotations/:id/order', async (req, res) => {
  const q = await orderable(req.params.id), e = await enquiry(q.enquiry_id), b = req.body;
  if (!text(b.po_no)) throw bad('Enter the customer PO number');
  if (!isDate(b.po_date)) throw bad('Choose the PO date');
  if (b.delivery_date && !isDate(b.delivery_date)) throw bad('Delivery date is not valid');
  if (b.lines !== undefined && (!Array.isArray(b.lines) || b.lines.length > 5000)) throw bad('The PO items could not be read');
  // without a list the order is exactly what was quoted
  const p = await priceQuotation(q), input = b.lines ?? p.lines.map((l) => ({ id: l.id, qty: l.qty }));
  const po = resolvePo(p, input, await loadPoMasters(p, input)), lines = po.lines.filter((l) => l.qty > 0);
  if (po.errors.length) throw bad(po.errors[0]);
  if (!lines.length) throw bad('The order needs at least one item');
  const id = await tx(async () => {
    const fy = finYear(today()), no = `ORD-${fy}-${String(await nextNo(`ORD-${fy}`)).padStart(4, '0')}`;
    const id = Number((await run('INSERT INTO orders(order_no,enquiry_id,quotation_id,po_no,po_date,customer,country,project,market,incoterm,sales_person,inspection_agency,currency,delivery_date) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)', no, e.id, q.id, text(b.po_no), b.po_date, e.customer, e.place, e.project, e.market, `${p.params.incoterm} ${p.params.port}`, e.sales_person, text(b.inspection_agency), p.params.currency, b.delivery_date || null)).lastInsertRowid);
    await insertRows('order_lines(order_id,line_no,material_code,description,unit,coating,qty,weight,rate)', lines.map((l, i) => [id, i + 1, l.item_code, l.description, l.kind === 'pipe' ? 'PIPE' : 'FITTING', l.coating, l.qty, l.weight, l.rate]));
    await run("UPDATE quotations SET status='ordered' WHERE id=?", q.id); const diff = ['added', 'removed', 'changed'].filter((k) => po[k]).map((k) => `${po[k]} ${k}`).join(', ');
    await audit(req.user, `Received customer PO${diff ? ` (items: ${diff})` : ''}`, 'order', id); return id;
  });
  res.status(201).json({ id });
});
export default r;
