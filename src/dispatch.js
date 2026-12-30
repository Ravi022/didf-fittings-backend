// Matches a filled dispatch sheet with one order. Nothing is saved here: the answer only fills in the dispatch form.
import { all } from './db.js';
import { clean } from './parse.js';

/** Pieces that can leave now: accepted at inspection and still owed to the customer. */
const canGo = (l) => Math.max(0, Math.min(l.ready, l.balance));
export const readyLines = async (orderId) => (await all('SELECT id,line_no,description,batch_no,material_code,coating,weight,balance,ready,item_live FROM line_status WHERE order_id=? AND ready>0 ORDER BY item_live IS NULL,line_no,id', orderId)).map((l) => ({ ...l, can: canGo(l) }));

/** input: [{row, id, batch, code, description, qty}] */
export async function matchDispatch(orderId, input) {
  const lines = await all('SELECT id,line_no,description,batch_no,material_code,balance,ready FROM line_status WHERE order_id=?', orderId), byId = new Map(lines.map((l) => [l.id, l]));
  const out = new Map(), problems = [], has = (v) => v != null && v !== '', same = (a, b) => String(a ?? '').trim().toLowerCase() === String(b ?? '').trim().toLowerCase();
  for (const x of input) {
    if (has(x.id) && !has(x.qty)) continue; // a row of the template that was left empty: not in this dispatch
    const name = x.description ?? x.code ?? x.batch ?? `Line ID ${x.id}`, note = (m) => { problems.push(`Row ${x.row}: ${name}: ${m}`); };
    if (!has(x.qty)) { note('the dispatch qty is empty'); continue; }
    const qty = typeof x.qty === 'string' ? Number(x.qty.replace(/,/g, '')) : Number(x.qty);
    if (qty === 0) continue;
    if (!(qty > 0) || !Number.isInteger(qty)) { note(`the dispatch qty "${x.qty}" is not a whole number`); continue; }
    let l;
    if (has(x.id)) {
      l = byId.get(Number(x.id));
      if (!l) { note('is not in this order'); continue; }
      if (has(x.description) && clean(String(x.description)) !== clean(l.description)) { note(`Line ID ${x.id} belongs to ${l.description}. Clear the Line ID to match by name`); continue; }
    } else {
      let m = has(x.batch) ? lines.filter((c) => same(c.batch_no, x.batch)) : has(x.code) ? lines.filter((c) => same(c.material_code, x.code)) : lines.filter((c) => clean(c.description) === clean(String(x.description ?? '')));
      if (m.length > 1 && has(x.description)) { const d = m.filter((c) => clean(c.description) === clean(String(x.description))); if (d.length) m = d; }
      if (m.length > 1) { const r = m.filter((c) => canGo(c) > 0); if (r.length) m = r; }
      if (!m.length) { note('is not in this order'); continue; }
      if (m.length > 1) { note(`is on ${m.length} lines of this order. Enter the Line ID from the template`); continue; }
      l = m[0];
    }
    if (out.has(l.id)) { note('is listed more than once. Only the first row was used'); continue; }
    const can = canGo(l);
    if (!can) { note(l.balance <= 0 ? 'nothing is left to dispatch' : 'has no accepted pieces yet'); continue; }
    if (qty > can) note(`${qty} asked, only ${can} can go now. ${can} filled in`);
    out.set(l.id, { line_id: l.id, qty: Math.min(qty, can) });
  }
  return { lines: [...out.values()], problems };
}
