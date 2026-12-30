import { all, get, run, tx, bad, HttpError, isDate, today, NOW } from './db.js';

// Every piece on an order line sits in one bucket. Entries move pieces between buckets; none may go below zero.
//   cast -> process -> finish -> awaiting inspection -> accepted (ready) -> dispatched
//                                              \-> rejected (re-process) -> back to awaiting inspection, or scrap
// An order line never holds more pieces than its customer still needs: settle() moves the extra ones to idle stock.
export const EVENT_LABEL = {
  cast: 'Casting', reject: 'Casting rejection', finish: 'Finish', accept: 'Inspection accepted', insp_reject: 'Inspection rejected', rework_ok: 'Re-process OK',
  rework_scrap: 'Re-process scrap', dispatch: 'Dispatch', short_close: 'Short close', xfer_in: 'Idle stock in', xfer_out: 'Idle stock out',
  proc_in: 'Castings in', proc_out: 'Castings out'
};
// Who records what. Production cannot pass its own work: only inspection (or an administrator) accepts and rejects.
const ENTRY_BY = { plant: ['cast', 'reject', 'finish', 'rework_ok', 'rework_scrap', 'short_close', 'dispatch', 'xfer_in', 'xfer_out', 'proc_in', 'proc_out'], inspection: ['accept', 'insp_reject'] };
export const mayEnter = (user, type) => user.role === 'admin' || !!ENTRY_BY[user.role]?.includes(type);
export const refusal = (type) => `${EVENT_LABEL[type]} is entered by the ${ENTRY_BY.inspection.includes(type) ? 'inspection' : 'plant'} team`;
const BUCKETS = [['process', 'in process'], ['awaiting', 'awaiting inspection'], ['rework', 'in re-process'], ['ready', 'accepted and ready'], ['balance', 'balance to dispatch']];

export const lineStatus = (id) => get('SELECT s.*, o.kind, o.so_no, o.order_no, o.customer, o.status order_status FROM line_status s JOIN orders o ON o.id=s.order_id WHERE s.id=?', id);

export async function check(id, before) {
  const s = await lineStatus(id);
  for (const [k, label] of BUCKETS) {
    if (k === 'balance' && s.kind === 'idle') continue;
    // imported lines may already be over-dispatched; only stop an entry that makes it worse
    if (s[k] < 0 && !(before && s[k] >= before[k])) {
      const had = before ? Math.max(0, before[k]) : null;
      throw new HttpError(409, `${s.description} (${s.so_no ?? s.order_no}${s.line_no ? ` line ${s.line_no}` : ''}): only ${had ?? 0} pcs ${label}`);
    }
  }
  return s;
}

/** The idle stock line for extra pieces of this item and coating. Kept apart from the imported idle stock, whose batches are fixed. */
async function idleLine(l, create) {
  const [k, v] = l.material_code ? ['material_code=?', l.material_code] : ['material_code IS NULL AND l.description=?', l.description];
  const found = (await get(`SELECT l.id FROM order_lines l JOIN orders o ON o.id=l.order_id WHERE o.order_no='IDLE-EXTRA' AND LOWER(COALESCE(l.coating,''))=LOWER(?) AND l.${k}`, l.coating ?? '', v))?.id;
  if (found || !create) return found ?? null;
  await run(`INSERT INTO orders(order_no,kind,source,status,customer,raised_at) VALUES('IDLE-EXTRA','idle','app','raised','Idle stock',${NOW}) ON CONFLICT(order_no) DO NOTHING`);
  return Number((await run("INSERT INTO order_lines(order_id,material_code,description,unit,coating,qty,weight) SELECT id,?,?,?,?,0,? FROM orders WHERE order_no='IDLE-EXTRA'", l.material_code, l.description, l.unit, l.coating, l.weight)).lastInsertRowid);
}
async function pair(outLine, inLine, type, qty, date, user, auto, outRemark, inRemark) {
  const add = async (line, dir, remark) => Number((await run('INSERT INTO events(line_id,date,type,qty,remark,"user",auto) VALUES(?,?,?,?,?,?,?)', line, date, `${type}_${dir}`, qty, remark, user.name, auto)).lastInsertRowid);
  const a = await add(outLine, 'out', outRemark), b = await add(inLine, 'in', inRemark);
  await run('UPDATE events SET pair_id=? WHERE id=?', b, a); await run('UPDATE events SET pair_id=? WHERE id=?', a, b); return [a, b];
}
const STAGES = [['proc', 'process'], ['xfer', 'awaiting']]; // [kind of move, bucket it takes from and adds to]
/**
 * Keeps an order line at what its customer still needs. Extra pieces go to idle stock, castings before finished ones, so only the needed ones
 * reach inspection. If the line becomes short again (a rejection, a cancelled entry), its own extra pieces come back while they are still in idle stock.
 * Answers with the pieces moved out (negative: came back).
 */
async function settle(id, user, date) {
  let s = await lineStatus(id), moved = 0; if (s.kind === 'idle') return 0;
  const name = `${s.so_no ?? s.order_no}${s.line_no ? ` line ${s.line_no}` : ''}`, over = () => s.process + s.awaiting + s.rework + s.ready - Math.max(0, s.balance);
  const out = async (t, qty) => { if (qty <= 0) return; await pair(id, await idleLine(s, true), t, qty, date, user, 1, 'Extra, moved to idle stock', `Extra from ${name}`); moved += qty; s = await lineStatus(id); };
  const back = async (t, bucket, qty) => {
    const idle = qty > 0 && await idleLine(s, false); if (!idle) return;
    const sent = (await get(`SELECT COALESCE(SUM(CASE type WHEN '${t}_out' THEN qty WHEN '${t}_in' THEN -qty END),0) n FROM events WHERE line_id=? AND auto=1 AND voided=0`, id)).n, n = Math.min(qty, sent, (await lineStatus(idle))[bucket]);
    if (n > 0) { await pair(idle, id, t, n, date, user, 1, `Back to ${name}`, 'Back from idle stock'); moved -= n; s = await lineStatus(id); }
  };
  for (const [t, bucket] of STAGES) await back(t, bucket, -s[bucket]); // a cancelled entry had supplied pieces that were moved out
  for (const [t, bucket] of [...STAGES].reverse()) await back(t, bucket, -over());
  for (const [t, bucket] of STAGES) await out(t, Math.min(over(), s[bucket]));
  return moved;
}
// accepting, rejecting at inspection and dispatching only move pieces along; they never change how many a line holds against its need
const SETTLES = ['cast', 'reject', 'finish', 'rework_ok', 'rework_scrap', 'short_close', 'xfer_in', 'proc_in'];

export async function addEvents(list, user, date, extra = {}) {
  if (!isDate(date)) throw bad('Choose a date');
  if (date > today()) throw bad('The date cannot be in the future');
  return await tx(async () => {
    const before = new Map(), ids = [];
    for (const e of list) {
      const qty = Number(e.qty);
      if (!EVENT_LABEL[e.type]) throw bad('Unknown entry type');
      if (!(qty > 0) || !Number.isInteger(qty)) throw bad('Quantity must be a whole number above 0');
      if (!before.has(e.line_id)) {
        const s = await lineStatus(e.line_id);
        if (!s) throw bad('Order line not found');
        if (s.order_status !== 'raised') throw new HttpError(409, `${s.order_no} is not raised to the plant yet`);
        before.set(e.line_id, s);
      }
      ids.push(Number((await run('INSERT INTO events(line_id,date,type,qty,remark,dispatch_id,"user") VALUES(?,?,?,?,?,?,?)', e.line_id, date, e.type, qty, e.remark || null, extra.dispatch_id ?? null, user.name)).lastInsertRowid));
    }
    for (const [id, b] of before) await check(id, b);
    let spare = 0;
    for (const id of before.keys()) if (list.some((e) => Number(e.line_id) === Number(id) && SETTLES.includes(e.type))) spare += await settle(id, user, date);
    const lines = []; for (const [id, b] of before) lines.push(await check(id, b));
    return { ids, extra: spare, lines };
  });
}

export async function voidEvent(id, user) {
  return await tx(async () => {
    const e = await get('SELECT * FROM events WHERE id=? AND voided=0', id);
    if (!e) throw new HttpError(404, 'Entry not found or already cancelled');
    if (!mayEnter(user, e.type)) throw new HttpError(403, refusal(e.type));
    if (e.auto) throw bad('The app made this move by itself. Cancel or correct the casting entry instead; the pieces then move back.');
    if (e.dispatch_id) throw bad('Cancel the dispatch note instead');
    const set = [e, ...(e.pair_id ? [await get('SELECT * FROM events WHERE id=? AND voided=0', e.pair_id)] : [])].filter(Boolean);
    const before = []; for (const x of set) before.push(await lineStatus(x.line_id));
    for (const x of set) await run('UPDATE events SET voided=1 WHERE id=?', x.id);
    if (SETTLES.includes(e.type) || e.pair_id) for (const x of set) await settle(x.line_id, user, today());
    for (const [i, x] of set.entries()) { try { await check(x.line_id, before[i]); } catch (err) { if (x.type === 'cast' || x.type === 'finish') err.message += '. Later entries, or extra pieces already used from idle stock, depend on this one'; throw err; } }
  });
}

export async function transferIdle({ from_id, to_id, qty, date, remark, stage }, user) {
  return await tx(async () => {
    const proc = stage === 'process', type = proc ? 'proc' : 'xfer', n = Number(qty);
    const a = await lineStatus(from_id), b = await lineStatus(to_id);
    if (!a || a.kind !== 'idle') throw bad('Choose an idle stock line');
    if (!b || b.kind === 'idle') throw bad('Choose an order line');
    // a finished piece may replace a casting still in process; that casting then goes to idle stock. A casting only helps where one is still to be cast
    const need = proc ? b.to_cast : Math.max(0, b.balance - b.awaiting - b.ready - b.rework);
    if (n > need) throw new HttpError(409, `This order line only needs ${need} more pcs`);
    const { ids } = await addEvents([{ line_id: from_id, type: `${type}_out`, qty, remark: remark || `To ${b.so_no ?? b.order_no}` }, { line_id: to_id, type: `${type}_in`, qty, remark: remark || (a.batch_no ? `From idle batch ${a.batch_no}` : 'From idle stock') }], user, date);
    await run('UPDATE events SET pair_id=? WHERE id=?', ids[1], ids[0]); await run('UPDATE events SET pair_id=? WHERE id=?', ids[0], ids[1]);
  });
}
export { all };
