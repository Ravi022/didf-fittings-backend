import { Router } from 'express';
import { all, get, bad, HttpError, isDate } from '../db.js';

const r = Router(), office = (req) => !['plant', 'inspection'].includes(req.user.role);
const STAGES = ['to_cast', 'process', 'awaiting', 'rework', 'ready'];
const SUMS = `SUM(GREATEST(0,s.balance)) balance, SUM(GREATEST(0,s.balance)*s.weight)/1000 balance_mt, ${STAGES.map((k) => `SUM(s.${k}) ${k}, SUM(s.${k}*s.weight)/1000 ${k}_mt`).join(', ')}, SUM((s.weight=0 AND s.balance>0)::int) no_weight`;
const OPEN = "FROM line_status s JOIN orders o ON o.id=s.order_id WHERE o.kind='order' AND o.status='raised'";
/** Everything on the dashboard can be narrowed to one customer or one order. */
const scope = (q) => {
  const w = [], a = [];
  if (q.customer) { w.push('o.customer=?'); a.push(String(q.customer)); }
  if (q.order) { w.push('o.id=?'); a.push(Number(q.order) || 0); }
  return [w.map((x) => ` AND ${x}`).join(''), a];
};

r.get('/dashboard', async (req, res) => {
  const [quoteCounts, pending, plant, idle] = await Promise.all([
    office(req) ? all(`SELECT q.status, COUNT(*) n FROM quotations q WHERE q.rev=(SELECT MAX(rev) FROM quotations WHERE enquiry_id=q.enquiry_id) AND q.status IN ('draft','approved','sent') GROUP BY q.status`) : [],
    office(req) ? get(`SELECT COUNT(*) n FROM orders WHERE status='pending_sap'`) : null,
    get(`SELECT ${SUMS} ${OPEN}`),
    get(`SELECT SUM(s.awaiting) pcs, SUM(s.awaiting*s.weight)/1000 mt FROM line_status s JOIN orders o ON o.id=s.order_id WHERE o.kind='idle'`)
  ]);
  const counts = pending ? { draft: 0, approved: 0, sent: 0, ...Object.fromEntries(quoteCounts.map((q) => [q.status, q.n])), pending_sap: pending.n } : null;
  res.json({ counts, plant, idle });
});

/** One level of the drill-down: all customers, then one customer's orders, then one order's items. */
r.get('/dashboard/drill', async (req, res) => {
  const [w, a] = scope(req.query), some = `HAVING SUM(GREATEST(0,s.balance))>0 OR ${STAGES.map((k) => `SUM(s.${k})>0`).join(' OR ')}`, total = await get(`SELECT ${SUMS} ${OPEN}${w}`, ...a);
  if (req.query.order) {
    const o = await get("SELECT id,order_no,so_no,customer,delivery_date FROM orders WHERE id=? AND kind='order'", Number(req.query.order) || 0); if (!o) throw new HttpError(404, 'Order not found');
    return res.json({ level: 'item', order: o, total, rows: await all(`SELECT s.id, s.description name, s.line_no, s.weight, ${SUMS} ${OPEN}${w} GROUP BY s.id,s.description,s.line_no,s.weight ${some} ORDER BY balance_mt DESC, balance DESC`, ...a) });
  }
  if (req.query.customer) return res.json({ level: 'order', total, rows: await all(`SELECT o.id, COALESCE(o.so_no,o.order_no) name, o.po_no, o.delivery_date, COUNT(s.id) items, ${SUMS} ${OPEN}${w} GROUP BY o.id ${some} ORDER BY balance_mt DESC, balance DESC`, ...a) });
  res.json({ level: 'customer', total, rows: await all(`SELECT o.customer id, o.customer name, COUNT(DISTINCT CASE WHEN s.balance>0 THEN o.id END) orders, ${SUMS} ${OPEN} GROUP BY o.customer ${some} ORDER BY balance_mt DESC, balance DESC`) });
});

const MEASURE = { cast: ['cast'], finish: ['finish'], accept: ['accept'], dispatch: ['dispatch'], reject: ['reject', 'insp_reject'] };
const FLOW = "FROM events e JOIN order_lines l ON l.id=e.line_id JOIN orders o ON o.id=l.order_id WHERE e.voided=0 AND o.kind='order' AND e.date BETWEEN ? AND ?";
const span = (q) => { if (!isDate(q.from) || !isDate(q.to) || q.from > q.to) throw bad('Choose the dates'); return [q.from, q.to]; };
r.get('/dashboard/trend', async (req, res) => {
  const d = span(req.query), [w, a] = scope(req.query), at = req.query.by === 'month' ? 'substr(e.date,1,7)' : 'e.date';
  const sums = Object.entries(MEASURE).map(([k, t]) => { const x = t.map((y) => `'${y}'`).join(','); return `SUM(CASE WHEN e.type IN (${x}) THEN e.qty ELSE 0 END) ${k}, SUM(CASE WHEN e.type IN (${x}) THEN e.qty*l.weight ELSE 0 END)/1000 ${k}_mt`; }).join(', ');
  res.json(await all(`SELECT ${at} at, ${sums} ${FLOW}${w} GROUP BY 1 ORDER BY 1`, ...d, ...a));
});
/** The entries behind one column of the chart. */
r.get('/dashboard/entries', async (req, res) => {
  const d = span(req.query), [w, a] = scope(req.query), t = MEASURE[req.query.measure]; if (!t) throw bad('Unknown measure');
  res.json(await all(`SELECT l.id, l.description, o.id order_id, COALESCE(o.so_no,o.order_no) so, o.customer, SUM(e.qty) qty, SUM(e.qty*l.weight)/1000 mt, STRING_AGG(DISTINCT e."user", ',') users ${FLOW}${w} AND e.type IN (${t.map((y) => `'${y}'`).join(',')}) GROUP BY l.id,o.id ORDER BY mt DESC, qty DESC LIMIT 200`, ...d, ...a));
});

// ---------- recent activity
const PLANT = "('order','event','upload','line')";
const KIND = `CASE WHEN a.entity='enquiry' OR a.action LIKE 'Received customer PO%' OR a.action IN ('Raised order to plant','Changed order details') THEN 'sales'
  WHEN a.action LIKE 'Dispatched %' OR a.action LIKE 'Cancelled DSP%' THEN 'dispatch' WHEN a.action LIKE 'Inspection %' THEN 'inspection'
  WHEN a.entity IN ${PLANT} THEN 'production' ELSE 'setup' END`;
r.get('/activity', async (req, res) => {
  const w = [], a = [], q = req.query;
  if (!office(req)) w.push(`a.entity IN ${PLANT}`);
  if (Number(q.before)) { w.push('a.id<?'); a.push(Number(q.before)); }
  if (q.kind) { w.push(`${KIND}=?`); a.push(String(q.kind)); }
  if (q.user) { w.push('a."user"=?'); a.push(String(q.user)); }
  const size = 30;
  const [rows, users] = await Promise.all([
    all(`WITH recent AS (SELECT a.id,a.at,a."user",a.action,a.entity, ${KIND} kind,
      CASE a.entity WHEN 'order' THEN a.entity_id WHEN 'event' THEN ev_line.order_id WHEN 'line' THEN direct_line.order_id END order_id,
      CASE a.entity WHEN 'enquiry' THEN a.entity_id END enquiry_id
      FROM audit a
      LEFT JOIN events ev ON a.entity='event' AND ev.id=a.entity_id
      LEFT JOIN order_lines ev_line ON ev_line.id=ev.line_id
      LEFT JOIN order_lines direct_line ON a.entity='line' AND direct_line.id=a.entity_id
      ${w.length ? 'WHERE ' + w.join(' AND ') : ''} ORDER BY a.id DESC LIMIT ${size + 1})
      SELECT r.*, COALESCE(o.customer,e.customer) customer, COALESCE(o.so_no,o.order_no,e.enq_no) no,
        CASE WHEN e.id IS NOT NULL THEN 'e'||e.id WHEN o.enquiry_id IS NOT NULL THEN 'e'||o.enquiry_id WHEN o.id IS NOT NULL THEN 'o'||o.id END about
      FROM recent r LEFT JOIN orders o ON o.id=r.order_id LEFT JOIN enquiries e ON e.id=r.enquiry_id ORDER BY r.id DESC`, ...a),
    q.before ? [] : all(`SELECT DISTINCT "user" FROM (SELECT "user" FROM audit a ${office(req) ? '' : `WHERE a.entity IN ${PLANT}`} ORDER BY id DESC LIMIT 2000) recent ORDER BY "user" NULLS FIRST`)
  ]);
  res.json({ rows: rows.slice(0, size).map(({ customer, no, ...row }) =>
    customer === null ? row : { ...row, customer, no }), more: rows.length > size, users: q.before ? undefined : users.map((x) => x.user) });
});
/** The items behind one plant, inspection or dispatch activity: the entries saved by the same person in the same moment. */
r.get('/activity/:id', async (req, res) => {
  const a = await get('SELECT * FROM audit WHERE id=?', req.params.id); if (!a || (!office(req) && !['order', 'event', 'upload', 'line'].includes(a.entity))) throw new HttpError(404, 'Activity not found');
  const S = 'SELECT e.id, e.type, e.qty, e.remark, e.voided, l.description, l.line_no, o.id order_id, COALESCE(o.so_no,o.order_no) so, o.customer FROM events e JOIN order_lines l ON l.id=e.line_id JOIN orders o ON o.id=l.order_id WHERE ', dsp = /^(?:Dispatched|Cancelled) (DSP-\S+)/.exec(a.action)?.[1];
  res.json(a.entity === 'event' ? await all(`${S} e.id=?`, a.entity_id) : dsp ? await all(`${S} e.dispatch_id=(SELECT id FROM dispatches WHERE disp_no=?) ORDER BY e.id LIMIT 200`, dsp)
    : await all(`${S} e."user"=? AND e.at BETWEEN to_char(?::timestamp - interval '2 seconds','YYYY-MM-DD HH24:MI:SS') AND ? AND e.dispatch_id IS NULL ${a.entity === 'order' ? 'AND o.id=?' : ''} ORDER BY e.id LIMIT 200`, a.user, a.at, a.at, ...(a.entity === 'order' ? [a.entity_id] : [])));
});
export default r;
