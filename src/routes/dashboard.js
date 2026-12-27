import { Router } from 'express';
import { all, get, bad, HttpError, isDate } from '../db.js';

const r = Router(), office = (req) => !['plant', 'inspection'].includes(req.user.role);
const STAGES = ['to_cast', 'process', 'awaiting', 'rework', 'ready'];
const SUMS = `SUM(MAX(0,s.balance)) balance, SUM(MAX(0,s.balance)*s.weight)/1000 balance_mt, ${STAGES.map((k) => `SUM(s.${k}) ${k}, SUM(s.${k}*s.weight)/1000 ${k}_mt`).join(', ')}, SUM(s.weight=0 AND s.balance>0) no_weight`;
const OPEN = "FROM line_status s JOIN orders o ON o.id=s.order_id WHERE o.kind='order' AND o.status='raised'";
/** Everything on the dashboard can be narrowed to one customer or one order. */
const scope = (q) => {
  const w = [], a = [];
  if (q.customer) { w.push('o.customer=?'); a.push(String(q.customer)); }
  if (q.order) { w.push('o.id=?'); a.push(Number(q.order) || 0); }
  return [w.map((x) => ` AND ${x}`).join(''), a];
};

r.get('/dashboard', (req, res) => {
  const c = (sql) => get(sql).n, last = '(SELECT MAX(rev) FROM quotations WHERE enquiry_id=q.enquiry_id)', q = (s) => c(`SELECT COUNT(*) n FROM quotations q WHERE status='${s}' AND rev=${last}`);
  res.json({
    counts: office(req) ? { draft: q('draft'), approved: q('approved'), sent: q('sent'), pending_sap: c("SELECT COUNT(*) n FROM orders WHERE status='pending_sap'") } : null,
    plant: get(`SELECT ${SUMS} ${OPEN}`),
    idle: get(`SELECT SUM(s.awaiting) pcs, SUM(s.awaiting*s.weight)/1000 mt FROM line_status s JOIN orders o ON o.id=s.order_id WHERE o.kind='idle'`)
  });
});

/** One level of the drill-down: all customers, then one customer's orders, then one order's items. */
r.get('/dashboard/drill', (req, res) => {
  const [w, a] = scope(req.query), some = `HAVING balance>0 OR ${STAGES.map((k) => `SUM(s.${k})>0`).join(' OR ')}`, total = get(`SELECT ${SUMS} ${OPEN}${w}`, ...a);
  if (req.query.order) {
    const o = get("SELECT id,order_no,so_no,customer,delivery_date FROM orders WHERE id=? AND kind='order'", Number(req.query.order) || 0); if (!o) throw new HttpError(404, 'Order not found');
    return res.json({ level: 'item', order: o, total, rows: all(`SELECT s.id, s.description name, s.line_no, s.weight, ${SUMS} ${OPEN}${w} GROUP BY s.id ${some} ORDER BY balance_mt DESC, balance DESC`, ...a) });
  }
  if (req.query.customer) return res.json({ level: 'order', total, rows: all(`SELECT o.id, COALESCE(o.so_no,o.order_no) name, o.po_no, o.delivery_date, COUNT(s.id) items, ${SUMS} ${OPEN}${w} GROUP BY o.id ${some} ORDER BY balance_mt DESC, balance DESC`, ...a) });
  res.json({ level: 'customer', total, rows: all(`SELECT o.customer id, o.customer name, COUNT(DISTINCT CASE WHEN s.balance>0 THEN o.id END) orders, ${SUMS} ${OPEN} GROUP BY o.customer ${some} ORDER BY balance_mt DESC, balance DESC`) });
});

const MEASURE = { cast: ['cast'], finish: ['finish'], accept: ['accept'], dispatch: ['dispatch'], reject: ['reject', 'insp_reject'] };
const FLOW = "FROM events e JOIN order_lines l ON l.id=e.line_id JOIN orders o ON o.id=l.order_id WHERE e.voided=0 AND o.kind='order' AND e.date BETWEEN ? AND ?";
const span = (q) => { if (!isDate(q.from) || !isDate(q.to) || q.from > q.to) throw bad('Choose the dates'); return [q.from, q.to]; };
r.get('/dashboard/trend', (req, res) => {
  const d = span(req.query), [w, a] = scope(req.query), at = req.query.by === 'month' ? 'substr(e.date,1,7)' : 'e.date';
  const sums = Object.entries(MEASURE).map(([k, t]) => { const x = t.map((y) => `'${y}'`).join(','); return `SUM(CASE WHEN e.type IN (${x}) THEN e.qty ELSE 0 END) ${k}, SUM(CASE WHEN e.type IN (${x}) THEN e.qty*l.weight ELSE 0 END)/1000 ${k}_mt`; }).join(', ');
  res.json(all(`SELECT ${at} at, ${sums} ${FLOW}${w} GROUP BY 1 ORDER BY 1`, ...d, ...a));
});
/** The entries behind one column of the chart. */
r.get('/dashboard/entries', (req, res) => {
  const d = span(req.query), [w, a] = scope(req.query), t = MEASURE[req.query.measure]; if (!t) throw bad('Unknown measure');
  res.json(all(`SELECT l.id, l.description, o.id order_id, COALESCE(o.so_no,o.order_no) so, o.customer, SUM(e.qty) qty, SUM(e.qty*l.weight)/1000 mt, GROUP_CONCAT(DISTINCT e.user) users ${FLOW}${w} AND e.type IN (${t.map((y) => `'${y}'`).join(',')}) GROUP BY l.id ORDER BY mt DESC, qty DESC LIMIT 200`, ...d, ...a));
});

// ---------- recent activity
const PLANT = "('order','event','upload','line')";
const KIND = `CASE WHEN a.entity='enquiry' OR a.action LIKE 'Received customer PO%' OR a.action IN ('Raised order to plant','Changed order details') THEN 'sales'
  WHEN a.action LIKE 'Dispatched %' OR a.action LIKE 'Cancelled DSP%' THEN 'dispatch' WHEN a.action LIKE 'Inspection %' THEN 'inspection'
  WHEN a.entity IN ${PLANT} THEN 'production' ELSE 'setup' END`;
r.get('/activity', (req, res) => {
  const w = [], a = [], q = req.query;
  if (!office(req)) w.push(`a.entity IN ${PLANT}`);
  if (Number(q.before)) { w.push('a.id<?'); a.push(Number(q.before)); }
  if (q.kind) { w.push(`${KIND}=?`); a.push(String(q.kind)); }
  if (q.user) { w.push('a.user=?'); a.push(String(q.user)); }
  const size = 30, rows = all(`SELECT a.id,a.at,a.user,a.action,a.entity, ${KIND} kind,
      CASE a.entity WHEN 'order' THEN a.entity_id WHEN 'event' THEN (SELECT l.order_id FROM events e JOIN order_lines l ON l.id=e.line_id WHERE e.id=a.entity_id) WHEN 'line' THEN (SELECT order_id FROM order_lines WHERE id=a.entity_id) END order_id,
      CASE a.entity WHEN 'enquiry' THEN a.entity_id END enquiry_id
    FROM audit a ${w.length ? 'WHERE ' + w.join(' AND ') : ''} ORDER BY a.id DESC LIMIT ${size + 1}`, ...a);
  for (const x of rows) {
    const o = x.order_id && get("SELECT customer, COALESCE(so_no,order_no) no, enquiry_id FROM orders WHERE id=?", x.order_id), e = x.enquiry_id && get('SELECT customer, enq_no no FROM enquiries WHERE id=?', x.enquiry_id);
    if (o || e) { x.customer = (o || e).customer; x.no = (o || e).no; }
    // an enquiry and the order it became are one story
    x.about = e ? `e${x.enquiry_id}` : o ? (o.enquiry_id ? `e${o.enquiry_id}` : `o${x.order_id}`) : null;
  }
  res.json({ rows: rows.slice(0, size), more: rows.length > size, users: q.before ? undefined : all(`SELECT DISTINCT user FROM (SELECT user FROM audit a ${office(req) ? '' : `WHERE a.entity IN ${PLANT}`} ORDER BY id DESC LIMIT 2000) ORDER BY user`).map((x) => x.user) });
});
/** The items behind one plant, inspection or dispatch activity: the entries saved by the same person in the same moment. */
r.get('/activity/:id', (req, res) => {
  const a = get('SELECT * FROM audit WHERE id=?', req.params.id); if (!a || (!office(req) && !['order', 'event', 'upload', 'line'].includes(a.entity))) throw new HttpError(404, 'Activity not found');
  const S = 'SELECT e.id, e.type, e.qty, e.remark, e.voided, l.description, l.line_no, o.id order_id, COALESCE(o.so_no,o.order_no) so, o.customer FROM events e JOIN order_lines l ON l.id=e.line_id JOIN orders o ON o.id=l.order_id WHERE ', dsp = /^(?:Dispatched|Cancelled) (DSP-\S+)/.exec(a.action)?.[1];
  res.json(a.entity === 'event' ? all(`${S} e.id=?`, a.entity_id) : dsp ? all(`${S} e.dispatch_id=(SELECT id FROM dispatches WHERE disp_no=?) ORDER BY e.id LIMIT 200`, dsp)
    : all(`${S} e.user=? AND e.at BETWEEN datetime(?,'-2 seconds') AND ? AND e.dispatch_id IS NULL ${a.entity === 'order' ? 'AND o.id=?' : ''} ORDER BY e.id LIMIT 200`, a.user, a.at, a.at, ...(a.entity === 'order' ? [a.entity_id] : [])));
});
export default r;
