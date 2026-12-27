import { all, get, run, setting, bad, tx } from './db.js';
import { parseItem, lookupKeys } from './parse.js';
import { priceFitting, pricePipe, costSheet, round, amountInWords } from './pricing.js';

export const defaultParams = (market) => ({ ...setting('common'), ...setting(market), terms: setting('terms') });

/** Pricing inputs saved before freight went by mode and paint by item, in today's form. The prices stay the same. */
export function modern({ paint, paintPerKg, zinc, zincPerKg, cement, cementPerKg, freightPerContainer, extraCharges, ...p }) {
  if (!p.mode) { p.mode = p.currency === 'INR' ? 'Road' : 'Water'; p.freightAir = p.freightRoad = null; p.freightWater = freightPerContainer ?? null; }
  p.paintPerMt ??= paint === false ? 0 : (paintPerKg ?? 3.1) * 1000;
  return p;
}
export function findItem(p) {
  for (const k of lookupKeys(p)) { const r = get('SELECT * FROM items WHERE match_key=? AND weight>0 ORDER BY code IS NULL, id LIMIT 1', k); if (r) return r; }
  return null;
}
/** Weight per piece: calculated for standard flanged pipe, otherwise from the weight master. */
export function resolveWeight(p, item, pipeClass) {
  if (p.kind === 'pipe' && p.flanges != null && p.length) {
    const b = get('SELECT * FROM barrels WHERE class=? AND dn=?', pipeClass, p.dn);
    const f = p.flanges ? (p.pn ?? '').split('/').reverse().map((pn) => get('SELECT kg FROM flange_weights WHERE dn=? AND pn=?', p.dn, Number(pn) || 0)?.kg).find(Boolean) : 0;
    if (b && f != null) return { weight: round(p.length / 1000 * b.kg_m + p.flanges * f, 2), from: 'calculated' };
  }
  return item ? { weight: item.weight, from: 'master' } : { weight: null, from: null };
}

export function priceLine(l, params) {
  const p = parseItem(l.description);
  const item = findItem(p);
  const auto = resolveWeight(p, item, params.pipeClass);
  const weight = l.weight ?? auto.weight;
  const base = { ...l, kind: p.kind, dn: p.dn, item_code: item?.code ?? null, hsn: p.kind === 'pipe' ? '73030030' : '73071120', weight, weight_from: l.weight != null ? 'entered' : auto.from, weight_override: l.weight, coating: l.coating || params.coating, coating_override: l.coating ?? null, paint_rate: l.paint_mt ?? params.paintPerMt };
  const check = l.paint_mt > 0 && l.paint_mt < 100 ? { warning: `Paint is only Rs ${l.paint_mt} per MT. Check it was not entered per kg` } : {};
  const guide = setting('guideline');
  const problem = (msg) => ({ ...base, rate: 0, problem: msg });
  if (l.manual_rate != null) return weight ? { ...base, rate: l.manual_rate, manual: true, warning: 'Rate entered by hand' } : problem('Weight per piece is missing');
  if (!p.dn) return problem('Size (DN) not recognised in the description');
  if (!weight) return problem('Weight per piece is missing');
  if (p.kind === 'pipe') {
    if (!p.length) return problem('Pipe length not recognised');
    const barrel = get('SELECT * FROM barrels WHERE class=? AND dn=?', params.pipeClass, p.dn);
    if (!barrel) return problem(`No ${params.pipeClass} barrel rate for DN ${p.dn}`);
    const flanged = p.process === 'WELDING' || p.process === 'THREADING';
    const pc = flanged ? get('SELECT cost FROM process_costs WHERE process=? AND dn=?', p.process === 'WELDING' ? `WELDING ${params.process}` : 'THREADING', p.dn) : { cost: 0 };
    if (!pc) return problem(`No ${p.process.toLowerCase()} cost for DN ${p.dn}`);
    const r = pricePipe({ length: p.length, weight, barrel, processCost: pc.cost, flanged }, params, l.target_nr != null ? l.target_nr * 1000 : null, base.paint_rate);
    return { ...base, ...check, length: p.length, pw: r, nr_kg: r.nr / 1000, rate: r.rate, below: round(r.factor, 3) < guide.minPipeFactor };
  }
  const cat = get('SELECT * FROM categories WHERE name=?', p.category);
  if (!cat) return problem('Item type is not in the rate master. Enter a rate or add the type');
  const g = (dn) => dn ? get('SELECT rate FROM gasket_rates WHERE dn=?', dn)?.rate : 0;
  const main = g(p.dn), branch = g(p.branch);
  if (params.gasket && ((cat.main_gaskets && main == null) || (cat.branch_gaskets && p.branch && branch == null))) return problem('No gasket rate for this size');
  const r = priceFitting({ dn: p.dn, weight, category: cat, gasketMain: main ?? 0, gasketBranch: branch ?? 0 }, params, l.target_nr ?? params.fittingNr, base.paint_rate);
  return { ...base, ...check, pw: r, nr_kg: r.nr, rate: r.rate, below: round(r.nr, 2) < guide.minFittingNr };
}

export function priceQuotation(q) {
  if (q.snapshot) return JSON.parse(q.snapshot);
  const params = modern(JSON.parse(q.params));
  const lines = all('SELECT * FROM quote_lines WHERE quotation_id=? ORDER BY pos,id', q.id).map((l) => priceLine(l, params));
  const cs = costSheet(lines.map((l) => ({ qty: l.qty, weight: l.weight ?? 0, rate: l.rate })), params);
  const merged = lines.map((l, i) => ({ ...l, ...cs.lines[i] }));
  return {
    params, lines: merged, totals: cs.totals, words: amountInWords(cs.totals.amount, params.currency),
    freight_missing: cs.freightMissing, problems: merged.filter((l) => l.problem).length, below: merged.filter((l) => l.below || l.manual).length
  };
}
// An approved quotation never changes, so its list figures are worked out once.
const known = new Map();
export function summary(id) {
  if (known.has(id)) return known.get(id);
  const q = get('SELECT * FROM quotations WHERE id=?', id), p = priceQuotation(q);
  const s = { lines: p.lines.length, qty: p.totals.qty, weight: p.totals.weight, amount: p.totals.amount, currency: p.params.currency, problems: p.problems };
  if (q.snapshot) known.set(id, s);
  return s;
}
export const latest = (enquiryId) => get('SELECT * FROM quotations WHERE enquiry_id=? ORDER BY rev DESC LIMIT 1', enquiryId);
export const quoteNo = (e, q) => {
  const [t, fy, n] = e.enq_no.split('-');
  return `RML/QTN/FFB/${t}/${fy.slice(0, 2)}-${fy.slice(2)}/${n}${q.rev ? `/R${q.rev}` : ''}`;
};
// what an item may carry besides its description and quantity: [name, lowest, highest]
const EXTRA = { weight: ['Weight per piece', 0, 1e6], target_nr: ['Target NR (Rs/kg)', 0, 1e4], paint_mt: ['Paint (Rs/MT)', 0, 1e5] };
/** An empty value means "calculate it". Only paint may be 0, for an unpainted item. */
export function itemNumber(k, v) {
  if (v == null || v === '') return null;
  const [name, lo, hi] = EXTRA[k], n = Number(v);
  if (!(n > lo || (k === 'paint_mt' && n === 0)) || n > hi) throw bad(`${name} must be a number ${k === 'paint_mt' ? 'from' : 'above'} 0 ${k === 'paint_mt' ? '' : 'and '}up to ${hi}`.replace('  ', ' '));
  return n;
}
export function addLines(quotationId, lines) {
  tx(() => {
    let pos = get('SELECT COALESCE(MAX(pos),0) m FROM quote_lines WHERE quotation_id=?', quotationId).m;
    for (const l of lines) {
      const d = String(l.description ?? '').replace(/\s+/g, ' ').trim(), qty = Number(l.qty);
      if (!d) throw bad('Every line needs a description');
      if (!(qty > 0) || !Number.isInteger(qty)) throw bad(`Quantity must be a whole number above 0: ${d}`);
      run('INSERT INTO quote_lines(quotation_id,pos,boq_no,description,qty,coating,weight,target_nr,paint_mt) VALUES(?,?,?,?,?,?,?,?,?)', quotationId, ++pos, l.boq_no ? String(l.boq_no) : null, d, qty, String(l.coating ?? '').trim().slice(0, 300) || null, ...Object.keys(EXTRA).map((k) => itemNumber(k, l[k])));
    }
  });
}
