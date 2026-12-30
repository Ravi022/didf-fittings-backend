// Compares the customer's PO with the approved quotation. The preview and the saved order both come from here, so they always agree.
import { parseItem, clean } from './parse.js';
import { findItem, resolveWeight, loadMasters } from './quote.js';

const near = (a, b) => Math.abs(a - b) < 0.005;
const number = (v) => { if (v == null || v === '') return null; return typeof v === 'string' ? Number(v.replace(/,/g, '')) : Number(v); };

/** input: [{row?, id, boq_no, description, qty, weight, coating, rate}]. A quoted item that is not in it counts as not ordered. */
const given = (x) => String(x.description ?? '').replace(/\s+/g, ' ').trim().slice(0, 300);
export async function loadPoMasters(priced, input) {
  const quoted = new Map(priced.lines.map((l) => [l.id, l]));
  const seen = new Set(), descriptions = [];
  for (const x of input) {
    const q = quoted.get(Number(x.id)), description = given(x);
    if (!q || seen.has(q.id) || (description && clean(description) !== clean(q.description))) {
      descriptions.push(description || q?.description);
    }
    if (q) seen.add(q.id);
  }
  return descriptions.length ? loadMasters(descriptions) : null;
}

export function resolvePo(priced, input, m) {
  const quoted = new Map(priced.lines.map((l) => [l.id, l]));
  const used = new Set(), lines = [], errors = [], warnings = [];
  input.forEach((x, i) => {
    const at = x.row ? `Row ${x.row}` : `Line ${i + 1}`, name = given(x);
    let q = null;
    if (x.id != null && x.id !== '') {
      q = quoted.get(Number(x.id));
      if (!q) { errors.push(`${at}: Line ID ${x.id} is not in this quotation. For a new item leave the Line ID empty`); return; }
      if (used.has(q.id)) q = null; else used.add(q.id); // a copied row is a new item
    }
    const description = name || q?.description, fail = (m) => { errors.push(`${at}: ${description ?? 'new item'}: ${m}`); };
    if (!description) return fail('the description is empty');
    const qty = number(x.qty); if (qty == null) return fail('PO qty is empty. Enter 0 if it is not ordered');
    if (!Number.isInteger(qty) || qty < 0 || qty > 1e7) return fail(`PO qty "${x.qty}" must be a whole number from 0`);
    if (!qty) { if (q) lines.push(row(q, { qty: 0 })); return; }
    const rate = number(x.rate) ?? q?.unit ?? null; if (rate == null) return fail('the unit rate is empty');
    if (!(rate > 0 && rate < 1e8)) return fail(`unit rate "${x.rate}" must be a number above 0`);
    const renamed = q && clean(description) !== clean(q.description), p = parseItem(description), item = !q || renamed ? findItem(p, m) : null, auto = !q || renamed ? resolveWeight(p, item, priced.params.pipeClass, m).weight : q.weight;
    const weight = number(x.weight) ?? auto; if (weight == null) return fail('the weight per piece is empty and the item list has none');
    if (!(weight > 0 && weight <= 1e6)) return fail(`weight "${x.weight}" must be a number above 0`);
    if (renamed && near(weight, q.weight) && !(auto && near(auto, weight))) warnings.push(`${at}: ${description}: the item was changed but the weight is still ${weight} kg. Check it`);
    const coating = String(x.coating ?? '').trim().slice(0, 300) || q?.coating || priced.params.coating, changes = [];
    if (renamed) changes.push(`Item was ${q.description}`);
    if (q && !near(rate, q.unit)) changes.push(`Rate was ${q.unit}`);
    if (q && !near(weight, q.weight)) changes.push(`Weight was ${q.weight} kg`);
    if (q && coating !== q.coating) changes.push(`Coating was ${q.coating}`);
    lines.push({ ...row(q, { qty, description, weight, coating, rate, changes }), kind: q && !renamed ? q.kind : p.kind, item_code: q && !renamed ? q.item_code : item?.code ?? null, boq_no: x.boq_no == null || x.boq_no === '' ? q?.boq_no ?? null : String(x.boq_no) });
  });
  for (const q of quoted.values()) if (!used.has(q.id)) lines.push(row(q, { qty: 0 }));
  const n = (f) => lines.filter(f).length;
  return { lines, errors, warnings, added: n((l) => l.added), removed: n((l) => !l.qty), changed: n((l) => !l.added && l.qty && (l.qty !== l.quoted || l.changes.length)), cheaper: n((l) => l.qty && !l.added && l.rate < l.quoted_rate - 0.005) };
}
const row = (q, x) => ({ id: q?.id ?? null, boq_no: q?.boq_no ?? null, description: q?.description, weight: q?.weight, coating: q?.coating, rate: q?.unit, kind: q?.kind, item_code: q?.item_code, changes: [], ...x, added: !q, quoted: q?.qty ?? 0, quoted_rate: q?.unit ?? null });
