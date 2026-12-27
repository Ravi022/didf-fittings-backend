// The price working sheets, cost sheet and quotation as functions.
// In Excel the selling price was found by goal-seeking until net realisation (NR) hit the target. Here it is solved directly.

/** Excel-compatible ROUND (half away from zero, on the decimal value). */
export function round(x, d = 0) {
  const v = Number(Math.abs(x).toPrecision(15));
  const r = Number(Math.round(Number(v + 'e' + d)) + 'e' + -d);
  return x < 0 ? -r : r;
}
const financePctFitting = (p) => ({ LC: 9, BG: 10, Credit: 15 }[p.payment] ?? 0) * (p.creditDays || 0) / 365;
const financePctPipe = (p) => p.payment === 'LC' ? (p.creditDays || 0) / 30 : p.payment === 'BG' ? (Number(p.creditDays) === 30 ? 2 : 3.5) : p.payment === 'Credit' ? (p.creditDays || 0) * 2 / 30 : 0;
const loadKg = (dn) => dn < 301 ? 12500 : dn < 601 ? 10000 : dn < 901 ? 8000 : 6000;

/** Fittings PWS. nr = target net realisation, Rs/kg. paintMt = paint, Rs/MT. */
export function priceFitting({ dn, weight: G, category, gasketMain = 0, gasketBranch = 0 }, p, nr = p.fittingNr, paintMt = p.paintPerMt) {
  const transport = p.transportFitting * 16 * G / loadKg(dn);
  const extra = Math.max(0, category.cost_per_kg - p.baseCategoryCost) * G;
  const packing = p.packingPerKg * G;
  const gasket = p.gasket ? p.gasketFactor * (gasketMain * category.main_gaskets + gasketBranch * category.branch_gaskets) : 0;
  const coat = paintMt / 1000 * G;
  const c = p.commissionPct / 100, tpi = p.tpiPct / 100, gst = p.gstPct / 100, var_ = p.boltsPct / 100 + financePctFitting(p) / 100;
  const onFor = p.commissionBasis === 'FOR';
  const fixed = nr * G + extra + packing + gasket + coat + (onFor ? c * (1 + gst) * transport : 0);
  const basic = fixed / (1 - var_ - (onFor ? c * (1 + gst) * (1 + tpi) : c));
  const net = round(basic + transport + basic * tpi);
  const rate = round(net + round(net * gst, 4), 2);
  return { basic, transport, tpi: basic * tpi, gst: rate - net, extra, packing, gasket, coating: coat, nr, rate };
}

/** DI flanged pipe PWS. nrMt = target net realisation, Rs/MT; by default cost per MT x mark-up factor, to the nearest 10. */
export function pricePipe({ length, weight: G, barrel, processCost, flanged }, p, nrMt = null, paintMt = p.paintPerMt) {
  const barrelKg = length / 1000 * barrel.kg_m;
  const flangeKg = Math.max(0, G - barrelKg);
  const cost = barrelKg * barrel.rate + flangeKg * p.flangeRate + (flanged ? processCost : 0);
  const costMt = cost / G * 1000;
  const factor = length >= p.fullLengthFrom ? p.fullLengthFactor : p.pipeFactor;
  const nr = nrMt ?? round(costMt * factor, -1);
  const transport = p.transportPipe * 2 * G / 1000;
  const paint = paintMt / 1000 * G;
  const c = p.commissionPct / 100, tpi = p.tpiPct / 100, gst = p.gstPct / 100, fin = financePctPipe(p) / 100;
  const onFor = (p.commissionBasis === 'FOR' ? c : 0) + fin, onBasic = (p.commissionBasis === 'FOR' ? 0 : c) + (p.pipeGasket ? barrel.gasket_pct / 100 : 0);
  const basic = (nr * G / 1000 + paint + onFor * (1 + gst) * transport) / (1 - onBasic - onFor * (1 + gst) * (1 + tpi));
  const net = round(basic + basic * tpi + transport);
  const rate = round(net + round(net * gst, 4), 2);
  return { basic, transport, tpi: basic * tpi, gst: rate - net, cost, costMt, factor: nr / costMt, barrelKg, flangeKg, coating: paint, nr, rate };
}

/** Freight per container for the chosen mode. Empty means nobody has entered it yet. */
export const freightRate = (p) => p[`freight${p.mode}`] ?? null;
/** Cost sheet: Rs rate -> FOB -> CIF with freight shared by weight. lines: {qty, weight, rate} */
export function costSheet(lines, p) {
  const totalWeight = lines.reduce((s, l) => s + l.qty * l.weight, 0);
  const packedMt = totalWeight / 1000 * (1 + p.packAllowancePct / 100);
  const suggestedContainers = Math.max(1, Math.ceil(round(packedMt / p.containerMt, 6)));
  const exp = p.currency !== 'INR';
  const cif = exp && /^(CIF|CFR|C&F|DAP|DDP)/i.test(p.incoterm || '');
  const containers = p.containers || suggestedContainers;
  const freight = cif ? (freightRate(p) ?? 0) * containers : 0;
  const out = lines.map((l) => {
    const unitCost = exp ? round(l.rate / p.fx, 2) : l.rate;
    const fob = unitCost * (exp ? p.fobMarkup : 1);
    const fobValue = fob * l.qty;
    const share = totalWeight ? l.qty * l.weight / totalWeight * freight : 0;
    const unit = exp ? round((share + fobValue) / l.qty, 2) : round(fob, 2);
    return { unitCost, fob, fobValue, freight: share, unit, amount: round(unit * l.qty, 2), perKg: l.weight ? unit * p.fx / l.weight : null };
  });
  const sum = (k) => out.reduce((s, l) => s + l[k], 0);
  const amount = round(sum('amount'), 2);
  return {
    lines: out, freightMissing: !!cif && freightRate(p) == null,
    totals: {
      qty: lines.reduce((s, l) => s + l.qty, 0), weight: totalWeight, inr: lines.reduce((s, l) => s + l.qty * l.rate, 0), fob: sum('fobValue'), freight, amount,
      amountInr: amount * p.fx, perKg: totalWeight ? amount * p.fx / totalWeight : 0, packedMt, suggestedContainers, containers
    }
  };
}

const ONES = 'Zero One Two Three Four Five Six Seven Eight Nine Ten Eleven Twelve Thirteen Fourteen Fifteen Sixteen Seventeen Eighteen Nineteen'.split(' ');
const TENS = 'x x Twenty Thirty Forty Fifty Sixty Seventy Eighty Ninety'.split(' ');
const under1000 = (n) => [n >= 100 ? ONES[Math.floor(n / 100)] + ' Hundred' : '', n % 100 >= 20 ? TENS[Math.floor(n % 100 / 10)] + (n % 10 ? ' ' + ONES[n % 10] : '') : n % 100 ? ONES[n % 100] : ''].filter(Boolean).join(' ');
function words(n, units) {
  if (!n) return 'Zero';
  const out = [];
  for (const [v, name] of units) if (n >= v) { const q = Math.floor(n / v); out.push((q >= 1000 ? words(q, units) : under1000(q)) + ' ' + name); n %= v; }
  if (n) out.push(under1000(n));
  return out.join(', ');
}
export function amountInWords(amount, currency) {
  const cents = Math.round(amount * 100), whole = Math.floor(cents / 100), frac = cents % 100;
  const [u, big, small] = currency === 'INR' ? [[[1e7, 'Crore'], [1e5, 'Lakh'], [1e3, 'Thousand']], 'Rupees', 'Paise'] : [[[1e9, 'Billion'], [1e6, 'Million'], [1e3, 'Thousand']], { USD: 'Dollars', EUR: 'Euros', GBP: 'Pounds' }[currency] ?? currency, 'Cents'];
  return `${words(whole, u)} ${big}${frac ? ` And ${under1000(frac)} ${small}` : ''} Only.`;
}
