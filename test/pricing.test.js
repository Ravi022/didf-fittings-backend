import { test } from 'node:test'; import assert from 'node:assert/strict';
import { fixture, seedItems } from './setup.js';
const { priceLine, defaultParams, loadMasters } = await import('../src/quote.js');
const { costSheet, amountInWords, round, priceFitting } = await import('../src/pricing.js');
const { parseItem } = await import('../src/parse.js');
const { readText } = await import('../src/excel/read.js');
await seedItems();
const P = await defaultParams('EXPORT');
const data = await loadMasters([...fixture.map(([description]) => description), 'SPECIAL CASTING 300 PN-16', 'FLANGED ADAPTOR 500 PN-16']);
// Net realisation typed by hand in the original pipe sheet for the 5 m pipes (Rs/kg)
const BY_HAND = { 'DBL FLG WELD PIPE 80 X 5000 PN-16': 152.2, 'DBL FLG WELD PIPE 500 X 5000 PN-16': 97.8, 'FLG SPG WELD PIPE 500 X 5000 PN-16': 97.8 };

test('reproduces quotation EXP-2627-375 to the cent', () => {
  const lines = fixture.map(([description, qty, w]) => priceLine({ description, qty, weight: /ADAPTOR 500/.test(description) ? w : null, target_nr: BY_HAND[description] ?? null, manual_rate: null }, P, data));
  lines.forEach((l, i) => { assert.equal(l.weight, fixture[i][2], l.description); assert.equal(l.rate, fixture[i][3], l.description); });
  const cs = costSheet(lines, P);
  cs.lines.forEach((l, i) => assert.equal(l.unit, fixture[i][4], fixture[i][0]));
  assert.equal(cs.totals.amount, 41317.38); assert.equal(cs.totals.containers, 3); assert.equal(cs.totals.freight, 2250);
  assert.equal(amountInWords(41317.38, 'USD'), 'Forty One Thousand, Three Hundred Seventeen Dollars And Thirty Eight Cents Only.');
});
test('solving with commission, credit and GST returns the target NR', () => {
  const cat = { main_gaskets: 2, branch_gaskets: 0, cost_per_kg: 95 };
  for (const commissionBasis of ['Basic', 'FOR']) {
    const p = { ...P, commissionPct: 3, commissionBasis, payment: 'Credit', creditDays: 60, gstPct: 18, boltsPct: 4 };
    const r = priceFitting({ dn: 300, weight: 78, category: cat, gasketMain: 157 }, p, 151);
    const comm = 0.03 * (commissionBasis === 'FOR' ? r.rate : r.basic);
    const nr = (r.basic - comm - r.packing - r.basic * 0.04 - r.gasket - r.coating - r.basic * 0.15 * 60 / 365 - r.extra) / 78;
    assert.ok(Math.abs(nr - 151) < 0.02, `${commissionBasis} ${nr}`);
  }
});
test('quotation and SAP spellings are the same item', () => {
  for (const [a, b] of [['DBL FLG WELD PIPE 80 X 900 PN-16', 'D F PIPE WELDED JT 80 X 900 PN-16'], ['DBL FLG 90° DUCK FOOT BEND 300 PN-16', 'D F DUCK FOOT BEND 300 X 90 PN-16'], ['DBL MECH JT COLLAR W/ACC 80', 'DOUBLE MECH JT COLLAR WITH ACC. DN 80'], ['ALL FLG 45° ANGLE BR TEE 500 X 500 PN-16', 'ALL FLG 45 BRANCH TEE 500 X 500 PN-16'], ['all flanged tee 500 x 80 pn16', 'ALL FLANGED TEE 500 X 80 PN-16']]) assert.equal(parseItem(a).key, parseItem(b).key, a);
  assert.notEqual(parseItem('D F PIPE WELDED JT 100 X 500 PN-16').key, parseItem('D F PIPE WELDED JT 100 X 500 PN-16 P-250').key);
  assert.equal(parseItem('ALL FLANGED TEE 500 X 80 PN-16').branch, 80);
});
test('missing data is reported, never priced at zero silently', () => {
  assert.match(priceLine({ description: 'SPECIAL CASTING 300 PN-16', qty: 1, weight: 10, target_nr: null, manual_rate: null }, P, data).problem, /rate master/);
  assert.match(priceLine({ description: 'FLANGED ADAPTOR 500 PN-16', qty: 1, weight: null, target_nr: null, manual_rate: null }, P, data).problem, /Weight/);
});
test('pasted text and rounding', () => {
  assert.deepEqual(readText('3.1\tBLANK FLANGE 300 PN-16\t2\nDOUBLE SOCKET BEND 500 X 45 - 6 nos\nBLANK FLANGE 500 PN-16').lines.map((l) => [l.boq_no, l.description, l.qty]), [['3.1', 'BLANK FLANGE 300 PN-16', 2], [null, 'DOUBLE SOCKET BEND 500 X 45', 6]]);
  assert.equal(round(1.005, 2), 1.01); assert.equal(round(528838.6, -1), 528840); assert.equal(amountInWords(1234567.5, 'INR'), 'Twelve Lakh, Thirty Four Thousand, Five Hundred Sixty Seven Rupees And Fifty Paise Only.');
});
