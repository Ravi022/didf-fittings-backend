import ExcelJS from 'exceljs';
import fs from 'node:fs';
import path from 'node:path';
import { SEED_DIR } from '../db.js';
import { PLANT_COLS } from './read.js';
import { freightRate } from '../pricing.js';

const thin = { style: 'thin', color: { argb: 'FF999999' } }, box = { top: thin, left: thin, bottom: thin, right: thin };
const grey = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE7E6E6' } };
const dmy = (d) => d ? d.split('-').reverse().join('/') : '';
const book = () => { const wb = new ExcelJS.Workbook(); wb.creator = 'Rashmi Metaliks'; return wb; };
// text starting with = + - @ is stored as a plain string by exceljs, so it is never run as a formula
export const buffer = (wb) => wb.xlsx.writeBuffer().then((b) => Buffer.from(b));

function table(ws, headers, rows, start = 1) {
  const h = ws.getRow(start);
  headers.forEach((c, i) => { const cell = h.getCell(i + 1); cell.value = c.h; cell.font = { bold: true }; cell.fill = grey; cell.border = box; cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' }; ws.getColumn(i + 1).width = c.w ?? 12; if (c.f) ws.getColumn(i + 1).numFmt = c.f; });
  rows.forEach((r, n) => headers.forEach((c, i) => { const v = c.v(r, n); ws.getRow(start + 1 + n).getCell(i + 1).value = v === undefined ? null : v; }));
  ws.views = [{ state: 'frozen', ySplit: start }];
}
export function simple(sheet, headers, rows) { const wb = book(); table(wb.addWorksheet(sheet), headers, rows); return wb; }

/** The sheet sales fills in for a new enquiry. readBoq finds the columns by these headings. */
export function enquiryTemplate() {
  const wb = book(), last = 1000, need = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC6E0B4' } };
  const cols = [['BOQ No', 10, '', 'The item number in the customer BOQ.', '1.1'], ['Description', 48, '', 'Must be filled. Item name, size and PN.', 'ALL FLANGED TEE 500 X 80 PN-16'], ['Qty', 9, '0', 'Must be filled. Whole number of pieces.', 2],
    ['Weight per pc (kg)', 13, '0.00', 'Leave empty to use the weight in the item list.', 278.5], ['Target NR (Rs/kg)', 13, '0.00', 'Leave empty to use the standard NR.', 152], ['Coating Name', 24, '', 'Leave empty to use the standard coating.', 'Bitumen'], ['Paint (Rs/MT)', 13, '0.00', 'Per MT, not per kg. Leave empty to use the standard paint. Enter 0 for no paint.', 3100]];
  const ws = wb.addWorksheet('Items'); table(ws, cols.map(([h, w, f]) => ({ h, w, f, v: () => null })), []); ws.getRow(1).height = 32;
  for (const c of ['B1', 'C1']) ws.getCell(c).fill = need;
  const rule = (col, type, operator, formulae, error) => ws.dataValidations.add(`${col}2:${col}${last}`, { type, operator, formulae, allowBlank: true, showErrorMessage: true, errorTitle: 'Check this value', error });
  rule('C', 'whole', 'greaterThan', [0], 'Quantity must be a whole number above 0.'); rule('D', 'decimal', 'greaterThan', [0], 'Weight must be a number above 0, in kg.');
  rule('E', 'decimal', 'between', [0.01, 10000], 'Target NR must be a number above 0, in Rs per kg.'); rule('G', 'decimal', 'between', [0, 100000], 'Paint must be a number from 0, in Rs per MT.');
  const help = wb.addWorksheet('How to fill'); table(help, [{ h: 'Column', w: 22, v: (c) => c[0] }, { h: 'What to enter', w: 74, v: (c) => c[3] }, { h: 'Example', w: 36, v: (c) => c[4] }], cols);
  help.getCell('A10').value = 'Fill in the Items sheet, one row per item, save it, then upload it on the New enquiry page.'; help.getCell('A10').font = { bold: true };
  return wb;
}
/** The quoted items, ready to be changed to what the customer ordered. readPo reads it back. */
export function poSheet(e, no, { params: p, lines, totals }) {
  const wb = book(), ws = wb.addWorksheet('PO'), cur = p.currency, top = 5, first = top + 1, last = top + lines.length + 200, N = '#,##0.00', edit = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC6E0B4' } };
  table(ws, [{ h: 'Line ID', w: 9, v: (l) => l.id }, { h: 'BOQ No', w: 10, v: (l, i) => l.boq_no ?? String(i + 1) }, { h: 'Description', w: 46, v: (l) => l.description }, { h: 'Quoted qty', w: 9, v: (l) => l.qty }, { h: 'PO qty', w: 9, v: (l) => l.qty },
    { h: 'Weight per pc (kg)', w: 12, f: N, v: (l) => l.weight }, { h: 'Coating Name', w: 24, v: (l) => l.coating }, { h: `Unit rate (${cur})`, w: 13, f: N, v: (l) => l.unit }, { h: `Amount (${cur})`, w: 15, f: N, v: () => null }], lines, top);
  ws.getRow(top).height = 32; for (const c of 'CEFGH') ws.getCell(c + top).fill = edit;
  for (let r = first; r <= last; r++) ws.getCell(`I${r}`).value = { formula: `IF(AND(ISNUMBER(E${r}),ISNUMBER(H${r})),E${r}*H${r},"")`, result: lines[r - first]?.amount ?? '' };
  for (let r = first; r < first + lines.length; r++) for (const c of 'AD') ws.getCell(c + r).font = { color: { argb: 'FF808080' } };
  ws.getCell('A1').value = `PO for quotation ${no}, ${e.customer}`; ws.getCell('A1').font = { bold: true, size: 13 };
  ws.getCell('A2').value = 'Change the green columns to match the customer PO. Enter PO qty 0 (or delete the row) if an item is not ordered.';
  ws.getCell('A3').value = 'Add new items in the empty rows below the list, with the Line ID left empty. Do not change the Line ID of the other rows.';
  ws.getCell('H1').value = 'Quoted total'; ws.getCell('I1').value = totals.amount; ws.getCell('H4').value = 'PO total'; ws.getCell('I4').value = { formula: `SUM(I${first}:I${last})`, result: totals.amount }; for (const c of ['H4', 'I4']) ws.getCell(c).font = { bold: true };
  const rule = (col, type, operator, formulae, error) => ws.dataValidations.add(`${col}${first}:${col}${last}`, { type, operator, formulae, allowBlank: true, showErrorMessage: true, errorTitle: 'Check this value', error });
  rule('E', 'whole', 'greaterThanOrEqual', [0], 'PO qty must be a whole number from 0.'); rule('F', 'decimal', 'greaterThan', [0], 'Weight must be a number above 0, in kg.'); rule('H', 'decimal', 'greaterThan', [0], 'Unit rate must be a number above 0.');
  return wb;
}
/** The pieces of one order that can be dispatched now; the plant fills in the last column. readDispatch reads it back. */
export function dispatchSheet(o, lines) {
  const wb = book(), ws = wb.addWorksheet('Dispatch'), top = 4, first = top + 1, end = top + lines.length, last = end + 100;
  table(ws, [{ h: 'Line ID', w: 9, v: (l) => l.id }, { h: 'Line', w: 6, v: (l) => l.line_no }, { h: 'Batch No', w: 14, v: (l) => l.batch_no }, { h: 'Material code', w: 18, v: (l) => l.material_code }, { h: 'Description', w: 46, v: (l) => l.description }, { h: 'Coating', w: 18, v: (l) => l.coating },
    { h: 'Weight per pc (kg)', w: 12, f: '#,##0.00', v: (l) => l.weight }, { h: 'Balance', w: 9, v: (l) => l.balance }, { h: 'Ready', w: 9, v: (l) => l.can }, { h: 'Dispatch qty', w: 12, v: () => null }], lines, top);
  ws.getRow(top).height = 32; ws.getCell(`J${top}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC6E0B4' } };
  ws.getCell('A1').value = `Dispatch for SAP order ${o.so_no ?? o.order_no}, ${o.customer}`; ws.getCell('A1').font = { bold: true, size: 13 };
  ws.getCell('A2').value = 'Fill the green Dispatch qty column only for the items that go first, save, then import the sheet on the Dispatch page. Leave the others empty.';
  ws.getCell('I1').value = 'Total pcs'; ws.getCell('J1').value = { formula: `SUM(J${first}:J${last})`, result: 0 }; for (const c of ['I1', 'J1']) ws.getCell(c).font = { bold: true };
  for (let r = first; r <= end; r++) ws.getCell(`J${r}`).dataValidation = { type: 'whole', operator: 'between', formulae: [0, lines[r - first].can], allowBlank: true, showErrorMessage: true, errorTitle: 'Check this value', error: `Only ${lines[r - first].can} pcs can go now.` };
  return wb;
}
export function quotationBook(e, q, priced, no) {
  const wb = book(), ws = wb.addWorksheet('Quotation', { pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.4, right: 0.4, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 } } });
  const { params: p, lines, totals } = priced, cur = p.currency;
  [3, 16.6, 42, 17, 11, 7, 8, 14, 15].forEach((w, i) => { ws.getColumn(i + 1).width = w; });
  const put = (a, v, o = {}) => { const c = ws.getCell(a); c.value = v; c.font = { name: 'Calibri', size: o.size ?? 11, bold: o.bold, color: o.color ? { argb: o.color } : undefined }; c.alignment = { horizontal: o.align, vertical: 'middle', wrapText: o.wrap }; if (o.fmt) c.numFmt = o.fmt; return c; };
  const merge = (r, v, o) => { ws.mergeCells(r); put(r.split(':')[0], v, o); };
  merge('B2:I2', 'QUOTATION', { bold: true, size: 14, align: 'center' });
  merge('C3:I3', 'RASHMI METALIKS LIMITED', { bold: true, size: 26, align: 'center', color: 'FF4D4D4D' }); ws.getRow(3).height = 36;
  merge('C4:I4', 'REGD. & CORPORATE OFFICE : PREMLATA BUILDING, 39, SHAKESPEARE SARANI', { size: 9, align: 'center' });
  merge('C5:I5', '6TH FLOOR, KOLKATA - 700 017, INDIA. TEL.: (033) 22894255/56, FAX: 2289-4254', { size: 9, align: 'center' });
  merge('C6:I6', 'Website : www.rashmigroup.com ● CIN No. - U27109WB2004PLC097737', { size: 9, align: 'center' });
  ws.addImage(wb.addImage({ buffer: fs.readFileSync(path.join(SEED_DIR, 'logo.jpeg')), extension: 'jpeg' }), { tl: { col: 1.1, row: 2.1 }, ext: { width: 112, height: 82 } });
  merge('B7:D7', `Quotation No. : ${no}`, { bold: true }); merge('E7:I7', `Date : ${dmy(q.quote_date)}`, { bold: true });
  merge('B8:D8', 'Customer Details', { bold: true, size: 10 }); merge('E8:I8', 'Other Details', { bold: true, size: 10 });
  merge('B9:D9', e.customer, { bold: true, size: 13 }); merge('B10:D10', e.place || '', { bold: true });
  merge('B11:D11', `Contact : ${e.contact || ''}`); merge('B12:D12', `Email ID : ${e.email || ''}`);
  [['Project', e.project], ['Incoterm', `${p.incoterm} ${p.port}`], ['Contact', e.sales_person], ['Email ID', e.sales_email]].forEach(([k, v], i) => { put(`E${9 + i}`, k); merge(`F${9 + i}:I${9 + i}`, `: ${v || ''}`, { bold: k === 'Incoterm' }); });
  merge('B13:I13', 'With reference to your inquiry, we are pleased to submit our offer as below:', { size: 10 });
  ['BOQ Item No.', 'Material Description', 'Standard & Coating', 'HSN Code', 'UOM', 'Qty', `Unit Rate (${cur})`, `Total Amount (${cur})`].forEach((h, i) => { const c = put(String.fromCharCode(66 + i) + 14, h, { bold: true, align: 'center', wrap: true, size: 10 }); c.fill = grey; c.border = box; });
  ws.getRow(14).height = 30;
  lines.forEach((l, i) => {
    const r = 15 + i;
    [l.boq_no ?? i + 1, l.description, `${p.standard} ${l.coating}`, l.hsn, 'Nos', l.qty, l.unit].forEach((v, k) => { const c = put(String.fromCharCode(66 + k) + r, v, { size: 10, align: k === 1 ? 'left' : k === 6 ? 'right' : 'center', fmt: k === 6 ? '#,##0.00' : undefined }); c.border = box; });
    const c = put(`I${r}`, { formula: `ROUND(G${r}*H${r},2)`, result: l.amount }, { size: 10, align: 'right', fmt: '#,##0.00' }); c.border = box;
  });
  const end = 14 + lines.length; let r = end + 1;
  merge(`B${r}:F${r}`, 'Total', { bold: true, size: 12, align: 'center' });
  put(`G${r}`, { formula: `SUM(G15:G${end})`, result: totals.qty }, { bold: true, align: 'center' }); put(`I${r}`, { formula: `SUM(I15:I${end})`, result: totals.amount }, { bold: true, align: 'right', fmt: '#,##0.00' });
  for (const c of 'BCDEFGHI') ws.getCell(c + r).border = box;
  merge(`B${++r}:I${r}`, `Total Amount in Words: ${priced.words}`, { bold: true, size: 10, wrap: true });
  merge(`B${++r}:I${r}`, 'Terms & Conditions :', { bold: true });
  for (const [k, v] of terms(priced)) { r++; put(`B${r}`, k, { size: 10 }); merge(`C${r}:I${r}`, `: ${v}`, { size: 10, wrap: true }); }
  merge(`B${++r}:I${r}`, 'We hope you will find our offer most suitable and will favour us with your valued order for our prompt action.', { size: 10 });
  r++; put(`B${r}`, 'GSTIN'); put(`C${r}`, ': 19AACCR7183E1Z6'); merge(`G${r}:I${r}`, 'For Rashmi Metaliks Limited', { bold: true, align: 'center' });
  r++; put(`B${r}`, 'PAN No'); put(`C${r}`, ': AACCR7183E'); r++; put(`B${r}`, 'CIN No'); put(`C${r}`, ': U27109WB2004PLC097737');
  r += 3; merge(`G${r}:I${r}`, 'Authorized Signatory', { align: 'center' });
  ws.pageSetup.printArea = `B2:I${r}`; ws.pageSetup.printTitlesRow = '14:14';
  return wb;
}
const BY = { Air: 'AIR', Water: 'SEA', Road: 'ROAD' };
export function terms({ params: p, totals }) {
  const t = p.terms, exp = p.currency !== 'INR';
  return [['Material & Acc.', t.material], ['Coating Spec.', t.coating], ['Machining & Drilling', t.drilling], ['Payment Term', t.payment],
    ['Delivery & Shipping', exp ? `${p.incoterm} ${p.port} via ${BY[p.mode ?? 'Water']} (Loading ${(p.mode ?? 'Water') === 'Water' ? 'Port' : 'Point'}: ${t.loadingPort}).` : `${p.incoterm} ${p.port}${p.mode ? ` via ${BY[p.mode]}` : ''}.`],
    exp ? ['Estimated Volume', `Approx. ${totals.containers} x 20ft containers.`] : ['Taxes', p.gstPct ? `Rates include GST @ ${p.gstPct}%.` : 'GST extra as applicable.']];
}

/** Cost sheet with live formulas in the same columns as the existing one, plus the two price workings. */
export function costBook(e, priced) {
  const wb = book(), ws = wb.addWorksheet('Cost Sheet'), { params: p, lines, totals: t } = priced, n = lines.length, last = 3 + n, T = last + 2;
  ws.getCell('A1').value = 'DI - FITTINGS ITEMS'; ws.getCell('I1').value = 'Excg Rate'; ws.getCell('I2').value = p.fx; ws.getCell('J1').value = 'FOB CALCULATION'; ws.getCell('J2').value = p.fobMarkup; ws.getCell('K2').value = 'Mark-up'; ws.getCell('L1').value = 'CIF CALCULATION';
  const f = (formula, result) => ({ formula, result }), frt = `$K$${T + 3}`, exp = p.currency !== 'INR';
  const H = ['Sl No.', 'DN', 'Material Description', 'Qty in Pcs', 'Weight /Pcs', 'Total Weight (Kg)', 'Unit Cost / PCS', 'Total Cost (INR)', `Cost ${p.currency} Per Pcs`, `FOB ${p.currency}/ PCS`, `Total Value in ${p.currency}`, 'Weight %', `Freight / line in ${p.currency}`, `Rate / pcs in ${p.currency}`, `Total Value in ${p.currency}`, 'Price/Kg in INR'];
  H.forEach((h, i) => { const c = ws.getRow(3).getCell(i + 1); c.value = h; c.font = { bold: true }; c.fill = grey; c.border = box; c.alignment = { wrapText: true, horizontal: 'center', vertical: 'middle' }; ws.getColumn(i + 1).width = i === 2 ? 44 : 12; });
  lines.forEach((l, i) => {
    const r = 4 + i, w = l.weight ?? 0;
    ws.getRow(r).values = [i + 1, l.dn, l.description, l.qty, w, f(`D${r}*E${r}`, l.qty * w), l.rate, f(`G${r}*D${r}`, l.rate * l.qty), exp ? f(`ROUND(H${r}/$D${r}/$I$2,2)`, l.unitCost) : f(`G${r}`, l.unitCost), f(`I${r}*$J$2`, l.fob), f(`J${r}*D${r}`, l.fobValue),
      f(`F${r}/$F$${T}`, t.weight ? l.qty * w / t.weight : 0), f(`L${r}*${frt}`, l.freight), f(`ROUND((M${r}+K${r})/D${r},2)`, l.unit), f(`N${r}*D${r}`, l.amount), w ? f(`(N${r}*$I$2)/E${r}`, l.perKg) : null];
  });
  ws.getCell(`C${T}`).value = 'TOTAL';
  for (const [c, v] of [['D', t.qty], ['F', t.weight], ['H', t.inr], ['K', t.fob], ['M', t.freight], ['O', t.amount]]) { ws.getCell(c + T).value = f(`SUM(${c}4:${c}${last})`, v); ws.getCell(c + T).font = { bold: true }; }
  ws.getCell(`P${T}`).value = f(`O${T}/F${T}*$I$2`, t.perKg);
  ws.getCell(`A${T + 2}`).value = `Packed weight MT (+${p.packAllowancePct}%)`; ws.getCell(`F${T + 2}`).value = f(`F${T}/1000*${1 + p.packAllowancePct / 100}`, t.packedMt);
  ws.getCell(`A${T + 3}`).value = `Freight per container ${p.incoterm} ${p.port}${p.mode ? `, by ${p.mode.toLowerCase()}` : ''}`; ws.getCell(`D${T + 3}`).value = t.containers; ws.getCell(`E${T + 3}`).value = 'containers x'; ws.getCell(`F${T + 3}`).value = t.freight ? freightRate(p) ?? p.freightPerContainer : 0; if (t.freight && p.extraCharges) { ws.getCell(`H${T + 3}`).value = 'Extra charges'; ws.getCell(`I${T + 3}`).value = p.extraCharges; } ws.getCell(`J${T + 3}`).value = 'Freight total'; ws.getCell(`K${T + 3}`).value = f(`F${T + 3}*D${T + 3}+I${T + 3}`, t.freight);
  ws.getCell(`N${T + 3}`).value = 'Value in INR'; ws.getCell(`O${T + 3}`).value = f(`O${T}*$I$2`, t.amountInr);
  for (const c of 'FHIJKMNOP') ws.getColumn(c).numFmt = '#,##0.00'; ws.getColumn('L').numFmt = '0.00%'; ws.views = [{ state: 'frozen', ySplit: 3, xSplit: 3 }];
  const N = '#,##0.00', g = (k) => (l) => l.pw?.[k], base = [{ h: 'Item Description', w: 44, v: (l) => l.description }, { h: 'Qty', w: 7, v: (l) => l.qty }, { h: 'Weight/Pc kg', v: (l) => l.weight }];
  const tail = [{ h: 'Basic Rate', f: N, v: g('basic') }, { h: 'TPI', f: N, v: g('tpi') }, { h: 'Transport', f: N, v: g('transport') }, { h: 'GST', f: N, v: g('gst') }, { h: 'Rate per Pc', f: N, v: (l) => l.rate }, { h: 'Total INR', w: 14, f: N, v: (l) => l.rate * l.qty }, { h: 'NR Rs/kg', f: N, v: (l) => l.nr_kg }];
  table(wb.addWorksheet('Fittings PWS'), [...base, { h: 'Extra cost', f: N, v: g('extra') }, { h: 'Packing', f: N, v: g('packing') }, { h: 'Gasket', f: N, v: g('gasket') }, { h: 'Paint', f: N, v: g('coating') }, ...tail], lines.filter((l) => l.kind === 'fitting'));
  table(wb.addWorksheet('Pipe PWS'), [...base, { h: 'Barrel kg', f: N, v: g('barrelKg') }, { h: 'Flange kg', f: N, v: g('flangeKg') }, { h: 'Cost per Pc', f: N, v: g('cost') }, { h: 'NR ÷ cost', f: '0.000', v: g('factor') }, { h: 'Paint', f: N, v: g('coating') }, ...tail], lines.filter((l) => l.kind === 'pipe'));
  return wb;
}

export function plantSheet(rows, mine) {
  const cols = PLANT_COLS.filter(([, type]) => mine(type));
  const heads = [{ h: 'Line ID', w: 9, v: (l) => l.id }, { h: 'SO No', w: 13, v: (l) => l.so_no ?? l.order_no }, { h: 'Line', w: 6, v: (l) => l.line_no }, { h: 'Batch No', w: 13, v: (l) => l.batch_no }, { h: 'Customer', w: 24, v: (l) => l.customer }, { h: 'Material description', w: 42, v: (l) => l.description }, { h: 'Balance', w: 9, v: (l) => l.balance }, { h: 'In process', w: 9, v: (l) => l.process }, { h: 'Awaiting insp.', w: 10, v: (l) => l.awaiting }, { h: 'In re-process', w: 10, v: (l) => l.rework },
    ...cols.map(([h]) => ({ h, w: 12, v: () => null })), { h: 'Remark', w: 24, v: () => null }];
  const wb = simple('Plant entry', heads, rows), ws = wb.worksheets[0];
  ws.views = [{ state: 'frozen', ySplit: 1, xSplit: 6 }]; ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: heads.length } };
  for (let c = 11; c <= 10 + cols.length; c++) ws.getRow(1).getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
  return wb;
}
