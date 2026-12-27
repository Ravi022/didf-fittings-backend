import ExcelJS from 'exceljs';
import fs from 'node:fs';
import { all, get, run, tx, bad, today } from '../db.js';
import { parseItem } from '../parse.js';
import { itemNumber } from '../quote.js';

export const val = (v) => {
  if (v == null) return null;
  if (v instanceof Date) return v.toISOString().slice(0, 10);
  if (typeof v === 'object') {
    if (v.richText) return v.richText.map((t) => t.text).join('');
    if ('result' in v) return val(v.result);
    if (v.error || 'formula' in v || 'sharedFormula' in v) return null;
    if (v.text != null) return val(v.text);
    return null;
  }
  return typeof v === 'string' ? v.trim() : v;
};
const num = (v) => { const n = Number(val(v)); return Number.isFinite(n) ? n : 0; };
const str = (v) => { const s = val(v); return s == null || s === '' || s === 0 || String(s).startsWith('#') ? null : String(s); };

const UNREADABLE = 'This file could not be read. It may be damaged or only partly copied. Open it in Excel, save it as .xlsx and try again.';
/** An .xlsx is a zip whose index sits at the end. The streaming reader waits forever on a cut-off file, so check first. */
export function checkWhole(buf) {
  const at = buf.lastIndexOf('PK\x05\x06', undefined, 'latin1');
  if (at < 0 || at + 22 > buf.length) throw bad(UNREADABLE);
  const size = buf.readUInt32LE(at + 12), start = buf.readUInt32LE(at + 16);
  if (start !== 0xffffffff && (start + size > at || buf.readUInt32LE(start) !== 0x02014b50)) throw bad(UNREADABLE);
}

async function firstSheet(buffer) {
  const wb = new ExcelJS.Workbook();
  try { await wb.xlsx.load(buffer); } catch { throw bad(UNREADABLE); }
  return wb.worksheets.filter((w) => w.state === 'visible');
}

/** Customer BOQ in any layout: finds the header row, then the description and quantity columns. */
export async function readBoq(buffer) {
  let empty = false;
  for (const ws of await firstSheet(buffer)) {
    let cols = null, head = 0;
    for (let r = 1; r <= Math.min(ws.rowCount, 60) && !cols; r++) {
      const h = {};
      ws.getRow(r).eachCell((c, i) => { const t = val(c.value); if (typeof t === 'string') h[i] = t.toLowerCase(); });
      const find = (re) => Number(Object.entries(h).find(([, t]) => re.test(t))?.[0]) || null;
      const desc = find(/description|particular/) ?? find(/material|item name|^item$/), qty = find(/qty|quantity|nos\b/);
      if (desc && qty && desc !== qty) { cols = { desc, qty, boq: find(/boq|item no|^s[lr]?\.? ?no|sr\.? no/), weight: find(/(weight|wt).*(pc|pcs|piece)|unit w/), nr: find(/target.*\bnr\b|\bnr\b.*(rs|inr).*kg|net reali[sz]/), coating: find(/^coating( name)?\W*$/), paint: find(/paint.*\b(mt|ton|tonne)\b/) }; head = r; }
    }
    if (!cols) continue;
    const lines = [], skipped = [], warnings = [], ours = cols.nr && cols.paint; // our own template: every filled row is meant as an item
    for (let r = head + 1; r <= ws.rowCount; r++) {
      const cell = (i) => { const c = ws.getRow(r).getCell(i); return c.isMerged && c.master !== c ? null : val(c.value); };
      const description = ours && cell(cols.desc) != null ? String(cell(cols.desc)) : cell(cols.desc), qty = Number(cell(cols.qty));
      if (typeof description !== 'string' || description.length < 3) { if (ours && Object.values(cols).some((c) => c && cell(c) != null && cell(c) !== '')) skipped.push(`Row ${r}: no description`); continue; }
      if (/^(grand )?total/i.test(description)) continue;
      // footer lines such as "Approx Container 3": no size in the text, so not an item
      if (!/\d/.test(description) && /^(sub|net|approx|container|freight|sea freight|ocean freight|insurance|packing charge|gst|igst|remark|note)/i.test(description)) { if (cell(cols.qty) != null) skipped.push(`Row ${r}: ${description} (not an item)`); continue; }
      const boq = cols.boq && cols.boq !== cols.desc ? cell(cols.boq) : null;
      if (!(qty > 0) || !Number.isInteger(qty)) { if (cell(cols.qty) != null || ours) skipped.push(`Row ${r}: ${description} (quantity ${cell(cols.qty) == null ? 'is empty' : `"${cell(cols.qty)}"`})`); continue; }
      const extra = (k, col) => {
        const v = col ? cell(col) : null; if (v == null || v === '' || (Number(v) === 0 && k !== 'paint_mt')) return null;
        try { return itemNumber(k, typeof v === 'string' ? v.replace(/,/g, '') : v); } catch (e) { warnings.push(`Row ${r}: ${description}: "${v}" was not used. ${e.message}`); return null; }
      };
      const coating = cols.coating ? cell(cols.coating) : null;
      lines.push({ boq_no: boq == null ? null : String(boq), description, qty, weight: extra('weight', cols.weight), target_nr: extra('target_nr', cols.nr), coating: coating == null || coating === '' ? null : String(coating), paint_mt: extra('paint_mt', cols.paint) });
    }
    if (lines.length || (ours && skipped.length)) return { lines, skipped, warnings };
    empty = true;
  }
  if (empty) throw bad('No items found below the headings. Fill in a Description and a Qty for each item.');
  throw bad('No item table found. The sheet needs a header row with a Description column and a Qty column.');
}

/** Pasted text: "description <tab> qty", or "qty x description", or description followed by a quantity in Nos. */
export function readText(text) {
  const lines = [], skipped = [];
  for (const raw of String(text).split(/\r?\n/)) {
    const t = raw.trim(); if (!t) continue;
    const cells = t.split(/\t|\s*[;|]\s*/).map((s) => s.trim()).filter(Boolean);
    if (cells.length > 1) {
      const qi = cells.findLastIndex((c) => /^\d+$/.test(c)), di = cells.findIndex((c) => /[A-Za-z]{3}/.test(c));
      if (qi >= 0 && di >= 0 && qi !== di) { lines.push({ boq_no: di > 0 ? cells[0] : null, description: cells[di], qty: Number(cells[qi]) }); continue; }
    }
    const m = t.match(/^(.*\S)\s*[-–,=:]\s*(\d+)\s*(?:nos?|pcs?|ea)?\.?$/i) ?? t.match(/^(.*\S)\s+(\d+)\s*(?:nos?|pcs?|ea)\.?$/i);
    if (m && /[A-Za-z]{3}/.test(m[1]) && !/\bPN$/i.test(m[1])) lines.push({ boq_no: null, description: m[1], qty: Number(m[2]) }); else skipped.push(t);
  }
  return { lines, skipped };
}

/** The daily "Order & Idle File": loads the weight master and the live order book as opening balances. */
function insertRows(target, rows, suffix = '') {
  if (!rows.length) return;
  const tuple = '(' + rows[0].map(() => '?').join(',') + ')';
  for (let offset = 0; offset < rows.length; offset += 64) {
    const batch = rows.slice(offset, offset + 64);
    run('INSERT INTO ' + target + ' VALUES ' + batch.map(() => tuple).join(',') + ' ' + suffix, ...batch.flat());
  }
}

async function* orderSheets(file) {
  const bytes = fs.readFileSync(file);
  checkWhole(bytes);
  // The streaming reader can emit small worksheets before reading their names.
  if (bytes.length < 256 * 1024) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(bytes);
    for (const sheet of workbook.worksheets) {
      yield { name: sheet.name, *[Symbol.iterator]() {
        for (let i = 1; i <= sheet.rowCount; i++) yield sheet.getRow(i);
      } };
    }
    return;
  }
  yield* new ExcelJS.stream.xlsx.WorkbookReader(file, { worksheets: 'emit', sharedStrings: 'cache', styles: 'cache', hyperlinks: 'ignore' });
}

export async function importOrderFile(file, { commit = true, onSaved } = {}) {
  const items = new Map(), rows = [];
  let head = null, sawSummary = false;
  try {
    for await (const ws of orderSheets(file)) {
      if (ws.name === 'Summary') {
        sawSummary = true;
        for await (const row of ws) {
          const v = row.values;
          if (row.number === 3) { head = v.map((x) => String(val(x) ?? '').replace(/\s+/g, ' ')); continue; }
          if (row.number > 3) rows.push([row.number, v]);
        }
      } else if (ws.name === 'Wt. List') {
        for await (const row of ws) {
          const v = row.values;
          if (row.number === 1) continue;
          const d = str(v[2]); if (!d) continue;
          const desc = d.replace(/\s+/g, ' ');
          if (!items.has(desc) || !items.get(desc).weight) items.set(desc, { code: str(v[1]), weight: num(v[11]) || null, unit: str(v[9]) });
        }
      } else for await (const _ of ws) break;
    }
  } catch (e) { throw bad(`This file could not be read as the Order & Idle workbook (${e.message}).`); }
  if (!sawSummary || !head) throw bad('This workbook has no "Summary" sheet with headings in row 3.');

  const nth = (name, n = 1) => { let i = -1; while (n--) { i = head.indexOf(name, i + 1); if (i < 0) throw bad(`Column "${name}" is missing from the Summary sheet.`); } return i; };
  const C = {
    batch: nth('Batch No'), so: nth('Sales Order No'), line: nth('Line No'), code: nth('Material Code'), desc: nth('Material Description'), unit: nth('Unit', 2), sales: nth('Sales'),
    qty: nth('Total Order pcs'), disp: nth('Total Dispatch'), short: nth('Short Closed'), finish: nth('Finish', 2), process: nth('Process'), coating: nth('Coating'), created: nth('Doc Created Date'),
    wt: nth('Wt./Pcs'), cust: nth('Customer Name'), country: nth('Country'), agency: nth('INSPECTION AGENCY'), po: nth('PO No.'), poDate: nth('PO Date'), inco: nth('IncoTerms'), rate: nth('Rate/Pcs'), person: nth('Sales Person')
  };
  const orders = new Map(), warnings = [], noCustomer = new Map();
  let lines = 0;
  for (const [n, v] of rows) {
    const desc = str(v[C.desc]);
    if (!desc || desc === '**') continue;
    let cust = str(v[C.cust]);
    if (!cust) {
      if (![C.qty, C.finish, C.process].some((i) => num(v[i]))) continue;
      cust = 'CUSTOMER NOT SET';
      noCustomer.set(str(v[C.so]) ?? str(v[C.po]) ?? 'no SO or PO', (noCustomer.get(str(v[C.so]) ?? str(v[C.po]) ?? 'no SO or PO') ?? 0) + 1);
    }
    const idle = /idle/i.test(str(v[C.sales]) ?? '');
    const q = { qty: num(v[C.qty]), disp: num(v[C.disp]), short: num(v[C.short]), finish: num(v[C.finish]), process: num(v[C.process]) };
    if (q.finish < 0 || q.process < 0) { warnings.push(`Row ${n}: ${desc} has ${q.finish < 0 ? `finish ${q.finish}` : `process ${q.process}`}; loaded as 0`); q.finish = Math.max(0, q.finish); q.process = Math.max(0, q.process); }
    if (idle && !q.finish && !q.process) continue;
    if (q.disp + q.short > q.qty && !idle) warnings.push(`Row ${n}: ${desc} dispatched ${q.disp} + short closed ${q.short} is more than ordered ${q.qty}`);
    const so = str(v[C.so]), po = str(v[C.po]);
    const key = idle ? 'IDLE' : [so ?? 'none', cust, so ? '' : po].join('|');
    if (!orders.has(key)) orders.set(key, {
      idle, so: idle ? null : so, po, cust: idle ? 'Idle stock' : cust, country: str(v[C.country]), poDate: str(v[C.poDate])?.match(/^\d{4}-\d\d-\d\d$/)?.[0] ?? null,
      market: /export/i.test(str(v[C.sales]) ?? '') ? 'EXPORT' : 'DOMESTIC', inco: str(v[C.inco])?.match(/\( ?(\w+) ?\)/)?.[1] ?? null, person: str(v[C.person]), agency: null, lines: []
    });
    const o = orders.get(key);
    o.agency ??= str(v[C.agency]);
    o.lines.push({ ...q, batch: str(v[C.batch]), line: num(v[C.line]) || null, code: str(v[C.code]), desc: desc.replace(/\s+/g, ' '), unit: str(v[C.unit]), coating: str(v[C.coating]), wt: num(v[C.wt]) || items.get(desc.replace(/\s+/g, ' '))?.weight || 0, rate: num(v[C.rate]) || null });
    lines++;
  }
  for (const [k, n] of noCustomer) warnings.unshift(`${k}: ${n} lines have no customer name; loaded as "CUSTOMER NOT SET". Open the order to fill it in`);
  const report = { items: items.size, orders: [...orders.values()].filter((o) => !o.idle).length, lines, idleLines: orders.get('IDLE')?.lines.length ?? 0, warnings };
  if (!commit) return report;
  tx(() => {
    const used = get(`SELECT COUNT(*) n FROM events e JOIN order_lines l ON l.id=e.line_id JOIN orders o ON o.id=l.order_id WHERE o.source='import'`).n
      + get(`SELECT COUNT(*) n FROM dispatches d JOIN orders o ON o.id=d.order_id WHERE o.source='import'`).n;
    if (used) throw bad('Plant entries have already been made against the imported orders, so the order book cannot be replaced. From here on, record movements in the app.');
    const live = all("SELECT so_no,customer,live_at FROM orders WHERE source='import' AND live_at IS NOT NULL"), liveItems = all("SELECT o.so_no,o.customer,l.line_no,l.description,l.item_live FROM order_lines l JOIN orders o ON o.id=l.order_id WHERE o.source='import' AND l.item_live IS NOT NULL");
    run("DELETE FROM orders WHERE source='import'");
    const weights = Array.from(items, ([description, item]) =>
      [item.code, description, parseItem(description).key, item.weight, item.unit]);
    insertRows('items(code,description,match_key,weight,unit)', weights,
      'ON CONFLICT(description) DO UPDATE SET code=excluded.code,match_key=excluded.match_key,weight=COALESCE(excluded.weight,weight),unit=excluded.unit');

    let n = 0;
    const headers = [];
    for (const order of orders.values()) {
      order.number = order.idle ? 'IDLE' : 'OB-' + String(++n).padStart(3, '0');
      headers.push([order.number, order.idle ? 'idle' : 'order', 'import', 'raised', order.so,
        order.po, order.poDate, order.cust, order.country, order.market, order.inco, order.person, order.agency, today()]);
    }
    insertRows('orders(order_no,kind,source,status,so_no,po_no,po_date,customer,country,market,incoterm,sales_person,inspection_agency,raised_at)', headers);
    const ids = new Map(all("SELECT id,order_no FROM orders WHERE source='import'").map(row => [row.order_no, row.id]));
    const details = [];
    for (const order of orders.values()) {
      const id = ids.get(order.number);
      for (const l of order.lines) {
        details.push([id, l.line, l.batch, l.code, l.desc, l.unit, l.coating, l.qty, l.wt, l.rate, l.disp, l.finish, l.process, l.short]);
      }
    }
    insertRows('order_lines(order_id,line_no,batch_no,material_code,description,unit,coating,qty,weight,rate,open_dispatch,open_finish,open_process,open_short)', details);
    for (const o of live) run("UPDATE orders SET live_at=? WHERE source='import' AND so_no=? AND customer=?", o.live_at, o.so_no, o.customer);
    for (const l of liveItems) run("UPDATE order_lines SET item_live=? WHERE line_no IS ? AND description=? AND order_id IN (SELECT id FROM orders WHERE source='import' AND so_no IS ? AND customer=?)", l.item_live, l.line_no, l.description, l.so_no, l.customer);
    onSaved?.(report);
  });
  return report;
}

/** The dispatch sheet downloaded for an order, or any list with an item column and a dispatch qty column. */
export async function readDispatch(buffer) {
  for (const ws of await firstSheet(buffer)) {
    let head = null, hr = 0, qty = null;
    for (let r = 1; r <= 15 && !head; r++) { const m = {}; ws.getRow(r).eachCell((c, i) => { m[String(val(c.value) ?? '').toLowerCase().replace(/\s*\(.*/, '').trim()] = i; }); qty = m['dispatch qty'] ?? m.qty ?? m.quantity; if (qty && (m['line id'] || m['batch no'] || m['material code'] || m.description)) { head = m; hr = r; } }
    if (!head) continue;
    const out = [];
    for (let r = hr + 1; r <= ws.rowCount; r++) {
      const cell = (h) => (head[h] ? val(ws.getRow(r).getCell(head[h]).value) : null);
      const x = { row: r, id: cell('line id'), batch: cell('batch no'), code: cell('material code'), description: cell('description'), qty: val(ws.getRow(r).getCell(qty).value) };
      if (['id', 'batch', 'code', 'description'].some((k) => x[k] != null && x[k] !== '')) out.push(x);
    }
    if (!out.some((x) => x.qty != null && x.qty !== '' && x.qty !== 0)) throw bad('No dispatch qty is filled in on this sheet.');
    return out;
  }
  throw bad('This is not the dispatch sheet. Download the template for this order and fill it in.');
}

/** The PO sheet downloaded from the quotation, after it was edited to match the customer's PO. */
export async function readPo(buffer) {
  for (const ws of await firstSheet(buffer)) {
    let head = null, hr = 0;
    for (let r = 1; r <= 10 && !head; r++) { const m = {}; ws.getRow(r).eachCell((c, i) => { m[String(val(c.value) ?? '').toLowerCase().replace(/\s*\(.*/, '')] = i; }); if (m['line id'] && m['po qty'] && m.description && m['unit rate']) { head = m; hr = r; } }
    if (!head) continue;
    const out = [];
    for (let r = hr + 1; r <= ws.rowCount; r++) {
      const cell = (h) => (head[h] ? val(ws.getRow(r).getCell(head[h]).value) : null);
      const x = { row: r, id: cell('line id'), boq_no: cell('boq no'), description: cell('description'), qty: cell('po qty'), weight: cell('weight per pc'), coating: cell('coating name'), rate: cell('unit rate') };
      if (['id', 'description', 'qty', 'weight', 'rate'].some((k) => x[k] != null && x[k] !== '')) out.push(x);
    }
    if (!out.length) throw bad('The sheet has no items.');
    return out;
  }
  throw bad('This is not the PO sheet. Download the sheet from this window, edit it and import it again.');
}

export const PLANT_COLS = [['Casting', 'cast'], ['Casting rejection', 'reject'], ['Finish', 'finish'], ['Inspection accepted', 'accept'], ['Inspection rejected', 'insp_reject'], ['Re-process OK', 'rework_ok'], ['Re-process scrap', 'rework_scrap']];

export async function readPlantSheet(buffer) {
  const [ws] = await firstSheet(buffer);
  if (!ws) throw bad('The workbook has no visible sheet.');
  let head = null, hr = 0;
  for (let r = 1; r <= 10 && !head; r++) {
    const m = {}; ws.getRow(r).eachCell((c, i) => { m[String(val(c.value) ?? '').toLowerCase()] = i; });
    if (m['line id'] || m['batch no']) { head = m; hr = r; }
  }
  if (!head || !PLANT_COLS.some(([h]) => head[h.toLowerCase()])) throw bad('This is not the plant entry sheet. Download the sheet from this page and fill it in.');
  const entries = [], errors = [];
  for (let r = hr + 1; r <= ws.rowCount; r++) {
    const cell = (h) => head[h] ? val(ws.getRow(r).getCell(head[h]).value) : null;
    const filled = PLANT_COLS.map(([h, type]) => [h, type, cell(h.toLowerCase())]).filter(([, , q]) => q != null && q !== '' && q !== 0);
    if (!filled.length) continue;
    const id = Number(cell('line id')), batch = cell('batch no');
    let line = id ? get('SELECT id FROM order_lines WHERE id=?', id) : null;
    if (line && batch && get('SELECT batch_no FROM order_lines WHERE id=?', id).batch_no !== String(batch)) line = null;
    if (!line && batch) { const m = all('SELECT id FROM order_lines WHERE batch_no=?', String(batch)); if (m.length === 1) line = m[0]; else if (m.length > 1) { errors.push(`Row ${r}: batch ${batch} is on ${m.length} lines; use the Line ID`); continue; } }
    if (!line) { errors.push(`Row ${r}: line ${id || batch || '(blank)'} was not found`); continue; }
    for (const [h, type, q] of filled) {
      if (!(Number(q) > 0) || !Number.isInteger(Number(q))) errors.push(`Row ${r}: ${h} "${q}" is not a whole number`);
      else entries.push({ row: r, line_id: line.id, type, qty: Number(q), remark: str(cell('remark')) });
    }
  }
  return { entries, errors };
}
