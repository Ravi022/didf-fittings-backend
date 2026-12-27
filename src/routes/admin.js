import { Router } from 'express';
import { enqueueImport, enqueueUpload, importStatus } from '../imports.js';
import { prepareUpload } from '../storage.js';
import { all, get, run, bad, HttpError, audit, setting, DEFAULT_SETTINGS } from '../db.js';
import { allow, hash, listUsers, lookUp, seal, setPassword } from '../auth.js';
import { parseItem } from '../parse.js';
import { cleanParams, upload } from './sales.js';

const r = Router();
const MASTERS = { gasket_rates: { keys: ['dn'], vals: ['rate'] }, categories: { keys: ['name'], vals: ['main_gaskets', 'branch_gaskets', 'cost_per_kg'] }, barrels: { keys: ['class', 'dn'], vals: ['rate', 'kg_m', 'gasket_pct'] }, process_costs: { keys: ['process', 'dn'], vals: ['cost'] }, flange_weights: { keys: ['dn', 'pn'], vals: ['kg'] } };

r.get('/masters', allow('pricing'), (_q, res) => res.json({ ...Object.fromEntries(Object.keys(MASTERS).map((t) => [t, all(`SELECT * FROM ${t} ORDER BY ${MASTERS[t].keys.join(',')}`)])), settings: Object.fromEntries(Object.keys(DEFAULT_SETTINGS).map((k) => [k, setting(k)])), items: get('SELECT COUNT(*) n, SUM(weight IS NULL) missing FROM items') }));
r.put('/masters/:table', allow('pricing'), (req, res) => {
  const m = MASTERS[req.params.table]; if (!m) throw new HttpError(404, 'Unknown rate table');
  const b = req.body, row = {};
  for (const k of m.keys) { const v = ['name', 'class', 'process'].includes(k) ? String(b[k] ?? '').trim().toUpperCase() : Number(b[k]); if (!v) throw bad(`Enter ${k}`); row[k] = v; }
  for (const k of m.vals) { const n = Number(b[k]); if (b[k] === '' || b[k] == null || !(n >= 0 && n < 1e8)) throw bad(`Enter a number for ${k}`); row[k] = n; }
  if (req.params.table === 'categories') { const p = parseItem(`${row.name} 100`); row.name = get('SELECT name FROM categories WHERE UPPER(name)=?', row.name)?.name ?? p.category; }
  const k = Object.keys(row);
  run(`INSERT INTO ${req.params.table}(${k.join(',')}) VALUES(${k.map(() => '?').join(',')}) ON CONFLICT(${m.keys.join(',')}) DO UPDATE SET ${m.vals.map((v) => `${v}=excluded.${v}`).join(',')}`, ...Object.values(row));
  audit(req.user, `Changed ${req.params.table.replace('_', ' ')}: ${m.keys.map((x) => row[x]).join(' ')}`, 'master', null); res.json({ ok: true });
});
r.put('/settings/:key', allow(), (req, res) => {
  const k = req.params.key; if (!(k in DEFAULT_SETTINGS)) throw new HttpError(404, 'Unknown setting');
  let v;
  if (k === 'guideline') { v = Object.fromEntries(Object.keys(DEFAULT_SETTINGS.guideline).map((x) => [x, Number(req.body[x])])); if (Object.values(v).some((n) => !(n > 0))) throw bad('Enter numbers above 0'); }
  else if (k === 'terms') v = cleanParams({ terms: setting('terms') }, { terms: req.body }).terms;
  else v = Object.fromEntries(Object.entries(cleanParams(setting(k), req.body)).filter(([x]) => x in DEFAULT_SETTINGS[k]));
  run('INSERT INTO settings VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value', k, JSON.stringify(v)); audit(req.user, `Changed ${k} defaults`, 'setting', null); res.json({ ok: true });
});
r.get('/items', allow('pricing'), (req, res) => { const t = String(req.query.q ?? '').trim().split(/\s+/).filter(Boolean).slice(0, 8); res.json(all(`SELECT * FROM items ${t.length ? 'WHERE ' + t.map(() => "(description||' '||COALESCE(code,'')) LIKE ?").join(' AND ') : ''} ORDER BY weight IS NOT NULL, id LIMIT 60`, ...t.map((x) => `%${x}%`))); });
r.put('/items', allow('pricing'), (req, res) => {
  const d = String(req.body.description ?? '').replace(/\s+/g, ' ').trim(), w = Number(req.body.weight); if (!d) throw bad('Enter the description'); if (!(w > 0)) throw bad('Enter the weight per piece');
  run('INSERT INTO items(code,description,match_key,weight) VALUES(?,?,?,?) ON CONFLICT(description) DO UPDATE SET weight=excluded.weight, code=COALESCE(excluded.code,code)', String(req.body.code ?? '').trim() || null, d, parseItem(d).key, w); audit(req.user, `Set weight: ${d}`, 'item', null); res.json({ ok: true });
});
r.post('/import/order-file/upload', allow(), async (req, res) => {
  res.json(await prepareUpload(req.user.id, req.body.size));
});
r.post('/import/order-file', allow(), upload.single('file'), async (req, res) => {
  if (req.is('application/json')) {
    const jobId = enqueueUpload(req.body.uploadId, req.body.commit === true, req.user);
    return res.status(202).json({ jobId });
  }
  if (!req.file) throw bad('Choose the Order & Idle workbook');
  const jobId = await enqueueImport(req.file.buffer, req.body.commit === '1', req.user);
  res.status(202).json({ jobId });
});
r.get('/import/order-file/:id', allow(), (req, res) => {
  res.json(importStatus(req.params.id, req.user.id));
});

r.get('/users', allow(), (_q, res) => res.json(listUsers()));
r.post('/users', allow(), (req, res) => {
  const b = req.body, u = String(b.username ?? '').trim().toLowerCase(); if (!/^[a-z0-9._-]{2,40}$/.test(u)) throw bad('Username: 2 to 40 letters, numbers, dot, dash or underscore'); if (!String(b.name ?? '').trim()) throw bad('Enter the name'); if (!['sales', 'pricing', 'plant', 'inspection', 'admin'].includes(b.role)) throw bad('Choose a role'); if (String(b.password ?? '').length < 8) throw bad('Use at least 8 characters for the password');
  if (get('SELECT 1 x FROM users WHERE username=?', u)) throw new HttpError(409, 'That username is taken');
  run('INSERT INTO users(username,name,role,pass,sealed) VALUES(?,?,?,?,?)', u, b.name.trim(), b.role, hash(String(b.password)), seal(String(b.password))); audit(req.user, `Added user ${u}`, 'user', null); res.status(201).json({ ok: true });
});
// POST, and never part of the user list: each look-up is one deliberate step and is recorded.
r.post('/users/:id/password', allow(), (req, res) => {
  const u = get('SELECT * FROM users WHERE id=?', req.params.id); if (!u) throw new HttpError(404, 'User not found');
  const password = lookUp(u); if (password == null) throw new HttpError(409, 'This password was set before viewing was added. Set a new one to see it here.');
  audit(req.user, `Viewed the password of ${u.username}`, 'user', null); res.json({ password });
});
r.patch('/users/:id', allow(), (req, res) => {
  const u = get('SELECT * FROM users WHERE id=?', req.params.id); if (!u) throw new HttpError(404, 'User not found');
  if ('active' in req.body) { if (u.id === req.user.id) throw bad('You cannot switch off your own login'); run('UPDATE users SET active=? WHERE id=?', req.body.active ? 1 : 0, u.id); run('DELETE FROM sessions WHERE user_id=?', u.id); }
  if (req.body.password) setPassword(u.id, req.body.password, u.id === req.user.id ? req : null);
  audit(req.user, req.body.password ? `Set a new password for ${u.username}` : `Switched ${req.body.active ? 'on' : 'off'} the login ${u.username}`, 'user', null); res.json({ ok: true });
});
export default r;
