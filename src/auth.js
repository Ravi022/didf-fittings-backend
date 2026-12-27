import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { get, run, all, DATA_DIR, HttpError, usingTurso } from './db.js';

export const hash = (pw, salt = crypto.randomBytes(16).toString('hex')) => `${salt}:${crypto.scryptSync(pw, salt, 32).toString('hex')}`;
const verify = (pw, h) => { const [s, k] = h.split(':'); return crypto.timingSafeEqual(Buffer.from(k, 'hex'), crypto.scryptSync(pw, s, 32)); };
// Signing in uses only the one-way hash. Administrators can also look a password up, so an encrypted copy is kept.
// Its key is a file of its own next to the database: a copy of the database alone does not give the passwords away.
const KEY_FILE = path.join(DATA_DIR, 'password.key');
if (!usingTurso && !fs.existsSync(KEY_FILE)) fs.writeFileSync(KEY_FILE, crypto.randomBytes(32).toString('hex'), { mode: 0o600 });
const keyHex = (usingTurso && process.env.PASSWORD_KEY) || (fs.existsSync(KEY_FILE) && fs.readFileSync(KEY_FILE, 'utf8').trim());
if (!/^[a-f0-9]{64}$/i.test(keyHex)) throw new Error('Set PASSWORD_KEY to the existing password.key value.');
const KEY = Buffer.from(keyHex, 'hex');
export const seal = (pw) => { const iv = crypto.randomBytes(12), c = crypto.createCipheriv('aes-256-gcm', KEY, iv), t = Buffer.concat([c.update(pw, 'utf8'), c.final()]); return [iv, c.getAuthTag(), t].map((b) => b.toString('hex')).join(':'); };
/** The password of a user, or null when it was set before copies were kept. Only for administrators. */
export function lookUp(u) {
  try {
    const [iv, tag, t] = u.sealed.split(':').map((h) => Buffer.from(h, 'hex')), d = crypto.createDecipheriv('aes-256-gcm', KEY, iv); d.setAuthTag(tag);
    const pw = Buffer.concat([d.update(t), d.final()]).toString('utf8'); return verify(pw, u.pass) ? pw : null;
  } catch { return null; }
}
const DUMMY = hash('x'), WEEK = 7 * 864e5, sha = (t) => crypto.createHash('sha256').update(t).digest('hex');

if (!usingTurso && !get('SELECT 1 x FROM users LIMIT 1')) {
  const rows = [['admin', 'Administrator', 'admin'], ['sales', 'Sales', 'sales'], ['pricing', 'Pricing desk', 'pricing'], ['plant', 'Plant', 'plant'], ['inspection', 'Inspection', 'inspection']].map(([u, n, r]) => {
    const pw = crypto.randomBytes(6).toString('base64url'); run('INSERT INTO users(username,name,role,pass,sealed) VALUES(?,?,?,?,?)', u, n, r, hash(pw), seal(pw)); return `${u}\t${pw}`;
  });
  const f = path.join(DATA_DIR, 'first-logins.txt');
  fs.writeFileSync(f, `Starting logins. Change each password after first sign-in, then delete this file.\n\n${rows.join('\n')}\n`, { mode: 0o600 });
  console.log(`Created starting logins in ${f}`);
}

// Starting passwords that are still in use can be looked up as well.
if (!usingTurso && fs.existsSync(path.join(DATA_DIR, 'first-logins.txt'))) for (const l of fs.readFileSync(path.join(DATA_DIR, 'first-logins.txt'), 'utf8').split('\n')) {
  const [name, pw] = l.split('\t'), u = pw && get('SELECT * FROM users WHERE username=? AND sealed IS NULL', name);
  if (u && verify(pw.trim(), u.pass)) run('UPDATE users SET sealed=? WHERE id=?', seal(pw.trim()), u.id);
}

const fails = new Map();
export function login(username, password, res) {
  const u = String(username ?? '').trim().toLowerCase(), f = fails.get(u);
  if (f && f.n >= 8 && Date.now() - f.t < 10 * 6e4) throw new HttpError(429, 'Too many wrong attempts. Try again in 10 minutes.');
  const user = get('SELECT * FROM users WHERE username=? AND active=1', u);
  if (!verify(String(password ?? ''), user?.pass ?? DUMMY) || !user) { fails.set(u, { n: (f && Date.now() - f.t < 10 * 6e4 ? f.n : 0) + 1, t: Date.now() }); throw new HttpError(401, 'Wrong username or password'); }
  fails.delete(u);
  const token = crypto.randomBytes(32).toString('base64url');
  run('DELETE FROM sessions WHERE expires<?', Date.now()); run('INSERT INTO sessions VALUES(?,?,?)', sha(token), user.id, Date.now() + WEEK);
  res.cookie('sid', token, { httpOnly: true, sameSite: 'lax', maxAge: WEEK, path: '/', secure: process.env.COOKIE_SECURE === '1' });
  return pub(user);
}
export const pub = (u) => ({ id: u.id, username: u.username, name: u.name, role: u.role, active: u.active });
const token = (req) => /(?:^|;\s*)sid=([^;]+)/.exec(req.headers.cookie ?? '')?.[1];
export const logout = (req, res) => { const t = token(req); if (t) run('DELETE FROM sessions WHERE token=?', sha(t)); res.clearCookie('sid', { path: '/' }); };
export function setPassword(id, pw, keep) {
  pw = String(pw ?? '');
  if (pw.length < 8) throw new HttpError(400, 'Use at least 8 characters for the password');
  run('UPDATE users SET pass=?, sealed=? WHERE id=?', hash(pw), seal(pw), id); run('DELETE FROM sessions WHERE user_id=? AND token<>?', id, keep ? sha(token(keep)) : '');
}
export const checkPassword = (id, pw) => verify(String(pw ?? ''), get('SELECT pass FROM users WHERE id=?', id).pass);

export function requireUser(req, _res, next) {
  const t = token(req);
  const u = t && get('SELECT u.* FROM sessions s JOIN users u ON u.id=s.user_id WHERE s.token=? AND s.expires>? AND u.active=1', sha(t), Date.now());
  if (!u) throw new HttpError(401, 'Please sign in');
  // A changing request must come from our own page: browsers never attach this header across sites.
  if (!['GET', 'HEAD'].includes(req.method) && req.headers['x-app'] !== 'ffp') throw new HttpError(403, 'Request refused');
  req.user = u; next();
}
export const allow = (...roles) => (req, _res, next) => { if (req.user.role !== 'admin' && !roles.includes(req.user.role)) throw new HttpError(403, 'Your login does not have access to this'); next(); };
export const listUsers = () => all('SELECT * FROM users ORDER BY active DESC, username').map((u) => ({ ...pub(u), viewable: lookUp(u) != null }));
