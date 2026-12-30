import express from 'express';
import { get, HttpError } from './db.js';
import { login, logout, pub, requireUser, setPassword, checkPassword } from './auth.js';
import sales from './routes/sales.js';
import plant from './routes/plant.js';
import admin from './routes/admin.js';
import dashboard from './routes/dashboard.js';
import { resumeImports } from './imports.js';

if (!(await get("SELECT to_regclass('users') t")).t || !await get('SELECT 1 x FROM users LIMIT 1')) {
  throw new Error('The database has no users. Run `npm run migrate-users` before starting.');
}
await resumeImports();

export const app = express();
export default app;
app.disable('x-powered-by');
app.use(express.json({ limit: '4mb' }));
app.use((_q, res, next) => { res.set({ 'Cache-Control': 'no-store', 'X-Content-Type-Options': 'nosniff' }); next(); });
const api = express.Router();
api.get('/health', (_q, res) => res.json({ ok: true }));
api.post('/login', async (req, res) => { if (req.headers['x-app'] !== 'ffp') throw new HttpError(403, 'Request refused'); res.json(await login(req.body?.username, req.body?.password, res)); });
api.use(requireUser);
api.use((req, _res, next) => { req.body ??= {}; next(); });
api.post('/logout', async (req, res) => { await logout(req, res); res.json({ ok: true }); });
api.get('/me', (req, res) => res.json(pub(req.user)));
api.post('/me/password', async (req, res) => { if (!await checkPassword(req.user.id, req.body.current)) throw new HttpError(400, 'Current password is wrong'); await setPassword(req.user.id, req.body.password, req); res.json({ ok: true }); });
api.use(dashboard, admin, plant, sales);
app.use('/api', api);
app.use((_q, _r, next) => next(new HttpError(404, 'Not found')));
app.use((err, _req, res, _next) => {
  if (err.name === 'MulterError') err = new HttpError(400, err.code === 'LIMIT_FILE_SIZE' ? 'The file is larger than 40 MB' : 'Upload failed');
  // Postgres refused a value, such as text where an id belongs
  if (['22P02', '22003', '22023'].includes(err.code)) err = new HttpError(400, 'Invalid value in the request');
  const status = err.status ?? 500;
  if (status >= 500) console.error(err);
  res.status(status).json({ error: status >= 500 ? 'Something went wrong on the server. Nothing was saved.' : err.message });
});
