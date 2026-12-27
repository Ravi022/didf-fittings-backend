import { app } from './app.js';
const port = Number(process.env.PORT) || 4010, host = process.env.HOST || '127.0.0.1';
app.listen(port, host, () => console.log(`Fittings & Flange Plant API on http://${host}:${port}`));
