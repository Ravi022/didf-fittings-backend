import { createHash, randomUUID } from 'node:crypto';
import { waitUntil } from '@vercel/functions';
import { readUpload } from './storage.js';
import { writeFile, rm } from 'node:fs/promises';
import path from 'node:path';
import { Worker, workerData } from 'node:worker_threads';
import { DATA_DIR, HttpError, audit, get, run, db, usingTurso } from './db.js';
import { checkWhole, importOrderFile } from './excel/read.js';

const filename = id => path.join(DATA_DIR, 'import-' + id + '.xlsx');

export function enqueueUpload(uploadId, save, user) {
  if (typeof uploadId !== 'string' || !/^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/.test(uploadId)) {
    throw new HttpError(400, 'Invalid workbook reference.');
  }
  const id = (save ? 'save-' : 'check-') + user.id + '-' + uploadId;
  const preview = save && importStatus('check-' + user.id + '-' + uploadId, user.id);
  if (save && !preview.result?.digest) throw new HttpError(409, 'Check the workbook before replacing orders.');
  const inserted = run("INSERT OR IGNORE INTO import_jobs(id,user_id,actor,save,status) VALUES(?,?,?,?,'running')",
    id, user.id, user.name, Number(save));
  if (inserted.changes) {
    const task = processJob({ id, actor: user.name, save, uploadId, userId: user.id, digest: preview?.result?.digest });
    if (process.env.VERCEL) waitUntil(task);
    else task.catch(console.error);
  }
  return id;
}

export async function enqueueImport(buffer, save, user) {
  if (process.env.VERCEL) throw new HttpError(503, 'Workbook imports require a persistent worker.');
  checkWhole(buffer);
  const id = randomUUID();
  try {
    await writeFile(filename(id), buffer);
    run("INSERT INTO import_jobs(id,user_id,actor,save,status) VALUES(?,?,?,?,'queued')",
      id, user.id, user.name, Number(save));
  } catch (error) {
    await rm(filename(id), { force: true });
    throw error;
  }
  setImmediate(startNext);
  return id;
}

export function importStatus(id, userId) {
  const job = get('SELECT status,result,error,created FROM import_jobs WHERE id=? AND user_id=?', id, userId);
  if (!job) throw new HttpError(404, 'Import job not found');
  if (job.status === 'running' && /^(check|save)-/.test(id) && Date.now()/1000 - job.created > 300) {
    run("UPDATE import_jobs SET status='failed',error='Import timed out. Check the file again.' WHERE id=? AND status='running'", id);
    return importStatus(id, userId);
  }
  return { ...job, result: JSON.parse(job.result) };
}

// One worker at a time keeps replacements in submission order.
let busy = false;
function startNext() {
  if (busy) return;
  const job = get("SELECT * FROM import_jobs WHERE status='queued' ORDER BY rowid LIMIT 1");
  if (!job) return;
  busy = true;
  run("UPDATE import_jobs SET status='running' WHERE id=?", job.id);
  function finish() {
    if (usingTurso) db.sync();
    run("UPDATE import_jobs SET status='failed', error='Import interrupted. Please retry.' WHERE id=? AND status='running'", job.id);
    rm(filename(job.id), { force: true }).catch(console.error);
    busy = false;
    setImmediate(startNext);
  }
  try {
    const worker = new Worker(new URL(import.meta.url), { workerData: { orderImport: job } });
    worker.on('error', console.error);
    worker.once('exit', finish);
  } catch (error) {
    console.error(error);
    finish();
  }
}

async function processJob(job) {
  const saved = Boolean(job.save);
  let digest;
  function complete(report) {
    if (saved) audit({ name: job.actor }, 'Imported order file (' + report.lines + ' lines)', 'import', null);
    const result = run("UPDATE import_jobs SET status='completed', result=? WHERE id=? AND status='running'",
      JSON.stringify({ ...report, saved, digest }), job.id);
    if (!result.changes) throw new HttpError(409, 'Import expired.');
  }
  try {
    if (job.uploadId) {
      const bytes = await readUpload(job.userId, job.uploadId);
      digest = createHash('sha256').update(bytes).digest('hex');
      if (saved && digest !== job.digest) throw new HttpError(409, 'Workbook changed. Check it again.');
      await writeFile(filename(job.id), bytes);
    }
    // Save the job result and audit in the same transaction as the replacement.
    const report = await importOrderFile(filename(job.id), { commit: saved, onSaved: complete });
    if (!saved) complete(report);
  } catch (error) {
    if (!(error instanceof HttpError)) console.error('Import failed', job.id, error.name);
    const message = error instanceof HttpError ? error.message : 'Workbook import failed. Please retry.';
    run("UPDATE import_jobs SET status='failed', error=? WHERE id=? AND status='running'", message, job.id);
  } finally {
    if (job.uploadId) await rm(filename(job.id), { force: true });
  }
}

if (workerData?.orderImport) {
  await processJob(workerData.orderImport);
} else if (!process.env.VERCEL) {
  // A single persistent server owns this local queue. Resume uncommitted jobs after restart.
  run("UPDATE import_jobs SET status='queued' WHERE status='running' AND length(id)=36");
  run("DELETE FROM import_jobs WHERE status IN ('completed','failed') AND created < unixepoch()-604800");
  startNext();
}
