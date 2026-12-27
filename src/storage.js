import { randomUUID } from 'node:crypto';
import { S3Client, GetObjectCommand, PutObjectCommand } from '@aws-sdk/client-s3';
import { getSignedUrl } from '@aws-sdk/s3-request-presigner';
import { bad, HttpError } from './db.js';

const { S3_ENDPOINT, S3_BUCKET, S3_ACCESS_KEY, S3_SECRET_KEY, S3_REGION, S3_FORCE_PATH_STYLE } = process.env;
const configured = [S3_ENDPOINT, S3_BUCKET, S3_ACCESS_KEY, S3_SECRET_KEY];
const storage = configured.every(Boolean) && new S3Client({
  endpoint: S3_ENDPOINT,
  region: S3_REGION || 'us-east-1',
  forcePathStyle: S3_FORCE_PATH_STYLE !== 'false',
  credentials: { accessKeyId: S3_ACCESS_KEY, secretAccessKey: S3_SECRET_KEY },
  requestChecksumCalculation: 'WHEN_REQUIRED'
});

const object = (userId, id) => ({ Bucket: S3_BUCKET, Key: `imports/${userId}/${id}.xlsx` });
const maxSize = 40_000_000;

export async function prepareUpload(userId, size) {
  if (!storage) {
    if (process.env.VERCEL || configured.some(Boolean)) throw new HttpError(503, 'Workbook storage is not configured.');
    return { direct: false };
  }
  if (!Number.isSafeInteger(size) || size < 1 || size > maxSize) throw bad('Choose a workbook up to 40 MB.');
  const uploadId = randomUUID();
  const command = new PutObjectCommand({ ...object(userId, uploadId), ContentLength: size });
  const url = await getSignedUrl(storage, command, { expiresIn: 300 });
  return { direct: true, uploadId, url };
}

export async function readUpload(userId, id) {
  if (!storage) throw bad('Workbook storage is unavailable.');
  const file = await storage.send(new GetObjectCommand(object(userId, id)));
  if (!file.ContentLength || file.ContentLength > maxSize) {
    file.Body.destroy();
    throw bad('Invalid workbook size.');
  }
  return Buffer.from(await file.Body.transformToByteArray());
}
