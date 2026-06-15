// HTTP helpers: body parsing and JSON responses, plus a tiny content-type map
// for the static file server.

import { ApiError, badRequest } from './errors.js';

const MAX_BODY_BYTES = 2 * 1024 * 1024; // 2 MB is plenty for this app

export function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let size = 0;
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > MAX_BODY_BYTES) {
        reject(badRequest('Request body too large'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      if (chunks.length === 0) return resolve(undefined);
      const raw = Buffer.concat(chunks).toString('utf8').trim();
      if (raw === '') return resolve(undefined);
      const ct = (req.headers['content-type'] || '').toLowerCase();
      if (ct.includes('application/json') || raw.startsWith('{') || raw.startsWith('[')) {
        try {
          return resolve(JSON.parse(raw));
        } catch {
          return reject(badRequest('Invalid JSON in request body'));
        }
      }
      return resolve(raw);
    });
    req.on('error', reject);
  });
}

export function sendJson(res, status, payload) {
  const body = JSON.stringify(payload);
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': Buffer.byteLength(body),
  });
  res.end(body);
}

export function sendError(res, err) {
  if (err instanceof ApiError) {
    return sendJson(res, err.status, err.toJSON());
  }
  // Unexpected error — log server-side, return a generic 500.
  // eslint-disable-next-line no-console
  console.error('[unhandled error]', err);
  return sendJson(res, 500, {
    error: { code: 'internal_error', message: 'Something went wrong' },
  });
}

export const CONTENT_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.jsx': 'text/babel; charset=utf-8',
  '.mjs': 'text/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.svg': 'image/svg+xml',
  '.ico': 'image/x-icon',
  '.pdf': 'application/pdf',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.map': 'application/json; charset=utf-8',
  '.txt': 'text/plain; charset=utf-8',
};
