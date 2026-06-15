// Minimal, safe static file server for the bundled frontend.

import { createReadStream, statSync } from 'node:fs';
import { join, normalize, extname, resolve } from 'node:path';
import config from './config.js';
import { CONTENT_TYPES } from './lib/http.js';

export function serveStatic(req, res, pathname) {
  const root = resolve(config.publicDir);
  // Decode and strip query, prevent path traversal.
  let rel = decodeURIComponent(pathname.split('?')[0]);
  if (rel === '/' || rel === '') rel = '/index.html';
  const filePath = normalize(join(root, rel));
  if (!filePath.startsWith(root)) {
    res.writeHead(403).end('Forbidden');
    return;
  }

  let stat = safeStat(filePath);
  if (stat && stat.isDirectory()) {
    return sendFile(req, res, join(filePath, 'index.html'));
  }
  if (!stat) {
    // If the request looks like an asset (has extension), it's a real 404.
    // Otherwise fall back to index.html so the app still loads.
    if (extname(rel)) {
      res.writeHead(404, { 'Content-Type': 'text/plain' }).end('Not found');
      return;
    }
    return sendFile(req, res, join(root, 'index.html'));
  }
  return sendFile(req, res, filePath);
}

function safeStat(p) {
  try {
    return statSync(p);
  } catch {
    return null;
  }
}

function sendFile(req, res, filePath) {
  const stat = safeStat(filePath);
  if (!stat || !stat.isFile()) {
    res.writeHead(404, { 'Content-Type': 'text/plain' }).end('Not found');
    return;
  }
  const type = CONTENT_TYPES[extname(filePath).toLowerCase()] || 'application/octet-stream';
  res.writeHead(200, {
    'Content-Type': type,
    'Content-Length': stat.size,
    'Cache-Control': 'no-cache',
  });
  if (req.method === 'HEAD') return res.end();
  createReadStream(filePath).pipe(res);
}
