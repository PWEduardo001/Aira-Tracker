// The request pipeline: CORS, logging, JSON API routing, and static fallback.
// Exported as a plain (req, res) handler so it can be mounted on any
// http.Server (and exercised directly in tests).

import { buildRouter } from './routes/index.js';
import { resolveUser } from './middleware/auth.js';
import { readBody, sendJson, sendError } from './lib/http.js';
import { ApiError, notFound } from './lib/errors.js';
import { Reply } from './router.js';
import { serveStatic } from './static.js';
import config from './config.js';

const router = buildRouter();

const CORS_HEADERS = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET,POST,PATCH,PUT,DELETE,OPTIONS',
  'Access-Control-Allow-Headers': 'Content-Type, Authorization, X-API-Key',
  'Access-Control-Max-Age': '86400',
};

export function createHandler() {
  return async function handler(req, res) {
    const start = Date.now();
    const url = new URL(req.url, `http://${req.headers.host || 'localhost'}`);

    // CORS
    for (const [k, v] of Object.entries(CORS_HEADERS)) res.setHeader(k, v);
    if (req.method === 'OPTIONS') {
      res.writeHead(204).end();
      return;
    }

    try {
      if (url.pathname === '/api' || url.pathname.startsWith('/api/')) {
        await handleApi(req, res, url);
      } else {
        serveStatic(req, res, url.pathname);
      }
    } catch (err) {
      sendError(res, err);
    } finally {
      if (config.logRequests) {
        const ms = Date.now() - start;
        // eslint-disable-next-line no-console
        console.log(`${req.method} ${url.pathname} -> ${res.statusCode} (${ms}ms)`);
      }
    }
  };
}

async function handleApi(req, res, url) {
  const matched = router.match(req.method, url.pathname);

  if (!matched) {
    throw notFound(`No route for ${req.method} ${url.pathname}`);
  }
  if (matched.methodNotAllowed) {
    res.setHeader('Allow', matched.allow.join(', '));
    throw new ApiError(405, 'method_not_allowed', `Method ${req.method} not allowed`);
  }

  // Resolve the user (auth) for every /api route except open meta endpoints.
  const open = url.pathname === '/api/health' || url.pathname === '/api/version';
  const user = open ? null : resolveUser(req, url);

  const body = ['POST', 'PATCH', 'PUT'].includes(req.method) ? await readBody(req) : undefined;
  const query = Object.fromEntries(url.searchParams.entries());

  const ctx = {
    req,
    res,
    url,
    params: matched.params,
    query,
    body,
    user,
    userId: user ? user.id : null,
  };

  const result = await matched.handler(ctx);

  if (result instanceof Reply) {
    if (result.status === 204 || result.body == null) {
      res.writeHead(204).end();
      return;
    }
    sendJson(res, result.status, result.body);
    return;
  }
  sendJson(res, 200, result);
}
