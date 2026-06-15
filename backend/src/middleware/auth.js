// Resolves the authenticated user for a request.
//
// Token sources (first match wins):
//   Authorization: Bearer <token>
//   X-API-Key: <token>
//   ?token=<token>
//
// When config.requireAuth is false and no token is supplied, the request is
// resolved to the seeded demo user so the prototype runs with zero auth setup.

import config from '../config.js';
import { Users } from '../repositories/users.js';
import { unauthorized } from '../lib/errors.js';

export function extractToken(req, url) {
  const auth = req.headers['authorization'];
  if (auth && /^bearer\s+/i.test(auth)) return auth.replace(/^bearer\s+/i, '').trim();
  const apiKey = req.headers['x-api-key'];
  if (apiKey) return String(apiKey).trim();
  const qp = url.searchParams.get('token');
  if (qp) return qp.trim();
  return null;
}

export function resolveUser(req, url) {
  const token = extractToken(req, url);

  if (token) {
    const user = Users.findByToken(token);
    if (user) return user;
    // A wrong token is always rejected, regardless of requireAuth.
    throw unauthorized('Invalid API token');
  }

  if (config.requireAuth) {
    throw unauthorized('Provide an API token (Authorization: Bearer …)');
  }

  // Fall back to the demo user.
  const demo = Users.findByEmail(config.demoUser.email);
  if (!demo) {
    throw unauthorized(
      'No demo user found. Run `npm run seed` to create it, or send a token.',
    );
  }
  return demo;
}
