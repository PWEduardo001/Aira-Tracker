// Meta / utility endpoints: health, version, and the current user.

import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { Users } from '../repositories/users.js';

const __dirname = dirname(fileURLToPath(import.meta.url));
let pkg = { version: '1.0.0', name: 'wiser-backend' };
try {
  pkg = JSON.parse(readFileSync(join(__dirname, '..', '..', 'package.json'), 'utf8'));
} catch {
  /* ignore */
}

export function registerMetaRoutes(router) {
  router.get('/api/health', () => ({
    status: 'ok',
    service: pkg.name,
    version: pkg.version,
    time: new Date().toISOString(),
  }));

  router.get('/api/version', () => ({ name: pkg.name, version: pkg.version }));

  // Current authenticated (or demo) user.
  router.get('/api/me', (ctx) => ({ data: Users.findById(ctx.userId) }));
}
