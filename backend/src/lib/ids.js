// Short, sortable-ish, human-friendly ids with a per-entity prefix.
// Example: goal -> "g_3f8a9c12d4". The random suffix is collision-resistant
// enough for a single-user planning app.

import { randomBytes, randomUUID } from 'node:crypto';

export function newId(prefix) {
  const suffix = randomBytes(6).toString('hex'); // 12 hex chars
  return `${prefix}_${suffix}`;
}

export function newToken() {
  // URL-safe-ish opaque token for API authentication.
  return randomBytes(24).toString('base64url');
}

export { randomUUID };
