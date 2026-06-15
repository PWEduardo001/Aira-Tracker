// Applies schema.sql. Idempotent (every statement uses IF NOT EXISTS), so it
// is safe to run on every boot.

import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
import { getDb } from './index.js';

const __dirname = dirname(fileURLToPath(import.meta.url));

export function migrate() {
  const schema = readFileSync(join(__dirname, 'schema.sql'), 'utf8');
  getDb().exec(schema);
  return true;
}

// Allow `node src/db/migrate.js` to run it directly.
if (import.meta.url === `file://${process.argv[1]}`) {
  migrate();
  // eslint-disable-next-line no-console
  console.log('✓ Schema applied');
}
