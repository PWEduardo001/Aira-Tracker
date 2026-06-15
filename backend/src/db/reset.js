// Drops the database file(s) and re-applies the schema. Destructive — intended
// for local development only.

import { existsSync, rmSync } from 'node:fs';
import config from '../config.js';
import { closeDb } from './index.js';
import { migrate } from './migrate.js';

export function reset() {
  closeDb();
  if (config.dbPath !== ':memory:') {
    for (const suffix of ['', '-wal', '-shm']) {
      const f = config.dbPath + suffix;
      if (existsSync(f)) rmSync(f);
    }
  }
  migrate();
}

if (import.meta.url === `file://${process.argv[1]}`) {
  reset();
  // eslint-disable-next-line no-console
  console.log('✓ Database reset');
}
