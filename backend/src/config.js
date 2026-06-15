// Central configuration, resolved from environment variables with sensible
// defaults. The backend is zero-dependency, so this also doubles as a tiny
// .env loader (KEY=VALUE lines) when a .env file is present.

import { readFileSync, existsSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join, resolve } from 'node:path';

const __dirname = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(__dirname, '..');

// ----- minimal .env loader (no dependency) -------------------------------
function loadDotEnv() {
  const envPath = join(ROOT, '.env');
  if (!existsSync(envPath)) return;
  const text = readFileSync(envPath, 'utf8');
  for (const rawLine of text.split('\n')) {
    const line = rawLine.trim();
    if (!line || line.startsWith('#')) continue;
    const eq = line.indexOf('=');
    if (eq === -1) continue;
    const key = line.slice(0, eq).trim();
    let value = line.slice(eq + 1).trim();
    // strip optional surrounding quotes
    if (
      (value.startsWith('"') && value.endsWith('"')) ||
      (value.startsWith("'") && value.endsWith("'"))
    ) {
      value = value.slice(1, -1);
    }
    if (!(key in process.env)) process.env[key] = value;
  }
}

loadDotEnv();

const bool = (v, fallback) => {
  if (v === undefined || v === null || v === '') return fallback;
  return ['1', 'true', 'yes', 'on'].includes(String(v).toLowerCase());
};

export const config = {
  root: ROOT,
  env: process.env.NODE_ENV || 'development',
  host: process.env.HOST || '0.0.0.0',
  port: Number(process.env.PORT || 4000),

  // Path to the SQLite database file.
  dbPath: process.env.DB_PATH || join(ROOT, 'data', 'wiser.db'),

  // Directory of static frontend assets to serve.
  publicDir: process.env.PUBLIC_DIR || join(ROOT, 'public'),

  // When true, every /api request must carry a valid token. When false
  // (default), requests without a token are resolved to the seeded demo
  // user so the prototype works with no auth wiring.
  requireAuth: bool(process.env.REQUIRE_AUTH, false),

  // Token handed to the seeded demo user. Kept stable so the frontend can
  // ship with it during local development.
  demoToken: process.env.DEMO_TOKEN || 'wiser-demo-token',
  demoUser: {
    email: process.env.DEMO_EMAIL || 'justin@wiser.app',
    name: process.env.DEMO_NAME || 'Justin',
  },

  logRequests: bool(process.env.LOG_REQUESTS, true),
};

export default config;
