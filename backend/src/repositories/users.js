// User accounts + token auth. Kept separate from the generic resources since
// users are the ownership root (not user-scoped themselves).

import { get, run } from '../db/index.js';
import { newId, newToken } from '../lib/ids.js';
import { nowIso } from '../lib/time.js';

function rowToApi(row) {
  if (!row) return null;
  return {
    id: row.id,
    email: row.email,
    name: row.name,
    createdAt: row.created_at,
    updatedAt: row.updated_at,
    // api_token intentionally omitted from generic serialisation
  };
}

export const Users = {
  findById(id) {
    return rowToApi(get('SELECT * FROM users WHERE id = ?', [id]));
  },

  findByEmail(email) {
    return rowToApi(get('SELECT * FROM users WHERE email = ?', [email]));
  },

  findByToken(token) {
    if (!token) return null;
    return rowToApi(get('SELECT * FROM users WHERE api_token = ?', [token]));
  },

  rawByEmail(email) {
    return get('SELECT * FROM users WHERE email = ?', [email]);
  },

  create({ email, name = '', apiToken = newToken(), id = newId('u') }) {
    const ts = nowIso();
    run(
      'INSERT INTO users (id, email, name, api_token, created_at, updated_at) VALUES (?,?,?,?,?,?)',
      [id, email, name, apiToken, ts, ts],
    );
    return { ...rowToApi(get('SELECT * FROM users WHERE id = ?', [id])), apiToken };
  },

  // Idempotent helper used by the seeder / bootstrapping.
  ensure({ email, name = '', apiToken }) {
    const existing = get('SELECT * FROM users WHERE email = ?', [email]);
    if (existing) {
      if (apiToken && existing.api_token !== apiToken) {
        run('UPDATE users SET api_token = ?, updated_at = ? WHERE id = ?', [
          apiToken,
          nowIso(),
          existing.id,
        ]);
      }
      return { ...rowToApi(existing), apiToken: apiToken || existing.api_token };
    }
    return Users.create({ email, name, apiToken });
  },
};
