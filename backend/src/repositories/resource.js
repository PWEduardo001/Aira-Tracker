// Resource factory. Given a declarative definition (table + fields), it
// produces a fully-validated, user-scoped CRUD repository. This keeps every
// entity consistent (timestamps, ownership checks, type coercion, ordering)
// without hand-writing the same boilerplate a dozen times.
//
// Field spec keys:
//   col        db column name (defaults to snake_case of the api key)
//   type       'string' | 'text' | 'int' | 'bool' | 'date' | 'json' | 'ref'
//   required   reject create when missing/blank
//   default    value used on create when omitted
//   enum       allowed string values
//   min / max  numeric bounds (int)
//   nullable   allow null
//   immutable  cannot be changed via update
//   ref        { table } — validate the referenced row exists & is owned
//   readOnly   never accepted from client input (e.g. computed/system)

import { all, get, run, tx } from '../db/index.js';
import { newId } from '../lib/ids.js';
import { nowIso } from '../lib/time.js';
import { FieldErrors, coerceField } from '../lib/validate.js';
import { badRequest, notFound } from '../lib/errors.js';

const snake = (s) => s.replace(/[A-Z]/g, (c) => `_${c.toLowerCase()}`);

export function defineResource(def) {
  const {
    table,
    idPrefix,
    fields,
    orderBy = 'created_at ASC',
    filterable = [], // api field names that can be used as ?query filters
    present = (row) => row, // post-process a db row into API shape
    beforeWrite, // optional (input, ctx, mode) => mutate/validate
  } = def;

  // Normalise field specs and build lookup maps.
  const specs = {};
  for (const [apiKey, spec] of Object.entries(fields)) {
    specs[apiKey] = {
      apiKey,
      col: spec.col || snake(apiKey),
      type: spec.type || 'string',
      ...spec,
    };
  }
  const colByApi = Object.fromEntries(
    Object.values(specs).map((s) => [s.apiKey, s.col]),
  );

  // ----- row <-> api mapping ---------------------------------------------
  function rowToApi(row) {
    if (!row) return null;
    const out = { id: row.id };
    for (const s of Object.values(specs)) {
      let v = row[s.col];
      if (s.type === 'bool') v = !!v;
      else if (s.type === 'json') v = v == null ? null : safeParse(v);
      out[s.apiKey] = v;
    }
    out.createdAt = row.created_at;
    out.updatedAt = row.updated_at;
    return present(out, row);
  }

  function toColumnValue(spec, value) {
    if (spec.type === 'bool') return value ? 1 : 0;
    if (spec.type === 'json') return value == null ? null : JSON.stringify(value);
    return value;
  }

  // ----- validation -------------------------------------------------------
  function buildWriteRow(input, ctx, mode) {
    const errors = new FieldErrors();
    const cols = {};

    for (const s of Object.values(specs)) {
      if (s.readOnly) continue;
      const present = Object.prototype.hasOwnProperty.call(input, s.apiKey);

      if (mode === 'update') {
        if (!present) continue;
        if (s.immutable) {
          errors.add(s.apiKey, 'is immutable');
          continue;
        }
      }

      let value;
      if (present && input[s.apiKey] !== undefined) {
        value = input[s.apiKey];
        if (value === null) {
          if (s.nullable || s.ref) {
            cols[s.col] = null;
            continue;
          }
          // fall through to coerce empty
        }
        value = coerceField(s.apiKey, s, value, errors);
      } else if (mode === 'create') {
        if (s.default !== undefined) {
          value = typeof s.default === 'function' ? s.default(ctx) : s.default;
        } else if (s.type === 'bool') value = false;
        else if (s.type === 'int') value = s.min ?? 0;
        else if (s.nullable || s.ref || s.type === 'date' || s.type === 'json') value = null;
        else value = '';
      } else {
        continue;
      }

      if (mode === 'create' && s.required) {
        const blank =
          value == null || (typeof value === 'string' && value.trim() === '');
        if (blank) errors.add(s.apiKey, 'is required');
      }

      cols[s.col] = toColumnValue(s, value);
    }

    errors.throwIfAny();

    // Validate referential integrity for any ref fields being written.
    for (const s of Object.values(specs)) {
      if (!s.ref || !(s.col in cols)) continue;
      const refId = cols[s.col];
      if (refId == null) continue;
      const exists = get(
        `SELECT id FROM ${s.ref.table} WHERE id = ? AND user_id = ?`,
        [refId, ctx.userId],
      );
      if (!exists) {
        throw badRequest(`Referenced ${s.apiKey} does not exist`, {
          field: s.apiKey,
          value: refId,
        });
      }
    }

    return cols;
  }

  // ----- queries ----------------------------------------------------------
  function buildFilters(ctx, query = {}) {
    const where = ['user_id = ?'];
    const params = [ctx.userId];
    for (const key of filterable) {
      if (query[key] != null && query[key] !== '') {
        where.push(`${colByApi[key]} = ?`);
        params.push(query[key]);
      }
    }
    return { where: where.join(' AND '), params };
  }

  function list(ctx, query = {}) {
    const { where, params } = buildFilters(ctx, query);
    const rows = all(`SELECT * FROM ${table} WHERE ${where} ORDER BY ${orderBy}`, params);
    return rows.map(rowToApi);
  }

  function find(ctx, id) {
    const row = get(`SELECT * FROM ${table} WHERE id = ? AND user_id = ?`, [id, ctx.userId]);
    return rowToApi(row);
  }

  function findOrThrow(ctx, id) {
    const row = find(ctx, id);
    if (!row) throw notFound(`${table.replace(/s$/, '')} not found`);
    return row;
  }

  function create(ctx, input = {}) {
    if (beforeWrite) beforeWrite(input, ctx, 'create');
    const cols = buildWriteRow(input, ctx, 'create');
    const id = input.id && typeof input.id === 'string' ? input.id : newId(idPrefix);
    const ts = nowIso();
    const full = {
      id,
      user_id: ctx.userId,
      ...cols,
      created_at: ts,
      updated_at: ts,
    };
    const keys = Object.keys(full);
    const placeholders = keys.map(() => '?').join(', ');
    run(
      `INSERT INTO ${table} (${keys.join(', ')}) VALUES (${placeholders})`,
      keys.map((k) => full[k]),
    );
    return find(ctx, id);
  }

  function update(ctx, id, input = {}) {
    findOrThrow(ctx, id);
    if (beforeWrite) beforeWrite(input, ctx, 'update');
    const cols = buildWriteRow(input, ctx, 'update');
    const keys = Object.keys(cols);
    if (keys.length === 0) return find(ctx, id);
    const sets = keys.map((k) => `${k} = ?`).join(', ');
    run(
      `UPDATE ${table} SET ${sets}, updated_at = ? WHERE id = ? AND user_id = ?`,
      [...keys.map((k) => cols[k]), nowIso(), id, ctx.userId],
    );
    return find(ctx, id);
  }

  function remove(ctx, id) {
    findOrThrow(ctx, id);
    run(`DELETE FROM ${table} WHERE id = ? AND user_id = ?`, [id, ctx.userId]);
    return { id, deleted: true };
  }

  return {
    table,
    specs,
    rowToApi,
    list,
    find,
    findOrThrow,
    create,
    update,
    remove,
    // expose low-level helpers for aggregate/custom queries
    _all: all,
    _get: get,
    _run: run,
    _tx: tx,
  };
}

function safeParse(v) {
  try {
    return JSON.parse(v);
  } catch {
    return null;
  }
}
