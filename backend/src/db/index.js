// Database connection + thin query helpers around node:sqlite (built-in,
// zero-dependency). A single shared connection is fine for this app.

import { DatabaseSync } from 'node:sqlite';
import { mkdirSync } from 'node:fs';
import { dirname } from 'node:path';
import config from '../config.js';

let db = null;

export function getDb() {
  if (db) return db;
  // Ensure the data directory exists before opening the file.
  if (config.dbPath !== ':memory:') {
    mkdirSync(dirname(config.dbPath), { recursive: true });
  }
  db = new DatabaseSync(config.dbPath);
  db.exec('PRAGMA foreign_keys = ON;');
  db.exec('PRAGMA journal_mode = WAL;');
  db.exec('PRAGMA busy_timeout = 5000;');
  return db;
}

// Allow tests to swap in a fresh in-memory database.
export function setDb(instance) {
  db = instance;
  if (db) {
    db.exec('PRAGMA foreign_keys = ON;');
  }
}

export function closeDb() {
  if (db) {
    db.close();
    db = null;
  }
}

// ----- query helpers -----------------------------------------------------
export function run(sql, params = []) {
  return getDb().prepare(sql).run(...params);
}

export function get(sql, params = []) {
  return getDb().prepare(sql).get(...params);
}

export function all(sql, params = []) {
  return getDb().prepare(sql).all(...params);
}

export function exec(sql) {
  return getDb().exec(sql);
}

// Run a function inside a transaction. Rolls back on any thrown error.
export function tx(fn) {
  const database = getDb();
  database.exec('BEGIN');
  try {
    const result = fn(database);
    database.exec('COMMIT');
    return result;
  } catch (err) {
    database.exec('ROLLBACK');
    throw err;
  }
}
