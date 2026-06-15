// Small, dependency-free validation/coercion primitives used by the resource
// factory to turn raw JSON input into clean, typed column values.

import { validationError } from './errors.js';

export const isPlainObject = (v) =>
  v !== null && typeof v === 'object' && !Array.isArray(v);

const ISO_DATE = /^\d{4}-\d{2}-\d{2}$/;
const ISO_DATETIME = /^\d{4}-\d{2}-\d{2}T/;

// A FieldError accumulates problems so the API can report them all at once.
export class FieldErrors {
  constructor() {
    this.items = [];
  }
  add(field, message) {
    this.items.push({ field, message });
  }
  get any() {
    return this.items.length > 0;
  }
  throwIfAny() {
    if (this.any) throw validationError(this.items);
  }
}

// Coerce a single value according to a field spec. Returns the cleaned value
// or records an error. `present` indicates the key was supplied by the client.
export function coerceField(name, spec, value, errors) {
  // Defaulting / required handling is done by the caller; here we only clean
  // a value that is actually present and not null.
  switch (spec.type) {
    case 'string':
    case 'text': {
      if (typeof value !== 'string') {
        if (value == null) return spec.nullable ? null : '';
        value = String(value);
      }
      value = value.trim();
      if (spec.maxLength && value.length > spec.maxLength) {
        errors.add(name, `must be at most ${spec.maxLength} characters`);
      }
      if (spec.enum && value !== '' && !spec.enum.includes(value)) {
        errors.add(name, `must be one of: ${spec.enum.join(', ')}`);
      }
      return value;
    }
    case 'int': {
      const n = typeof value === 'number' ? value : Number(value);
      if (!Number.isFinite(n) || !Number.isInteger(n)) {
        errors.add(name, 'must be an integer');
        return spec.min ?? 0;
      }
      if (spec.min != null && n < spec.min) {
        errors.add(name, `must be >= ${spec.min}`);
      }
      if (spec.max != null && n > spec.max) {
        errors.add(name, `must be <= ${spec.max}`);
      }
      return n;
    }
    case 'bool': {
      if (typeof value === 'boolean') return value;
      if (value === 1 || value === '1' || value === 'true') return true;
      if (value === 0 || value === '0' || value === 'false') return false;
      errors.add(name, 'must be a boolean');
      return false;
    }
    case 'date': {
      if (value == null || value === '') return spec.nullable ? null : '';
      const s = String(value).trim();
      if (ISO_DATE.test(s) || ISO_DATETIME.test(s)) return s;
      // Accept anything Date can parse, normalise to ISO date (yyyy-mm-dd).
      const d = new Date(s);
      if (Number.isNaN(d.getTime())) {
        errors.add(name, 'must be a valid date (YYYY-MM-DD)');
        return null;
      }
      return d.toISOString().slice(0, 10);
    }
    case 'json': {
      // Stored as JSON text; accept objects/arrays/primitives.
      return value;
    }
    case 'ref': {
      if (value == null || value === '') return null;
      if (typeof value !== 'string') {
        errors.add(name, 'must be an id string');
        return null;
      }
      return value.trim();
    }
    default:
      return value;
  }
}
