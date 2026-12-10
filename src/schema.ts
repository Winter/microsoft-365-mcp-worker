/**
 * Checks tool arguments against the small part of JSON Schema the catalogue uses. Every tool's
 * arguments pass through here before its code runs, so a tool can trust the shapes it declared.
 */
import type { JsonSchema } from './types.ts';

/** A problem with the arguments of a call. Safe to show to the caller. */
export class ArgumentError extends Error {}

const EMAIL = /^[^\s@<>"',;]+@[^\s@<>"',;]+\.[^\s@<>"',;]+$/;
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
/** A date, or a date and time with seconds optional and an offset or Z optional. */
const DATE_TIME = /^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2}(\.\d{1,7})?)?(Z|[+-]\d{2}:\d{2})?)?$/;

const patterns = new Map<string, RegExp>();

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function check(value: unknown, schema: JsonSchema, where: string): void {
  const type = schema.type as string | undefined;
  if (Array.isArray(schema.enum) && !schema.enum.includes(value)) {
    throw new ArgumentError(`${where} must be one of: ${schema.enum.join(', ')}.`);
  }
  if (type === 'string') {
    if (typeof value !== 'string') throw new ArgumentError(`${where} must be a string.`);
    if (schema.minLength !== undefined && value.length < schema.minLength) {
      throw new ArgumentError(schema.minLength === 1 ? `${where} must not be empty.` : `${where} must be at least ${schema.minLength} characters.`);
    }
    if (schema.maxLength !== undefined && value.length > schema.maxLength) throw new ArgumentError(`${where} must be at most ${schema.maxLength} characters.`);
    if (schema.format === 'email' && !EMAIL.test(value)) throw new ArgumentError(`${where} must be an email address.`);
    if (schema.format === 'uuid' && !GUID.test(value)) throw new ArgumentError(`${where} must be a GUID such as 11111111-2222-3333-4444-555555555555.`);
    if (schema.format === 'date-time' && (!DATE_TIME.test(value) || Number.isNaN(Date.parse(value)))) {
      throw new ArgumentError(`${where} must be an ISO 8601 date or date-time, e.g. 2026-03-15 or 2026-03-15T09:00:00Z.`);
    }
    if (typeof schema.pattern === 'string') {
      let pattern = patterns.get(schema.pattern);
      if (!pattern) patterns.set(schema.pattern, (pattern = new RegExp(schema.pattern)));
      if (!pattern.test(value)) throw new ArgumentError(`${where} is not in the expected form.`);
    }
    return;
  }
  if (type === 'integer' || type === 'number') {
    if (typeof value !== 'number' || !Number.isFinite(value) || (type === 'integer' && !Number.isInteger(value))) {
      throw new ArgumentError(`${where} must be a ${type === 'integer' ? 'whole number' : 'number'}.`);
    }
    if (schema.minimum !== undefined && value < schema.minimum) throw new ArgumentError(`${where} must be at least ${schema.minimum}.`);
    if (schema.maximum !== undefined && value > schema.maximum) throw new ArgumentError(`${where} must be at most ${schema.maximum}.`);
    return;
  }
  if (type === 'boolean') {
    if (typeof value !== 'boolean') throw new ArgumentError(`${where} must be true or false.`);
    return;
  }
  if (type === 'array') {
    if (!Array.isArray(value)) throw new ArgumentError(`${where} must be a list.`);
    if (schema.minItems !== undefined && value.length < schema.minItems) throw new ArgumentError(`${where} needs at least ${schema.minItems} item${schema.minItems === 1 ? '' : 's'}.`);
    if (schema.maxItems !== undefined && value.length > schema.maxItems) throw new ArgumentError(`${where} takes at most ${schema.maxItems} items.`);
    if (schema.items) value.forEach((entry, index) => check(entry, schema.items, `${where}[${index}]`));
    return;
  }
  if (type === 'object') {
    if (!isPlainObject(value)) throw new ArgumentError(`${where} must be an object.`);
    checkObject(value, schema.properties ?? {}, schema.required ?? [], schema.additionalProperties === true, where);
    return;
  }
  // A schema with no type accepts any JSON value: used for free-form fields only.
}

function checkObject(value: Record<string, unknown>, properties: Record<string, JsonSchema>, required: readonly string[], open: boolean, where: string): void {
  const label = (key: string) => (where ? `${where}.${key}` : `"${key}"`);
  if (!open) {
    const unknown = Object.keys(value).filter((key) => !Object.hasOwn(properties, key));
    if (unknown.length) {
      const known = Object.keys(properties);
      throw new ArgumentError(
        `Unknown argument${unknown.length > 1 ? 's' : ''}${where ? ` in ${where}` : ''}: ${unknown.join(', ')}. Accepted: ${known.join(', ') || 'none'}.`,
      );
    }
  }
  for (const key of required) {
    if (value[key] === undefined || value[key] === null) throw new ArgumentError(`${label(key)} is required.`);
  }
  for (const [key, schema] of Object.entries(properties)) {
    const entry = value[key];
    // null means "not given", as some clients send it for every optional argument.
    if (entry === undefined || entry === null) {
      delete value[key];
      continue;
    }
    check(entry, schema, label(key));
  }
}

/** Validates the arguments of one call. Returns a copy with absent values removed. */
export function validateArguments(input: unknown, properties: Record<string, JsonSchema>, required: readonly string[] = []): Record<string, unknown> {
  if (input === undefined || input === null) input = {};
  if (!isPlainObject(input)) throw new ArgumentError('Tool arguments must be an object.');
  const args = structuredClone(input);
  checkObject(args, properties, required, false, '');
  return args;
}
