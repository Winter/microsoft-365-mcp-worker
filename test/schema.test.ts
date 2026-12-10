import { describe, expect, it } from 'vitest';
import { ArgumentError, validateArguments } from '../src/schema.ts';

const properties = {
  name: { type: 'string', minLength: 1, maxLength: 5 },
  count: { type: 'integer', minimum: 1, maximum: 10 },
  when: { type: 'string', format: 'date-time' },
  who: { type: 'array', maxItems: 2, items: { type: 'string', format: 'email' } },
  mode: { type: 'string', enum: ['a', 'b'] },
  id: { type: 'string', format: 'uuid' },
  nested: { type: 'object', properties: { on: { type: 'boolean' } }, required: ['on'], additionalProperties: false },
};

describe('validateArguments', () => {
  it('accepts good arguments and returns a copy', () => {
    const input = { name: 'abc', count: 3, who: ['a@b.co'], nested: { on: true } };
    const output = validateArguments(input, properties, ['name']);
    expect(output).toEqual(input);
    expect(output).not.toBe(input);
  });

  it('treats null as not given', () => {
    expect(validateArguments({ name: 'abc', count: null }, properties, ['name'])).toEqual({ name: 'abc' });
    expect(() => validateArguments({ name: null }, properties, ['name'])).toThrow(/"name" is required/);
  });

  it.each([
    [{ extra: 1 }, /Unknown argument: extra/],
    [{ name: '' }, /must not be empty/],
    [{ name: 'toolong' }, /at most 5/],
    [{ name: 7 }, /must be a string/],
    [{ count: 1.5 }, /whole number/],
    [{ count: 11 }, /at most 10/],
    [{ count: '3' }, /whole number/],
    [{ when: 'tomorrow' }, /ISO 8601/],
    [{ when: '2026-13-45' }, /ISO 8601/],
    [{ who: ['a@b.co', 'c@d.co', 'e@f.co'] }, /at most 2/],
    [{ who: ['not an address'] }, /"who"\[0\] must be an email/],
    [{ mode: 'c' }, /one of: a, b/],
    [{ id: '123' }, /GUID/],
    [{ nested: { on: true, more: 1 } }, /Unknown argument in "nested": more/],
    [{ nested: {} }, /"nested".on is required/],
    [{ nested: [] }, /must be an object/],
  ])('refuses %j', (input, message) => {
    expect(() => validateArguments(input, properties)).toThrow(ArgumentError);
    expect(() => validateArguments(input, properties)).toThrow(message);
  });

  it('accepts dates with and without a time or offset', () => {
    for (const when of ['2026-03-15', '2026-03-15T09:00', '2026-03-15T09:00:00Z', '2026-03-15T09:00:00+10:00']) {
      expect(validateArguments({ when }, properties)).toEqual({ when });
    }
  });

  it('refuses arguments that are not an object', () => {
    expect(() => validateArguments([], properties)).toThrow(/must be an object/);
    expect(validateArguments(undefined, properties)).toEqual({});
  });
});
