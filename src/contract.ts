import type {
  ContentControlSnapshot,
  ControlWrite,
  Diagnostic,
  FieldFillResult,
  FieldSchema,
  FillResult,
  ReadResult,
  Severity,
  ValidationResult,
  ValueConstraint,
  WordTemplateContract,
  WordTemplateReader,
  WordTemplateSchema,
  WordTemplateWriter,
} from './types.js';

export class WordContractSchemaError extends Error {
  override name = 'WordContractSchemaError';
}

const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

/** Validates the schema itself (unique IDs and tags, sane counts) and returns a frozen contract. */
export function defineWordTemplateContract(schema: WordTemplateSchema): WordTemplateContract {
  const ids = new Set<string>();
  const tags = new Set<string>();
  if (!Array.isArray(schema.fields)) throw new WordContractSchemaError('schema.fields must be an array');
  for (const f of schema.fields) {
    if (!f.id) throw new WordContractSchemaError('every field needs a non-empty id');
    if (!f.tag) throw new WordContractSchemaError(`field "${f.id}" needs a non-empty tag`);
    if (ids.has(f.id)) throw new WordContractSchemaError(`duplicate field id "${f.id}"`);
    if (tags.has(f.tag)) throw new WordContractSchemaError(`tag "${f.tag}" is mapped by more than one field`);
    ids.add(f.id);
    tags.add(f.tag);
    const { min, max } = countOf(f);
    if (min < 0 || max < min) throw new WordContractSchemaError(`field "${f.id}" has invalid count {min:${min}, max:${max}}`);
    if (typeof f.value?.pattern === 'string') {
      try {
        new RegExp(f.value.pattern);
      } catch {
        throw new WordContractSchemaError(`field "${f.id}" has an invalid value.pattern`);
      }
    }
  }
  return Object.freeze({ ...schema, fields: Object.freeze(schema.fields.map((f) => Object.freeze({ ...f }))) as FieldSchema[], __contract: true as const });
}

function asContract(s: WordTemplateSchema | WordTemplateContract): WordTemplateContract {
  return '__contract' in s ? s : defineWordTemplateContract(s);
}

function countOf(f: FieldSchema): { min: number; max: number } {
  const required = f.required !== false;
  return { min: f.count?.min ?? (required ? 1 : 0), max: f.count?.max ?? Math.max(1, f.count?.min ?? 1) };
}

/** Returns an error message for an invalid value, never echoing the value itself. */
export function checkValue(c: ValueConstraint | undefined, value: string): string | undefined {
  if (!c) return undefined;
  if (c.minLength !== undefined && value.length < c.minLength) return `shorter than ${c.minLength} characters`;
  if (c.maxLength !== undefined && value.length > c.maxLength) return `longer than ${c.maxLength} characters`;
  if (c.allowed && !c.allowed.includes(value)) return `not one of the ${c.allowed.length} allowed values`;
  if (c.pattern !== undefined && !(typeof c.pattern === 'string' ? new RegExp(c.pattern) : c.pattern).test(value))
    return 'does not match the required pattern';
  switch (c.format) {
    case 'nonEmpty':
      if (value.trim() === '') return 'is empty';
      break;
    case 'email':
      if (!EMAIL.test(value)) return 'is not an email address';
      break;
    case 'number':
      if (value.trim() === '' || !Number.isFinite(Number(value))) return 'is not a number';
      break;
    case 'integer':
      if (!/^-?\d+$/.test(value.trim())) return 'is not an integer';
      break;
    case 'date':
      if (!/^\d{4}-\d{2}-\d{2}/.test(value) || Number.isNaN(Date.parse(value))) return 'is not an ISO date (YYYY-MM-DD)';
      break;
  }
  return c.validate?.(value);
}

const types = (f: FieldSchema) => (f.type === undefined ? undefined : Array.isArray(f.type) ? f.type : [f.type]);

/** Pure validation of a content-control snapshot. Deterministic: diagnostics follow schema order, then document order. */
export function validateControls(controls: ContentControlSnapshot[], schema: WordTemplateSchema | WordTemplateContract): ValidationResult {
  const contract = asContract(schema);
  const d: Diagnostic[] = [];
  const byTag = new Map<string, ContentControlSnapshot[]>();
  for (const c of controls) byTag.set(c.tag, [...(byTag.get(c.tag) ?? []), c]);

  for (const f of contract.fields) {
    const found = byTag.get(f.tag) ?? [];
    const { min, max } = countOf(f);
    const base = { fieldId: f.id, tag: f.tag, ...(f.title !== undefined ? { title: f.title } : {}) };
    if (found.length === 0 && min > 0) d.push({ ...base, code: 'missing-control', severity: 'error', message: `required content control "${f.tag}" is missing` });
    else if (found.length < min) d.push({ ...base, code: 'too-few-controls', severity: 'error', expected: min, actual: found.length, message: `expected at least ${min} controls tagged "${f.tag}", found ${found.length}` });
    if (found.length > max) d.push({ ...base, code: 'duplicate-control', severity: 'error', expected: max, actual: found.length, controlId: found[max]?.id, message: `expected at most ${max} control(s) tagged "${f.tag}", found ${found.length}` });
    for (const c of found) {
      const at = { ...base, controlId: c.id, title: c.title };
      const allowed = types(f);
      if (allowed && !allowed.includes(c.type as never)) d.push({ ...at, code: 'wrong-type', severity: 'error', property: 'type', expected: allowed, actual: c.type, message: `"${f.tag}" is ${c.type}, expected ${allowed.join(' or ')}` });
      if (f.title !== undefined && c.title !== f.title) d.push({ ...at, code: 'title-mismatch', severity: 'warning', property: 'title', expected: f.title, actual: c.title, message: `"${f.tag}" title is "${c.title}", expected "${f.title}"` });
      for (const k of ['cannotEdit', 'cannotDelete'] as const) {
        const want = f.lock?.[k];
        if (want !== undefined && c[k] !== want) d.push({ ...at, code: 'lock-mismatch', severity: 'error', property: k, expected: want, actual: c[k], message: `"${f.tag}" ${k} is ${c[k]}, expected ${want}` });
      }
      if (contract.checkValues !== false && f.value && c.type !== 'CheckBox') {
        const err = checkValue(f.value, c.text);
        if (err) d.push({ ...at, code: 'value-invalid', severity: 'error', property: 'value', message: `"${f.tag}" value ${err}` });
      }
    }
  }

  const sev = contract.unexpected ?? 'warning';
  if (sev !== 'ignore') {
    const known = new Set(contract.fields.map((f) => f.tag));
    for (const c of controls)
      if (!known.has(c.tag) && !(c.tag === '' && contract.ignoreUntagged !== false))
        d.push({ code: 'unexpected-control', severity: sev as Severity, tag: c.tag, title: c.title, controlId: c.id, message: `content control "${c.tag || c.title || `#${c.id}`}" is not in the schema` });
  }
  return { ok: !d.some((x) => x.severity === 'error'), diagnostics: d };
}

/** Read-only: inspects the document through the adapter and validates it. Never mutates. */
export async function validateWordTemplate(adapter: WordTemplateReader, schema: WordTemplateSchema | WordTemplateContract): Promise<ValidationResult> {
  const cap = await adapter.capabilities();
  if (!cap.supported) {
    const { supported: _s, ...unsupported } = cap;
    return { ok: false, unsupported, diagnostics: [{ code: 'unsupported-capability', severity: 'error', message: unsupported.message }] };
  }
  return validateControls(await adapter.listControls(), schema);
}

/** Reads values of mapped controls by exact tag. Returns undefined for missing or ambiguous (duplicate) controls. */
export async function readWordTemplate(adapter: WordTemplateReader, schema: WordTemplateSchema | WordTemplateContract): Promise<ReadResult> {
  const contract = asContract(schema);
  const cap = await adapter.capabilities();
  if (!cap.supported) {
    const { supported: _s, ...unsupported } = cap;
    return { ok: false, unsupported, values: {}, diagnostics: [{ code: 'unsupported-capability', severity: 'error', message: unsupported.message }] };
  }
  const controls = await adapter.listControls();
  const result = validateControls(controls, contract);
  const values: Record<string, string | boolean | undefined> = {};
  for (const f of contract.fields) {
    const found = controls.filter((c) => c.tag === f.tag);
    const c = found.length === 1 ? found[0] : undefined;
    values[f.id] = c === undefined ? undefined : c.type === 'CheckBox' && c.checked !== undefined ? c.checked : c.text;
  }
  return { ...result, values };
}

/**
 * Explicit mutation. Writes only fields present in `values`, only to controls whose tag exactly matches the schema.
 * Values are validated first; locked (cannotEdit) controls and invalid values are skipped and reported.
 */
export async function fillWordTemplate(
  adapter: WordTemplateWriter,
  values: Record<string, string | boolean>,
  schema: WordTemplateSchema | WordTemplateContract,
): Promise<FillResult> {
  const contract = asContract(schema);
  const cap = await adapter.capabilities();
  if (!cap.supported) {
    const { supported: _s, ...unsupported } = cap;
    return { ok: false, unsupported, fields: [], diagnostics: [{ code: 'unsupported-capability', severity: 'error', message: unsupported.message }] };
  }
  const diagnostics: Diagnostic[] = [];
  const byId = new Map(contract.fields.map((f) => [f.id, f]));
  for (const k of Object.keys(values))
    if (!byId.has(k)) diagnostics.push({ code: 'unknown-field', severity: 'error', fieldId: k, message: `"${k}" is not a field in the schema; nothing was written for it` });

  const controls = await adapter.listControls();
  const fields: FieldFillResult[] = [];
  const writes: ControlWrite[] = [];
  const owners = new Map<number, FieldFillResult>();
  for (const f of contract.fields) {
    if (!(f.id in values)) continue;
    const value = values[f.id] as string | boolean;
    const r: FieldFillResult = { fieldId: f.id, status: 'skipped', controlIds: [], diagnostics: [] };
    fields.push(r);
    const targets = controls.filter((c) => c.tag === f.tag);
    const base = { fieldId: f.id, tag: f.tag };
    if (targets.length === 0) {
      r.diagnostics.push({ ...base, code: 'missing-control', severity: 'error', message: `no content control tagged "${f.tag}"` });
      continue;
    }
    if (targets.length > countOf(f).max) {
      r.diagnostics.push({ ...base, code: 'duplicate-control', severity: 'error', actual: targets.length, message: `${targets.length} controls tagged "${f.tag}"; refusing an ambiguous write` });
      continue;
    }
    if (typeof value === 'string') {
      const err = checkValue(f.value, value);
      if (err) {
        r.diagnostics.push({ ...base, code: 'value-invalid', severity: 'error', property: 'value', message: `value for "${f.id}" ${err}` });
        continue;
      }
    }
    const locked = targets.filter((c) => c.cannotEdit);
    if (locked.length) {
      r.diagnostics.push({ ...base, code: 'control-locked', severity: 'error', controlId: locked[0]?.id, message: `"${f.tag}" is locked (cannotEdit)` });
      continue;
    }
    const wrong = targets.find((c) => (typeof value === 'boolean') !== (c.type === 'CheckBox'));
    if (wrong) {
      r.diagnostics.push({ ...base, code: 'wrong-type', severity: 'error', controlId: wrong.id, actual: wrong.type, message: `cannot write a ${typeof value} to ${wrong.type} control "${f.tag}"` });
      continue;
    }
    for (const c of targets) {
      writes.push({ controlId: c.id, value });
      r.controlIds.push(c.id);
      owners.set(c.id, r);
    }
  }

  if (writes.length) {
    let outcomes;
    try {
      outcomes = await adapter.write(writes);
    } catch (e) {
      outcomes = writes.map((w) => ({ controlId: w.controlId, ok: false, error: (e as Error).message }));
    }
    for (const r of owners.values()) r.status = 'written';
    for (const o of outcomes) {
      const r = owners.get(o.controlId);
      if (r && !o.ok) {
        r.status = 'failed';
        r.diagnostics.push({ code: 'write-failed', severity: 'error', fieldId: r.fieldId, controlId: o.controlId, message: `write failed: ${o.error ?? 'unknown error'}` });
      }
    }
  }
  const ok = diagnostics.length === 0 && fields.every((f) => f.status === 'written');
  return { ok, fields, diagnostics };
}
