import { describe, expect, it, vi } from 'vitest';
import {
  createMemoryWordAdapter,
  createOfficeWordAdapter,
  defineWordTemplateContract,
  fillWordTemplate,
  readWordTemplate,
  validateControls,
  validateWordTemplate,
  WordContractSchemaError,
  type ContentControlLike,
  type ContentControlSnapshot,
  type WordContextLike,
  type WordLike,
} from '../src/index.js';

const cc = (id: number, tag: string, p: Partial<ContentControlSnapshot> = {}): ContentControlSnapshot => ({
  id, tag, title: tag, type: 'PlainText', text: '', cannotEdit: false, cannotDelete: false, ...p,
});

const contract = defineWordTemplateContract({
  fields: [
    { id: 'customer', tag: 'customer.name', type: ['PlainText', 'RichText'], value: { format: 'nonEmpty', maxLength: 40 } },
    { id: 'date', tag: 'invoice.date', type: 'DatePicker', value: { format: 'date' } },
    { id: 'terms', tag: 'terms', type: 'RichText', lock: { cannotDelete: true, cannotEdit: true }, required: true },
    { id: 'approved', tag: 'approved', type: 'CheckBox', required: false },
    { id: 'lines', tag: 'line.item', count: { min: 1, max: 5 }, required: true },
  ],
});

const good = () => [
  cc(1, 'customer.name', { text: 'Acme' }),
  cc(2, 'invoice.date', { type: 'DatePicker', text: '2026-11-30' }),
  cc(3, 'terms', { type: 'RichText', cannotEdit: true, cannotDelete: true, text: 'Net 30' }),
  cc(4, 'approved', { type: 'CheckBox', checked: false }),
  cc(5, 'line.item'),
  cc(6, 'line.item'),
];
const codes = (controls: ContentControlSnapshot[], s = contract) => validateControls(controls, s).diagnostics.map((d) => `${d.code}:${d.tag}`);

describe('defineWordTemplateContract', () => {
  it('rejects duplicate ids, duplicate tags and bad counts', () => {
    expect(() => defineWordTemplateContract({ fields: [{ id: 'a', tag: 'x' }, { id: 'a', tag: 'y' }] })).toThrow(/duplicate field id/);
    expect(() => defineWordTemplateContract({ fields: [{ id: 'a', tag: 'x' }, { id: 'b', tag: 'x' }] })).toThrow(/more than one field/);
    expect(() => defineWordTemplateContract({ fields: [{ id: 'a', tag: 'x', count: { min: 3, max: 1 } }] })).toThrow(WordContractSchemaError);
    expect(() => defineWordTemplateContract({ fields: [{ id: 'a', tag: '' }] })).toThrow(/tag/);
    expect(() => defineWordTemplateContract({ fields: [{ id: 'a', tag: 'x', value: { pattern: '(' } }] })).toThrow(/pattern/);
  });
  it('freezes the contract', () => {
    expect(Object.isFrozen(contract)).toBe(true);
    expect(Object.isFrozen(contract.fields[0])).toBe(true);
  });
});

describe('validateControls', () => {
  it('passes a matching document', () => {
    expect(validateControls(good(), contract)).toEqual({ ok: true, diagnostics: [] });
  });
  it('reports missing, duplicate, wrong-type, lock and unexpected controls deterministically', () => {
    const doc = good().filter((c) => c.tag !== 'invoice.date');
    doc.push(cc(7, 'customer.name', { text: 'Dup' }), cc(8, 'legacy.field'), cc(9, ''));
    doc.find((c) => c.tag === 'terms')!.cannotEdit = false;
    doc[0]!.type = 'Picture';
    expect(codes(doc)).toEqual([
      'duplicate-control:customer.name',
      'wrong-type:customer.name',
      'missing-control:invoice.date',
      'lock-mismatch:terms',
      'unexpected-control:legacy.field',
    ]);
    expect(codes(doc)).toEqual(codes(doc));
  });
  it('enforces cardinality ranges', () => {
    const many = [...good(), ...[10, 11, 12, 13].map((i) => cc(i, 'line.item'))];
    expect(codes(many)).toEqual(['duplicate-control:line.item']);
    const none = good().filter((c) => c.tag !== 'line.item');
    expect(codes(none)).toEqual(['missing-control:line.item']);
    const s = defineWordTemplateContract({ fields: [{ id: 'l', tag: 'l', count: { min: 2, max: 3 } }] });
    expect(codes([cc(1, 'l')], s)).toEqual(['too-few-controls:l']);
  });
  it('validates values without echoing them', () => {
    const doc = good();
    doc[0]!.text = 'x'.repeat(41);
    doc[1]!.text = '30/11/2026';
    const r = validateControls(doc, contract);
    expect(r.diagnostics.map((d) => d.message)).toEqual(['"customer.name" value longer than 40 characters', '"invoice.date" value is not an ISO date (YYYY-MM-DD)']);
    expect(JSON.stringify(r)).not.toContain('30/11/2026');
    expect(validateControls(doc, { ...contract, checkValues: false }).ok).toBe(true);
  });
  it('supports allowed values, patterns, formats and custom validators', () => {
    const s = defineWordTemplateContract({
      unexpected: 'error',
      fields: [
        { id: 'c', tag: 'c', value: { allowed: ['INR', 'USD'] } },
        { id: 'p', tag: 'p', value: { pattern: /^[A-Z]{5}\d{4}[A-Z]$/ } },
        { id: 'e', tag: 'e', value: { format: 'email' } },
        { id: 'n', tag: 'n', value: { format: 'integer', validate: (v) => (Number(v) > 100 ? 'exceeds 100' : undefined) } },
      ],
    });
    expect(codes([cc(1, 'c', { text: 'EUR' }), cc(2, 'p', { text: 'ABCDE1234F' }), cc(3, 'e', { text: 'a@b' }), cc(4, 'n', { text: '101' }), cc(5, 'z')], s)).toEqual([
      'value-invalid:c', 'value-invalid:e', 'value-invalid:n', 'unexpected-control:z',
    ]);
    expect(validateControls([cc(5, 'z')], { ...s, fields: [] }).ok).toBe(false);
  });
  it('treats title mismatches as warnings and respects unexpected severity', () => {
    const s = defineWordTemplateContract({ unexpected: 'ignore', fields: [{ id: 'a', tag: 'a', title: 'Customer' }] });
    const r = validateControls([cc(1, 'a', { title: 'Client' }), cc(2, 'other')], s);
    expect(r.ok).toBe(true);
    expect(r.diagnostics).toMatchObject([{ code: 'title-mismatch', severity: 'warning', expected: 'Customer', actual: 'Client' }]);
  });
});

describe('adapters: validate / read / fill', () => {
  it('validation is read-only', async () => {
    const a = createMemoryWordAdapter(good());
    const write = vi.spyOn(a, 'write');
    expect((await validateWordTemplate(a, contract)).ok).toBe(true);
    expect(write).not.toHaveBeenCalled();
  });
  it('returns a typed unsupported result', async () => {
    const a = createMemoryWordAdapter([], { supported: false, code: 'unsupported-capability', requirementSet: 'WordApi', minVersion: '1.3', message: 'nope' });
    const r = await validateWordTemplate(a, contract);
    expect(r).toMatchObject({ ok: false, unsupported: { requirementSet: 'WordApi', minVersion: '1.3' } });
    expect((await readWordTemplate(a, contract)).unsupported).toBeDefined();
    expect((await fillWordTemplate(a, { customer: 'x' }, contract)).unsupported).toBeDefined();
  });
  it('reads values by exact tag', async () => {
    const r = await readWordTemplate(createMemoryWordAdapter(good()), contract);
    expect(r.values).toEqual({ customer: 'Acme', date: '2026-11-30', terms: 'Net 30', approved: false, lines: undefined });
  });
  it('fills only mapped, valid, unlocked controls and reports per field', async () => {
    const a = createMemoryWordAdapter([...good(), cc(20, 'unmapped', { text: 'keep' })]);
    const r = await fillWordTemplate(a, { customer: 'Globex', approved: true, terms: 'changed', date: 'tomorrow', ghost: 'x' }, contract);
    expect(r.ok).toBe(false);
    expect(r.fields.map((f) => [f.fieldId, f.status, f.diagnostics.map((d) => d.code)])).toEqual([
      ['customer', 'written', []],
      ['date', 'skipped', ['value-invalid']],
      ['terms', 'skipped', ['control-locked']],
      ['approved', 'written', []],
    ]);
    expect(r.diagnostics.map((d) => d.code)).toEqual(['unknown-field']);
    expect(a.controls.find((c) => c.id === 1)?.text).toBe('Globex');
    expect(a.controls.find((c) => c.id === 4)?.checked).toBe(true);
    expect(a.controls.find((c) => c.id === 3)?.text).toBe('Net 30');
    expect(a.controls.find((c) => c.id === 20)?.text).toBe('keep');
  });
  it('refuses ambiguous and type-incompatible writes, surfaces write failures', async () => {
    const a = createMemoryWordAdapter([...good(), cc(7, 'customer.name')]);
    const r = await fillWordTemplate(a, { customer: 'x', approved: 'yes' }, contract);
    expect(r.fields.map((f) => f.diagnostics[0]?.code)).toEqual(['duplicate-control', 'wrong-type']);
    const b = createMemoryWordAdapter(good());
    b.write = async () => { throw new Error('GeneralException'); };
    const f = await fillWordTemplate(b, { customer: 'Globex' }, contract);
    expect(f.fields[0]).toMatchObject({ status: 'failed', diagnostics: [{ code: 'write-failed', message: 'write failed: GeneralException' }] });
  });
});

describe('createOfficeWordAdapter', () => {
  function fakeWord(items: Array<Partial<ContentControlLike>>, sync = vi.fn(async () => {})) {
    const controls = items.map((i, n) => ({ id: n + 1, tag: '', title: '', type: 'PlainText', text: '', cannotEdit: false, cannotDelete: false, insertText: vi.fn(), ...i })) as ContentControlLike[];
    const load = vi.fn();
    const ctx: WordContextLike = { document: { contentControls: { items: controls, load, getById: (id) => controls.find((c) => c.id === id)! } }, sync };
    const run = vi.fn(async <T,>(b: (c: WordContextLike) => Promise<T>) => b(ctx));
    return { word: { run } as unknown as WordLike, controls, load, sync, run };
  }
  const office = (max: number) => ({ context: { requirements: { isSetSupported: (_n: string, v?: string) => Number(v ?? '1.1') <= max } } });

  it('detects missing Word API and unsupported requirement sets', async () => {
    expect(await createOfficeWordAdapter({ word: null, office: null }).capabilities()).toMatchObject({ supported: false, requirementSet: 'WordApi' });
    const f = fakeWord([]);
    expect(await createOfficeWordAdapter({ word: f.word, office: office(1.2), minVersion: '1.3' }).capabilities()).toMatchObject({ supported: false, minVersion: '1.3' });
    expect(await createOfficeWordAdapter({ word: f.word, office: office(1.3) }).capabilities()).toEqual({ supported: true });
  });
  it('lists controls with a single batched sync', async () => {
    const f = fakeWord([{ tag: 'a', text: 'x' }, { tag: 'b', type: 'CheckBox', checkboxContentControl: { isChecked: true } }]);
    const list = await createOfficeWordAdapter({ word: f.word, office: office(1.7) }).listControls();
    expect(f.sync).toHaveBeenCalledTimes(1);
    expect(f.load.mock.calls[0]?.[0]).toContain('checkboxContentControl/isChecked');
    expect(list[1]).toMatchObject({ tag: 'b', checked: true });
    await createOfficeWordAdapter({ word: f.word, office: office(1.3) }).listControls();
    expect(f.load.mock.calls[1]?.[0]).not.toContain('checkbox');
  });
  it('writes text and checkbox values in one sync and propagates sync errors', async () => {
    const f = fakeWord([{ tag: 'a' }, { tag: 'b', type: 'CheckBox', checkboxContentControl: { isChecked: false } }]);
    const a = createOfficeWordAdapter({ word: f.word, office: office(1.7) });
    expect(await a.write([{ controlId: 1, value: 'hi' }, { controlId: 2, value: true }])).toEqual([{ controlId: 1, ok: true }, { controlId: 2, ok: true }]);
    expect(f.controls[0]?.insertText).toHaveBeenCalledWith('hi', 'Replace');
    expect(f.controls[1]?.checkboxContentControl?.isChecked).toBe(true);
    expect(f.sync).toHaveBeenCalledTimes(1);
    const old = createOfficeWordAdapter({ word: f.word, office: office(1.3) });
    expect(await old.write([{ controlId: 2, value: false }])).toMatchObject([{ ok: false, error: expect.stringMatching(/1\.7/) }]);
    const bad = fakeWord([{ tag: 'a' }], vi.fn(async () => { throw new Error('ItemNotFound'); }));
    await expect(createOfficeWordAdapter({ word: bad.word, office: office(1.7) }).write([{ controlId: 1, value: 'x' }])).rejects.toThrow('ItemNotFound');
  });
});
