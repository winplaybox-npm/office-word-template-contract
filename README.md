# office-word-template-contract

Declarative, typed contracts for **Word content controls** in Office.js add-ins. Validate a template's live content-control structure **read-only** before your add-in reads or fills business fields, then fill only explicitly mapped controls.

- Core validator is independent of Office.js: unit-test it in Node with a snapshot or the in-memory adapter.
- Validation never mutates the document. Writes happen only through an explicit `fillWordTemplate` call.
- Deterministic, structured diagnostics with stable codes. Field **values are never echoed** in diagnostics.
- No telemetry, no network, no document uploads. Office.js is not bundled.

## Install

```sh
npm install office-word-template-contract
```

## Define a contract

```ts
import { defineWordTemplateContract } from 'office-word-template-contract';

export const invoice = defineWordTemplateContract({
  unexpected: 'warning', // 'ignore' | 'info' | 'warning' | 'error' for controls not in the schema
  fields: [
    { id: 'customer', tag: 'customer.name', type: ['PlainText', 'RichText'], value: { format: 'nonEmpty', maxLength: 80 } },
    { id: 'date', tag: 'invoice.date', type: 'DatePicker', value: { format: 'date' } },
    { id: 'currency', tag: 'currency', type: 'DropDownList', value: { allowed: ['INR', 'USD'] } },
    { id: 'terms', tag: 'terms', type: 'RichText', lock: { cannotEdit: true, cannotDelete: true } },
    { id: 'approved', tag: 'approved', type: 'CheckBox', required: false },
    { id: 'lines', tag: 'line.item', count: { min: 1, max: 50 } },
  ],
});
```

`defineWordTemplateContract` throws `WordContractSchemaError` for duplicate IDs, a tag mapped by two fields, invalid counts or invalid patterns, and returns a frozen contract.

## Validate (read-only)

```ts
import { createOfficeWordAdapter, validateWordTemplate } from 'office-word-template-contract';

await Office.onReady();
const result = await validateWordTemplate(createOfficeWordAdapter(), invoice);
if (result.unsupported) showHostError(result.unsupported.message);
else if (!result.ok) showDiagnostics(result.diagnostics);
```

## Read and fill

```ts
const { values } = await readWordTemplate(adapter, invoice); // { customer: 'Acme', approved: false, ... }

const fill = await fillWordTemplate(adapter, { customer: 'Globex', approved: true }, invoice);
for (const f of fill.fields) console.log(f.fieldId, f.status); // 'written' | 'skipped' | 'failed'
```

`fillWordTemplate`:

- writes only keys present in `values` and only to controls whose tag exactly matches the schema; unrelated controls are never touched;
- validates each value against its constraints first;
- skips locked (`cannotEdit`) controls, ambiguous duplicate tags and type mismatches (boolean ↔ `CheckBox`);
- reports unknown keys as `unknown-field`;
- uses `insertText(value, 'Replace')`, so the control's own formatting is kept where the host allows. Titles and placeholder text are not changed.

## Schema reference

| Field | Meaning |
| --- | --- |
| `id` | Unique schema ID, used as the key in read/fill values. |
| `tag` | Exact content-control tag. |
| `title` | Expected title (mismatch is a warning). |
| `type` | `RichText`, `PlainText`, `CheckBox`, `DatePicker`, `ComboBox`, `DropDownList`, `Picture`, `Group`, `RepeatingSection`, `BuildingBlockGallery` or a list. |
| `required` | Default `true`. |
| `count` | `{ min, max }`. Default `{ min: required ? 1 : 0, max: 1 }`; more controls than `max` is `duplicate-control`. |
| `lock` | `{ cannotEdit?, cannotDelete? }` expectations. |
| `value` | `minLength`, `maxLength`, `pattern`, `allowed`, `format` (`nonEmpty`, `date`, `email`, `number`, `integer`), `validate(value) => message \| undefined`. |

Schema options: `unexpected` (default `warning`), `ignoreUntagged` (default `true`), `checkValues` (default `true`).

## Diagnostic codes

`missing-control`, `too-few-controls`, `duplicate-control`, `unexpected-control`, `wrong-type`, `title-mismatch`, `lock-mismatch`, `value-invalid`, `unknown-field`, `control-locked`, `write-failed`, `unsupported-capability`.

Each diagnostic has `code`, `severity`, `message` and, where relevant, `fieldId`, `tag`, `title`, `controlId`, `property`, `expected` and `actual`. `result.ok` is false when any diagnostic has severity `error`.

## Host support

| Capability | Requirement set |
| --- | --- |
| List/validate/read text controls, text fill | WordApi 1.1 (configurable with `minVersion`) |
| Checkbox state read/write | WordApi 1.7 (detected automatically; skipped or reported otherwise) |

The Office adapter performs one `Word.run` and one `context.sync()` per list or write call. Unsupported hosts return a typed `unsupported` result instead of throwing.

Content-control behaviour differs slightly between Word on the web, Windows and macOS (e.g. rich-text formatting on replace). Test on every host you support.

## Testing without Office

```ts
import { createMemoryWordAdapter, validateControls } from 'office-word-template-contract';

validateControls([{ id: 1, tag: 'customer.name', title: 'Customer', type: 'PlainText', text: 'Acme', cannotEdit: false, cannotDelete: false }], invoice);
```

## Non-goals

No DOCX generation, OOXML parsing, layout, signatures or storage. Unmatched controls are never deleted or restructured. Not a legal, records-management or accessibility compliance tool.

## License

MIT
