export type ContentControlType =
  | 'RichText'
  | 'PlainText'
  | 'CheckBox'
  | 'DatePicker'
  | 'ComboBox'
  | 'DropDownList'
  | 'Picture'
  | 'Group'
  | 'RepeatingSection'
  | 'BuildingBlockGallery'
  | 'Unknown';

/** Host-independent view of one Word content control. */
export interface ContentControlSnapshot {
  id: number;
  tag: string;
  title: string;
  type: ContentControlType | string;
  text: string;
  cannotEdit: boolean;
  cannotDelete: boolean;
  /** Checkbox state when the host exposes it (WordApi 1.7+). */
  checked?: boolean;
}

export type ValueFormat = 'nonEmpty' | 'date' | 'email' | 'number' | 'integer';

export interface ValueConstraint {
  minLength?: number;
  maxLength?: number;
  pattern?: RegExp | string;
  allowed?: string[];
  format?: ValueFormat;
  /** Return an error message (without echoing the value) or undefined when valid. */
  validate?: (value: string) => string | undefined;
}

export interface FieldSchema {
  /** Stable, unique schema ID used as the key for read/fill values. */
  id: string;
  /** Exact content-control tag. */
  tag: string;
  title?: string;
  type?: ContentControlType | ContentControlType[];
  /** Default true. */
  required?: boolean;
  /** Allowed number of controls with this tag. Default { min: required ? 1 : 0, max: 1 }. */
  count?: { min?: number; max?: number };
  lock?: { cannotEdit?: boolean; cannotDelete?: boolean };
  value?: ValueConstraint;
}

export interface WordTemplateSchema {
  fields: FieldSchema[];
  /** Severity for controls whose tag is not in the schema. Default 'warning'. */
  unexpected?: 'ignore' | 'info' | 'warning' | 'error';
  /** Ignore controls with an empty tag when reporting unexpected controls. Default true. */
  ignoreUntagged?: boolean;
  /** Validate current values against `value` constraints. Default true. */
  checkValues?: boolean;
}

export interface WordTemplateContract extends WordTemplateSchema {
  readonly __contract: true;
}

export type Severity = 'error' | 'warning' | 'info';

export type DiagnosticCode =
  | 'missing-control'
  | 'too-few-controls'
  | 'duplicate-control'
  | 'unexpected-control'
  | 'wrong-type'
  | 'title-mismatch'
  | 'lock-mismatch'
  | 'value-invalid'
  | 'unknown-field'
  | 'control-locked'
  | 'write-failed'
  | 'unsupported-capability';

export interface Diagnostic {
  code: DiagnosticCode;
  severity: Severity;
  message: string;
  fieldId?: string;
  tag?: string;
  title?: string;
  controlId?: number;
  property?: string;
  expected?: unknown;
  actual?: unknown;
}

export interface Unsupported {
  code: 'unsupported-capability';
  requirementSet: string;
  minVersion: string;
  message: string;
}

export type CapabilityResult = { supported: true } | ({ supported: false } & Unsupported);

/** Read-only adapter. */
export interface WordTemplateReader {
  capabilities(): Promise<CapabilityResult>;
  listControls(): Promise<ContentControlSnapshot[]>;
}

export interface ControlWrite {
  controlId: number;
  value: string | boolean;
}

export interface WriteOutcome {
  controlId: number;
  ok: boolean;
  error?: string;
}

/** Write adapter, kept separate so validation code never holds write access. */
export interface WordTemplateWriter extends WordTemplateReader {
  write(writes: ControlWrite[]): Promise<WriteOutcome[]>;
}

export interface ValidationResult {
  ok: boolean;
  diagnostics: Diagnostic[];
  unsupported?: Unsupported;
}

export interface ReadResult extends ValidationResult {
  values: Record<string, string | boolean | undefined>;
}

export interface FieldFillResult {
  fieldId: string;
  status: 'written' | 'skipped' | 'failed';
  controlIds: number[];
  diagnostics: Diagnostic[];
}

export interface FillResult {
  ok: boolean;
  fields: FieldFillResult[];
  diagnostics: Diagnostic[];
  unsupported?: Unsupported;
}
