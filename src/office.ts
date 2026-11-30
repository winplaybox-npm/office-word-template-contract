import type { CapabilityResult, ContentControlSnapshot, ControlWrite, WordTemplateWriter, WriteOutcome } from './types.js';

/* Minimal structural views of the Office.js globals. Office.js is never bundled or imported. */
interface CheckboxLike {
  isChecked: boolean;
}
export interface ContentControlLike {
  id: number;
  tag: string;
  title: string;
  type: string;
  text: string;
  cannotEdit: boolean;
  cannotDelete: boolean;
  checkboxContentControl?: CheckboxLike;
  insertText(text: string, location: 'Replace'): unknown;
}
export interface WordContextLike {
  document: {
    contentControls: {
      items: ContentControlLike[];
      load(props: string): unknown;
      getById(id: number): ContentControlLike;
    };
  };
  sync(): Promise<void>;
}
export interface WordLike {
  run<T>(batch: (context: WordContextLike) => Promise<T>): Promise<T>;
}
export interface OfficeRequirementsLike {
  context?: { requirements?: { isSetSupported(name: string, version?: string): boolean } };
}

export interface OfficeWordAdapterOptions {
  /** Defaults to globalThis.Word, resolved on each call. */
  word?: WordLike | null;
  /** Defaults to globalThis.Office. */
  office?: OfficeRequirementsLike | null;
  /** Minimum WordApi version for reading. Default "1.1". */
  minVersion?: string;
}

const CHECKBOX_SET = '1.7';
const BASE_PROPS = 'items/id,items/tag,items/title,items/type,items/text,items/cannotEdit,items/cannotDelete';

/** Office.js adapter. One Word.run + one sync per list/write call to minimize host round-trips. */
export function createOfficeWordAdapter(options: OfficeWordAdapterOptions = {}): WordTemplateWriter {
  const g = globalThis as { Word?: WordLike; Office?: OfficeRequirementsLike };
  const word = () => (options.word === undefined ? g.Word : options.word) ?? null;
  const office = () => (options.office === undefined ? g.Office : options.office) ?? null;
  const minVersion = options.minVersion ?? '1.1';
  const supports = (v: string) => office()?.context?.requirements?.isSetSupported('WordApi', v) === true;

  const need = (): WordLike => {
    const w = word();
    if (!w) throw new Error('Word API is not available');
    return w;
  };

  return {
    async capabilities(): Promise<CapabilityResult> {
      if (!word()) return { supported: false, code: 'unsupported-capability', requirementSet: 'WordApi', minVersion, message: 'Word JavaScript API is not loaded (not running in Word?)' };
      if (!supports(minVersion))
        return { supported: false, code: 'unsupported-capability', requirementSet: 'WordApi', minVersion, message: `this Word host does not support WordApi ${minVersion}` };
      return { supported: true };
    },
    async listControls(): Promise<ContentControlSnapshot[]> {
      const withCheckbox = supports(CHECKBOX_SET);
      return need().run(async (ctx) => {
        const ccs = ctx.document.contentControls;
        ccs.load(withCheckbox ? `${BASE_PROPS},items/checkboxContentControl/isChecked` : BASE_PROPS);
        await ctx.sync();
        return ccs.items.map((c) => {
          const snap: ContentControlSnapshot = { id: c.id, tag: c.tag ?? '', title: c.title ?? '', type: c.type, text: c.text ?? '', cannotEdit: !!c.cannotEdit, cannotDelete: !!c.cannotDelete };
          if (withCheckbox && c.type === 'CheckBox' && c.checkboxContentControl) snap.checked = c.checkboxContentControl.isChecked;
          return snap;
        });
      });
    },
    async write(writes: ControlWrite[]): Promise<WriteOutcome[]> {
      if (writes.some((w) => typeof w.value === 'boolean') && !supports(CHECKBOX_SET))
        return writes.map((w) => ({ controlId: w.controlId, ok: typeof w.value !== 'boolean', ...(typeof w.value === 'boolean' ? { error: `checkbox writes need WordApi ${CHECKBOX_SET}` } : {}) }));
      return need().run(async (ctx) => {
        for (const w of writes) {
          const cc = ctx.document.contentControls.getById(w.controlId);
          if (typeof w.value === 'boolean') (cc.checkboxContentControl as CheckboxLike).isChecked = w.value;
          else cc.insertText(w.value, 'Replace');
        }
        await ctx.sync();
        return writes.map((w) => ({ controlId: w.controlId, ok: true }));
      });
    },
  };
}

/** In-memory adapter for tests and fixtures. Records writes on the snapshot objects. */
export function createMemoryWordAdapter(controls: ContentControlSnapshot[], capability: CapabilityResult = { supported: true }): WordTemplateWriter & { controls: ContentControlSnapshot[] } {
  return {
    controls,
    capabilities: async () => capability,
    listControls: async () => controls.map((c) => ({ ...c })),
    write: async (writes) =>
      writes.map((w) => {
        const c = controls.find((x) => x.id === w.controlId);
        if (!c) return { controlId: w.controlId, ok: false, error: 'control not found' };
        if (typeof w.value === 'boolean') c.checked = w.value;
        else c.text = w.value;
        return { controlId: w.controlId, ok: true };
      }),
  };
}
