// Format templates (user request 2026-12-31): a name for a document's format — paper, margins, fonts, body size, line
// spacing, numbering (settings.ts); never its text. A new document takes the default template, or the one chosen for it;
// what it takes is its own from then on. Kept between sessions like the library's state, in every edition.
import type { Node } from "prosemirror-model";
import { create } from "zustand";
import { createJSONStorage, persist } from "zustand/middleware";
import { chosenSettings, DOCUMENT_SETTING_ATTRS, documentSchema, setDocumentSettings, type DocumentSettings } from "../../../visualtex-document/src/index.ts";
import { safeStorage } from "../runtime/safeStorage";

/** The settings the document chose itself; one it left out stays the built-in one. */
export type TemplateFormat = Partial<DocumentSettings>;

export interface DocumentTemplate {
  id: string;
  name: string;
  format: TemplateFormat;
}

interface DocumentTemplateState {
  templates: DocumentTemplate[];
  /** what a new document takes; null: the built-in format */
  defaultId: string | null;
  /** A template of that name takes the new format. */
  save: (name: string, format: TemplateFormat) => void;
  remove: (id: string) => void;
  setDefault: (id: string | null) => void;
}

const NAMES = Object.keys(DOCUMENT_SETTING_ATTRS) as Array<keyof DocumentSettings>;

/** The document's format as a template keeps it. */
export function formatOf(doc: Node): TemplateFormat {
  return Object.fromEntries([...chosenSettings(doc)].map((name) => [name, doc.attrs[name]]));
}

/** Every setting of the format, null where the built-in one stays: what the document had chosen goes. */
const allSettings = (format: TemplateFormat) => Object.fromEntries(NAMES.map((name) => [name, format[name] ?? null]));

export const sameFormat = (a: TemplateFormat, b: TemplateFormat) => NAMES.every((name) => (a[name] ?? null) === (b[name] ?? null));

/** The open document takes the format (one undo step). */
export const applyFormat = (format: TemplateFormat) => setDocumentSettings(allSettings(format) as Partial<DocumentSettings>);

/** An empty document with the format. */
export const emptyDocumentWith = (format: TemplateFormat): Node =>
  documentSchema.nodes.doc.create(allSettings(format), documentSchema.nodes.paragraph.create());

export const useDocumentTemplateStore = create<DocumentTemplateState>()(
  persist(
    (set) => ({
      templates: [],
      defaultId: null,
      save: (name, format) =>
        set((state) => {
          const old = state.templates.find((template) => template.name === name);
          const made = { id: old?.id ?? `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`, name, format };
          return { templates: old ? state.templates.map((template) => (template === old ? made : template)) : [...state.templates, made] };
        }),
      remove: (id) =>
        set((state) => ({ templates: state.templates.filter((template) => template.id !== id), defaultId: state.defaultId === id ? null : state.defaultId })),
      setDefault: (defaultId) => set({ defaultId }),
    }),
    {
      name: "visualtex.document-templates.v1",
      storage: createJSONStorage(() => safeStorage),
      partialize: (state) => ({ templates: state.templates, defaultId: state.defaultId }),
    },
  ),
);

/** The format of a new document: the template's, the default's (undefined) or the built-in one (null). */
export function newDocumentFormat(id?: string | null): TemplateFormat {
  const { templates, defaultId } = useDocumentTemplateStore.getState();
  const wanted = id === undefined ? defaultId : id;
  return templates.find((template) => template.id === wanted)?.format ?? {};
}
