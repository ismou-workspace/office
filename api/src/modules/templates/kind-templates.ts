import { readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { isLocale, type Locale } from '@ismou-workspace/contracts';
import { DRIVE_FILE_KINDS, type DriveFileKind } from '@ismou-workspace/drive-contracts';

/*
 * New files start from ONLYOFFICE's own blank templates (github.com/ONLYOFFICE/
 * document-templates, `new/<locale>/new.*`, Apache-2.0: see `templates/NOTICE`), one per
 * language: their styles, paper size and fonts follow it. Office serves them; the drive copies
 * one (through the core) when someone creates a file of the kind, named after it.
 */

/** The kinds new files start from a template of: its file, and the type it is served with. */
export const KIND_TEMPLATES = {
  document: { file: 'document.docx', contentType: DRIVE_FILE_KINDS.document[0] },
  spreadsheet: { file: 'spreadsheet.xlsx', contentType: DRIVE_FILE_KINDS.spreadsheet[0] },
  presentation: { file: 'presentation.pptx', contentType: DRIVE_FILE_KINDS.presentation[0] },
  form: { file: 'form.pdf', contentType: DRIVE_FILE_KINDS.form[0] },
} as const satisfies Partial<Record<DriveFileKind, { file: string; contentType: string }>>;

export type TemplateKind = keyof typeof KIND_TEMPLATES;

/** The template of a kind, as the manifest names it (`/templates/document.docx`). */
export function kindTemplatePath(kind: TemplateKind): `/templates/${string}` {
  return `/templates/${KIND_TEMPLATES[kind].file}`;
}

/** The template a file name designates (`document.docx`), if any. */
export function templateNamed(file: string): (typeof KIND_TEMPLATES)[TemplateKind] | undefined {
  return Object.values(KIND_TEMPLATES).find((template) => template.file === file);
}

/** The language of a template: the one asked (`fr`, `fr-FR`) when Office has it, else English. */
export function templateLocale(asked: string | undefined): Locale {
  const language = asked?.split('-')[0]?.toLowerCase() ?? '';
  return isLocale(language) ? language : 'en';
}

export interface KindTemplatesOptions {
  /** `<locale>/<file>` for every locale and template. */
  templatesFolder: string;
}

export function createKindTemplates({ templatesFolder }: KindTemplatesOptions) {
  return {
    /** A template's bytes, in a language. */
    async read(file: string, locale: Locale): Promise<Uint8Array<ArrayBuffer>> {
      return new Uint8Array(await readFile(join(templatesFolder, locale, file)));
    },
  };
}

export type KindTemplates = ReturnType<typeof createKindTemplates>;
