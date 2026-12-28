import { createHash } from 'node:crypto';
import type { EntityRef } from '@ismou-workspace/contracts';
import type { DriveFileKind } from '@ismou-workspace/drive-contracts';

/*
 * What the ONLYOFFICE Document Server does with each kind of file
 * (api.onlyoffice.com/docs/docs-api/usage-api/config: `documentType` and the formats of each).
 */

/** The kinds Office supports, in the order other apps list them. */
export const SUPPORTED_KINDS = [
  'document',
  'spreadsheet',
  'presentation',
  'form',
  'pdf',
  'markdown',
  'diagram',
] as const satisfies readonly DriveFileKind[];

/** The kinds Office opens. Diagrams only show: the Document Server views Visio, never edits it. */
export const OPENED_KINDS = [
  'document',
  'spreadsheet',
  'presentation',
  'pdf',
  'markdown',
  'diagram',
] as const satisfies readonly DriveFileKind[];

/** The kinds Office draws a picture of (their first page). */
export const PREVIEWED_KINDS = OPENED_KINDS;

export type DocumentType = 'word' | 'cell' | 'slide' | 'pdf' | 'diagram';

/** Each editor of the Document Server, and the file types (extensions) it opens. */
const DOCUMENT_TYPES: Readonly<Record<DocumentType, readonly string[]>> = {
  word: [
    'doc',
    'docm',
    'docx',
    'dot',
    'dotm',
    'dotx',
    'epub',
    'fb2',
    'fodt',
    'htm',
    'html',
    'md',
    'mht',
    'mhtml',
    'odt',
    'ott',
    'pages',
    'rtf',
    'stw',
    'sxw',
    'txt',
    'wps',
    'wpt',
  ],
  cell: [
    'csv',
    'et',
    'ett',
    'fods',
    'numbers',
    'ods',
    'ots',
    'sxc',
    'xls',
    'xlsb',
    'xlsm',
    'xlsx',
    'xlt',
    'xltm',
    'xltx',
  ],
  slide: [
    'dps',
    'dpt',
    'fodp',
    'key',
    'odg',
    'odp',
    'otp',
    'pot',
    'potm',
    'potx',
    'pps',
    'ppsm',
    'ppsx',
    'ppt',
    'pptm',
    'pptx',
    'sxi',
  ],
  pdf: ['djvu', 'ofd', 'oxps', 'pdf', 'xps'],
  diagram: ['vsdm', 'vsdx', 'vssm', 'vssx', 'vstm', 'vstx'],
};

/**
 * The file types the Document Server edits and saves back as they are: anything else opens to
 * read only (saving it would change its format under its name).
 */
const EDITABLE_FILE_TYPES = new Set([
  'docx',
  'docm',
  'dotx',
  'odt',
  'ott',
  'rtf',
  'txt',
  'xlsx',
  'xlsm',
  'xltx',
  'ods',
  'ots',
  'csv',
  'pptx',
  'pptm',
  'potx',
  'odp',
  'otp',
  'pdf',
]);

/** A file type for a file whose name says none. */
const FILE_TYPES_BY_CONTENT_TYPE: Readonly<Record<string, string>> = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
  'application/msword': 'doc',
  'application/vnd.oasis.opendocument.text': 'odt',
  'application/rtf': 'rtf',
  'text/plain': 'txt',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx',
  'application/vnd.ms-excel': 'xls',
  'application/vnd.oasis.opendocument.spreadsheet': 'ods',
  'text/csv': 'csv',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'pptx',
  'application/vnd.ms-powerpoint': 'ppt',
  'application/vnd.oasis.opendocument.presentation': 'odp',
  'application/pdf': 'pdf',
  'text/markdown': 'md',
  'application/vnd.ms-visio.drawing.main+xml': 'vsdx',
  'application/vnd.oasis.opendocument.graphics': 'odg',
};

/** The content type a file type is saved with (a new version keeps its file's own anyway). */
export function contentTypeOf(fileType: string): string {
  return (
    Object.entries(FILE_TYPES_BY_CONTENT_TYPE).find(([, type]) => type === fileType)?.[0] ??
    'application/octet-stream'
  );
}

export interface DocumentFormat {
  /** The extension the Document Server knows the file by (`docx`). */
  fileType: string;
  documentType: DocumentType;
  /** It edits and saves the file in its own format. */
  editable: boolean;
}

function documentTypeOf(fileType: string): DocumentType | undefined {
  return (Object.keys(DOCUMENT_TYPES) as DocumentType[]).find((type) =>
    DOCUMENT_TYPES[type].includes(fileType),
  );
}

/**
 * How the Document Server takes a file of a kind: from its name's extension, or its content type
 * when the name has none it knows. `undefined` when it can't open it. Diagrams and Markdown only
 * show: Visio can't be edited, and Markdown would be saved as a document.
 */
export function documentFormat(
  { name, contentType }: { name: string; contentType: string | null },
  kind: DriveFileKind,
): DocumentFormat | undefined {
  const dot = name.lastIndexOf('.');
  const extension = dot > 0 ? name.slice(dot + 1).toLowerCase() : '';
  const type = contentType?.split(';')[0]?.trim().toLowerCase() ?? '';
  const fileType = documentTypeOf(extension) ? extension : FILE_TYPES_BY_CONTENT_TYPE[type];
  const documentType = fileType && documentTypeOf(fileType);
  if (!fileType || !documentType) return undefined;
  const readOnly = kind === 'diagram' || kind === 'markdown';
  return { fileType, documentType, editable: !readOnly && EDITABLE_FILE_TYPES.has(fileType) };
}

/** A key the Document Server may hold: letters, digits and `-._=`, 128 characters at most. */
function hashKey(parts: readonly (string | null)[]): string {
  return createHash('sha256').update(JSON.stringify(parts)).digest('base64url');
}

/**
 * The Document Server's key of a version of a file: the same for everyone opening that version
 * (they edit it together), another one once it changed.
 */
export function documentKey(ref: EntityRef, updatedAt: string | null): string {
  return hashKey([ref.type, ref.providerId, ref.ownerId, ref.id, updatedAt]);
}

/** A conversion's key: apart from the editing keys, whose cached files it must not touch. */
export function previewKey(ref: EntityRef, updatedAt: string | null): string {
  return `preview-${hashKey(['preview', ref.type, ref.providerId, ref.ownerId, ref.id, updatedAt])}`;
}
