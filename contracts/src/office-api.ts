import { EntityIdSchema } from '@ismou-workspace/contracts';
import { z } from 'zod';

/* Contract between the Office web client and its API. */

/** Route patterns of the Office API. */
export const OFFICE_API_PATHS = {
  /**
   * POST `DocumentOpening` → `DocumentOpeningResult`: starts an editing session on a file the
   * account reaches (`drive.item:read`), with the editor's configuration, signed for the Document
   * Server; or says why it can't.
   */
  documents: '/api/documents',
  /**
   * POST → 204: the editor is still open; the session (its account's) takes a fresh grant, so
   * that the Document Server can save the document whenever its last editor leaves.
   */
  sessionRenewal: '/api/documents/sessions/:session/renewal',
  /**
   * Called by the Document Server only, authenticated by its JWT (never a cookie):
   * GET → the session's file.
   */
  sessionContent: '/api/document-server/sessions/:session/content',
  /** POST: the Document Server's callback (saving), answered `{ "error": 0 }`. */
  sessionCallback: '/api/document-server/sessions/:session/callback',
  /** GET: a kind's icon (SVG), shown by other apps next to Office's actions. */
  kindIcon: '/icons/:file',
  /**
   * GET `?locale=`: the blank file new files of a kind start from (`/templates/document.docx`),
   * in that language (English otherwise). The core fetches it for the apps creating files.
   */
  kindTemplate: '/templates/:file',
} as const;

/** Prefix of the paths only the Document Server calls: exempt from CSRF, its JWT required. */
export const DOCUMENT_SERVER_PATH_PREFIX = '/api/document-server/';

/** The icon of a kind, as the manifest names it. */
export function kindIconPath(kind: string): `/icons/${string}.svg` {
  return `/icons/${kind}.svg`;
}

/**
 * A file to open: its provider, owner and id, and the share it is reached through; and the page
 * that sent the person here, if any.
 */
export const DocumentOpeningSchema = z.object({
  providerId: z.string().min(1),
  ownerId: z.string().min(1),
  id: EntityIdSchema,
  /** `<type>:<id>` of the shared entity, as a handle page's query names it, or `null`. */
  via: z.string().min(1).nullable(),
  /**
   * The page (another app's) the person came from: the editor's way back when the file's provider
   * shows it nowhere. Web pages only.
   */
  referrer: z
    .url({ protocol: /^https?$/ })
    .max(2048)
    .nullable()
    .optional(),
});

export type DocumentOpening = z.infer<typeof DocumentOpeningSchema>;

export const EDITOR_MODES = ['edit', 'view'] as const;

export type EditorMode = (typeof EDITOR_MODES)[number];

/**
 * How often an open editor renews its session (`sessionRenewal`): well within a grant's life
 * (12 hours), so a grant always outlives the last editor by hours.
 */
export const EDITOR_SESSION_RENEWAL_MS = 60 * 60 * 1000;

/** Everything the web client needs to show the editor. */
export const OfficeEditorSchema = z.object({
  /** The editing session: the editor renews it while open (`sessionRenewal`). */
  sessionId: z.string().min(1),
  /** The Document Server, as the browser reaches it: its `api.js` comes from there. */
  documentServerUrl: z.url(),
  /** The file: its name titles the browser tab, its kind's icon is the tab's. */
  document: z.object({
    name: z.string(),
    kind: z.string(),
    mode: z.enum(EDITOR_MODES),
    /** The way back: where the file's provider shows it, else where the person came from. */
    backUrl: z.url().nullable(),
  }),
  /**
   * The `DocsAPI.DocEditor` configuration, signed (its `token`) with the secret Office shares
   * with the Document Server: passed on as it is. Its look included.
   */
  config: z.record(z.string(), z.unknown()),
});

export type OfficeEditor = z.infer<typeof OfficeEditorSchema>;

/**
 * Why a file doesn't open: no Document Server is set up, it doesn't answer, it doesn't read this
 * type, the file is gone, or the account may not read it.
 */
export const OPENING_FAILURES = [
  'not-set-up',
  'not-responding',
  'unsupported',
  'missing',
  'forbidden',
] as const;

export type OpeningFailure = (typeof OPENING_FAILURES)[number];

/** A failure the page explains is an answer, not an HTTP error. */
export const DocumentOpeningResultSchema = z.discriminatedUnion('status', [
  z.object({ status: z.literal('opened'), editor: OfficeEditorSchema }),
  z.object({
    status: z.literal('failed'),
    reason: z.enum(OPENING_FAILURES),
    /** The file, when it could be read: its name for the header, its kind for the icon. */
    file: z.object({ name: z.string(), kind: z.string().nullable() }).nullable(),
  }),
]);

export type DocumentOpeningResult = z.infer<typeof DocumentOpeningResultSchema>;

/**
 * The file types Office opens, as its home page lists them (the server's tests hold this list to
 * what it opens).
 */
export const SUPPORTED_FILES = {
  documents: ['docx', 'odt', 'rtf', 'txt'],
  spreadsheets: ['xlsx', 'ods', 'csv'],
  presentations: ['pptx', 'odp'],
  forms: ['pdf'],
  viewOnly: ['md', 'vsdx', 'odg', 'doc', 'xls', 'ppt'],
} as const satisfies Record<string, readonly string[]>;

/** The shortest secret the Document Server and Office may share. */
export const DOCUMENT_SERVER_SECRET_MIN_LENGTH = 32;
