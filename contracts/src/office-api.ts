import { EntityIdSchema, type LiveTopic, WebUrlSchema } from '@ismou-workspace/contracts';
import { z } from 'zod';

/* Contract between the Office web client and its API. */

/** Route patterns of the Office API. */
export const OFFICE_API_PATHS = {
  /**
   * POST `DocumentOpening` → `OfficeEditor`: starts an editing session on a file the account
   * reaches (`drive.item:read`): the editor's configuration, signed for the Document Server.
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
  /**
   * GET → `DocumentServerSettings`; PUT `DocumentServerInput` → `DocumentServerSettings`;
   * DELETE → 204: the Document Server Office uses, for administrators of the platform's apps only.
   */
  documentServerSettings: '/api/settings/document-server',
} as const;

/**
 * The topics of the app's own data (live updates): its server reports them when that data
 * changes, and they root the query keys of that data in its web client.
 */
export const OFFICE_TOPICS = {
  /** The Document Server Office uses (`DocumentServerSettings`), the same for every account. */
  documentServer: 'document-server',
} as const satisfies Record<string, LiveTopic>;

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
  }),
  /**
   * The `DocsAPI.DocEditor` configuration, signed (its `token`) with the secret Office shares
   * with the Document Server: passed on as it is. Its look (theme, logo, way back) included.
   */
  config: z.record(z.string(), z.unknown()),
});

export type OfficeEditor = z.infer<typeof OfficeEditorSchema>;

/**
 * The Document Server Office uses, as administrators see it: its addresses, and the last
 * characters of the secret it shares with Office (which never leaves the server).
 */
export const DocumentServerSettingsSchema = z.object({
  configured: z.boolean(),
  /** As browsers reach it: the editor loads from there. */
  url: z.string().nullable(),
  /** As Office's server reaches it, when not at `url` (a private network). */
  internalUrl: z.string().nullable(),
  /** Office as the Document Server reaches it, when not at its public URL. */
  callbackUrl: z.string().nullable(),
  /** The last characters of the shared secret, to recognize it. */
  secretHint: z.string().nullable(),
  /** Office's public URL: where the Document Server reaches it unless told otherwise. */
  officeUrl: z.string(),
  updatedAt: z.iso.datetime().nullable(),
});

export type DocumentServerSettings = z.infer<typeof DocumentServerSettingsSchema>;

/** A base URL: its path kept (a server behind a prefix), without trailing slash. */
const BaseUrlSchema = WebUrlSchema.transform((value) => {
  const url = new URL(value);
  return `${url.origin}${url.pathname.replace(/\/+$/, '')}`;
});

/** The shortest secret the Document Server and Office may share. */
export const DOCUMENT_SERVER_SECRET_MIN_LENGTH = 32;

export const DocumentServerInputSchema = z.object({
  url: BaseUrlSchema,
  internalUrl: BaseUrlSchema.nullable().default(null),
  callbackUrl: BaseUrlSchema.nullable().default(null),
  /** The Document Server's `JWT_SECRET`. Left out, the saved one stays. */
  secret: z.string().trim().min(DOCUMENT_SERVER_SECRET_MIN_LENGTH).max(500).optional(),
});

export type DocumentServerInput = z.input<typeof DocumentServerInputSchema>;
