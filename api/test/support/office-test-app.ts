import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { platformTables } from '@ismou-workspace/app-server';
import { createTestAppSession, createTestCore } from '@ismou-workspace/app-server/testing';
import {
  APP_PROTOCOL_PATHS,
  CORE_API_PATHS,
  ENTITY_PARAMS,
  type EntityResult,
  fillPath,
  type HandledActionCall,
  type Locale,
  parsePointer,
} from '@ismou-workspace/contracts';
import {
  DRIVE_FILE_PART,
  DRIVE_ITEM_OPERATIONS,
  DRIVE_ITEM_TYPE_ID,
  type DriveItem,
} from '@ismou-workspace/drive-contracts';
import {
  createSecretBox,
  IN_MEMORY_DATABASE,
  loadSecretKey,
  sha256,
} from '@ismou-workspace/server-kit';
import { eq } from 'drizzle-orm';
import { Hono } from 'hono';
import { jwtVerify, SignJWT } from 'jose';
import { openOfficeDatabase } from '../../src/database/office-database';
import { createOfficeApp, officePlatformConfig } from '../../src/office.app';
import { loadOfficeConfig } from '../../src/office.config';

export const PUBLIC_URL = 'http://localhost:4500';
export const CORE_URL = 'http://localhost:4000';
/** The Document Server, as browsers and Office reach it. */
export const DOCUMENT_SERVER_URL = 'http://documents.test';
/** Office, as the Document Server reaches it. */
export const CALLBACK_URL = 'http://office.internal:4500';
export const SECRET = 'a-test-secret-shared-with-the-document-server';
export const TEMPLATES_FOLDER = resolve(import.meta.dirname, '../../templates');

/** Owns the files. */
export const ADA = { id: '0a7d3c52-6f1e-4b8a-9c2d-1e4f5a6b7c8d', name: 'Ada Lovelace' };
/** The file a test opens unless it says otherwise. */
export const REPORT_ID = 'report';

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

/** A picture the fake Document Server draws. */
export const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
/** What the fake Document Server saved after an edit. */
export const EDITED = new TextEncoder().encode('edited document');

interface StoredFile {
  item: DriveItem;
  bytes: Uint8Array;
  updatedAt: string;
}

const signDocumentServerToken = (claims: Record<string, unknown>, secret = SECRET) =>
  new SignJWT(claims)
    .setProtectedHeader({ alg: 'HS256', typ: 'JWT' })
    .setIssuedAt()
    .setExpirationTime('5m')
    .sign(new TextEncoder().encode(secret));

/** A file (or a folder) of Ada's drive. */
export function driveItem(
  name: string,
  contentType: string | null,
  kind: 'file' | 'folder' = 'file',
) {
  return {
    kind,
    name,
    contentType,
    size: 0,
    width: null,
    height: null,
    durationMs: null,
    hasThumbnail: false,
    contents: null,
    covers: [],
    version: kind === 'file' ? 1 : null,
    contentChangedAt: null,
    trashedAt: null,
    inTrash: false,
    deletesAt: null,
    createdBy: { accountId: ADA.id, appId: 'drive' },
  } satisfies DriveItem;
}

export interface OfficeTestOptions {
  /** What the signed-in account holds on every file (its owner: all three). */
  permissions?: string[];
  /** Office as the Document Server reaches it (`ONLYOFFICE_CALLBACK_URL`). */
  callbackUrl?: string;
  /** The operations the files' provider implements. */
  operations?: string[];
  /** Whether the environment names the Document Server (else administrators set it). */
  documentServer?: boolean;
}

/**
 * Office with a test core (whose drive keeps a few files in memory) and a fake Document Server
 * that calls Office back as the real one does, signing with the shared secret.
 */
export function createOfficeTestApp({
  permissions = ['read', 'write', 'share'],
  operations = ['list', 'read', 'create', 'update', 'delete', 'content', 'replace-content'],
  callbackUrl = CALLBACK_URL,
  documentServer: configured = true,
}: OfficeTestOptions = {}) {
  const { database } = openOfficeDatabase({
    databasePath: IN_MEMORY_DATABASE,
    migrationsFolder: resolve(import.meta.dirname, '../../drizzle'),
  });
  const config = loadOfficeConfig({
    PUBLIC_URL,
    CORE_URL,
    ...(configured && {
      ONLYOFFICE_URL: DOCUMENT_SERVER_URL,
      ONLYOFFICE_JWT_SECRET: SECRET,
      ONLYOFFICE_CALLBACK_URL: callbackUrl,
    }),
    WEB_ROOT: 'missing-web-build',
    TEMPLATES_FOLDER,
  });

  const state = {
    permissions,
    operations,
    files: new Map<string, StoredFile>([
      [
        REPORT_ID,
        {
          item: driveItem('Report.docx', DOCX),
          bytes: new TextEncoder().encode('original document'),
          updatedAt: '2026-11-02T10:00:00.000Z',
        },
      ],
      [
        'folder',
        {
          item: driveItem('Projects', null, 'folder'),
          bytes: new Uint8Array(),
          updatedAt: '2026-11-01T10:00:00.000Z',
        },
      ],
    ]),
    /** The bearer of every call to the drive's entities, in order. */
    coreCalls: [] as { method: string; path: string; token: string | undefined }[],
    /** Where the files' provider shows them (`null`: nowhere). */
    entityUrl: null as string | null,
    /** The core's refusal of every read of a file. */
    refusal: undefined as 403 | 410 | undefined,
    /** The new versions saved. */
    replaced: [] as { id: string; name: string; bytes: Uint8Array; token: string | undefined }[],
    /** Whether the Document Server answers, how it converts. */
    documentServer: {
      down: false,
      conversionError: undefined as number | undefined,
      conversions: [] as Record<string, unknown>[],
      /** What it read of the files it converted. */
      read: [] as Uint8Array[],
    },
  };

  const entityResult = (id: string, via: string | undefined): EntityResult<DriveItem> => {
    const file = state.files.get(id);
    if (!file) throw new Error(`No file ${id}.`);
    return {
      provider: {
        id: 'drive',
        name: 'Drive',
        url: 'http://localhost:4200/',
        iconUrl: 'http://localhost:4200/.well-known/ismou/icon.svg',
        operations: state.operations,
        available: true,
        consented: true,
        external: false,
        active: true,
        writable: true,
      },
      entity: {
        type: DRIVE_ITEM_TYPE_ID,
        providerId: 'drive',
        ownerId: ADA.id,
        id,
        parent: null,
        url: state.entityUrl,
        createdAt: '2026-11-01T10:00:00.000Z',
        updatedAt: file.updatedAt,
        data: file.item,
        place: null,
        access: { permissions: state.permissions, via: parsePointer(via) ?? null },
      },
    };
  };

  const bearer = (header: string | undefined) => header?.replace(/^Bearer /, '');

  // The core's entity API, the drive behind it.
  const coreRoutes = new Hono()
    .use('/api/entities/*', async (context, next) => {
      state.coreCalls.push({
        method: context.req.method,
        path: context.req.path,
        token: bearer(context.req.header('authorization')),
      });
      await next();
    })
    .get(CORE_API_PATHS.entity, (context) => {
      const id = context.req.param('entityId');
      if (state.refusal !== undefined) {
        return context.json({ error: { message: 'Refused.' } }, state.refusal);
      }
      if (!state.files.has(id)) return context.json({ error: { message: 'Not found.' } }, 404);
      return context.json(entityResult(id, context.req.query(ENTITY_PARAMS.via)));
    })
    .get(CORE_API_PATHS.entityOperation, (context) => {
      const file = state.files.get(context.req.param('entityId'));
      if (!file || context.req.param('operation') !== DRIVE_ITEM_OPERATIONS.content) {
        return context.json({ error: { message: 'Not found.' } }, 404);
      }
      return context.body(file.bytes.slice().buffer, 200, {
        'content-type': file.item.contentType ?? 'application/octet-stream',
      });
    })
    .put(CORE_API_PATHS.entityOperation, async (context) => {
      const id = context.req.param('entityId');
      const file = state.files.get(id);
      if (!file || context.req.param('operation') !== DRIVE_ITEM_OPERATIONS.replaceContent) {
        return context.json({ error: { message: 'Not found.' } }, 404);
      }
      const part = (await context.req.formData()).get(DRIVE_FILE_PART);
      if (!(part instanceof File)) return context.json({ error: { message: 'No file.' } }, 400);
      const bytes = new Uint8Array(await part.arrayBuffer());
      state.replaced.push({
        id,
        name: part.name,
        bytes,
        token: bearer(context.req.header('authorization')),
      });
      state.files.set(id, { ...file, bytes, updatedAt: new Date().toISOString() });
      return context.json({ version: null });
    });

  const core = createTestCore({ coreUrl: CORE_URL, appId: 'office', routes: coreRoutes });

  // The Document Server: it reads files from Office, converts them, and serves what it made.
  let app: ReturnType<typeof createOfficeApp>;
  const documentServer = new Hono()
    .get('/healthcheck', (context) => context.text('true'))
    .post('/command', async (context) => {
      const { token } = (await context.req.json()) as { token: string };
      const verified = await jwtVerify(token, new TextEncoder().encode(SECRET)).catch(() => null);
      return context.json(verified ? { error: 0, version: '9.1.0' } : { error: 6 });
    })
    .post('/converter', async (context) => {
      const body = (await context.req.json()) as { token?: string };
      const { payload: claims } = await jwtVerify(
        body.token ?? '',
        new TextEncoder().encode(SECRET),
      );
      state.documentServer.conversions.push(claims);
      if (state.documentServer.conversionError !== undefined) {
        return context.json({ error: state.documentServer.conversionError });
      }
      const url = String(claims.url);
      const file = await app.request(url, {
        headers: {
          authorization: `Bearer ${await signDocumentServerToken({ payload: { url }, operation: 'download' })}`,
        },
      });
      if (!file.ok) return context.json({ error: -4 });
      state.documentServer.read.push(new Uint8Array(await file.arrayBuffer()));
      return context.json({
        endConvert: true,
        fileType: 'png',
        fileUrl: `${DOCUMENT_SERVER_URL}/cache/thumbnail.png`,
        percent: 100,
      });
    })
    .get('/cache/thumbnail.png', (context) => context.body(PNG.slice().buffer))
    .get('/cache/edited.docx', (context) => context.body(EDITED.slice().buffer));
  const documentServerFetch = (async (input, init) => {
    const request = new Request(input, init);
    const { host } = new URL(request.url);
    const known = ['documents.test', 'documents.example.com'].includes(host);
    if (state.documentServer.down || !known) throw new TypeError('fetch failed');
    return documentServer.fetch(request);
  }) as typeof fetch;

  const secrets = createSecretBox(loadSecretKey({ databasePath: IN_MEMORY_DATABASE }));
  app = createOfficeApp({ database, config, secrets, fetch: core.fetch, documentServerFetch });

  /**
   * Ada's session cookie, the app granted those permissions, her language that one, an
   * administrator of the platform's apps or not.
   */
  const signedIn = (
    permissionsGranted = ['account:read', 'drive.item:read', 'drive.item:write'],
    locale: Locale = 'en',
    administrator = false,
  ) => {
    const cookie = createTestAppSession({
      database,
      config: officePlatformConfig(config),
      account: {
        id: ADA.id,
        email: 'ada@example.com',
        name: ADA.name,
        avatar: { kind: 'generated', seed: '7b6e2d1c-3f4a-4b5c-8d9e-0a1b2c3d4e5f' },
      },
      permissions: permissionsGranted as Parameters<typeof createTestAppSession>[0]['permissions'],
      administrator,
    });
    // As the ID token would have said it.
    const token = cookie.slice(cookie.indexOf('=') + 1);
    database
      .update(platformTables.appSessions)
      .set({ accountLocale: locale })
      .where(eq(platformTables.appSessions.tokenHash, sha256(token)))
      .run();
    return cookie;
  };

  /** A browser call to Office's own API, from its web client. */
  const post = (path: string, cookie: string, body: unknown) =>
    app.request(path, {
      method: 'POST',
      headers: { cookie, origin: PUBLIC_URL, 'content-type': 'application/json' },
      body: JSON.stringify(body),
    });

  /** The core calling Office's `preview` action, with a grant on the file. */
  const preview = async (id = REPORT_ID, grantToken = 'preview-grant') => {
    const call: HandledActionCall = {
      entity: { type: DRIVE_ITEM_TYPE_ID, providerId: 'drive', ownerId: ADA.id, id, via: null },
      kind: 'document',
      grant: { accessToken: grantToken, expiresAt: new Date(Date.now() + 3_600_000).toISOString() },
    };
    return app.request(
      fillPath(APP_PROTOCOL_PATHS.handledAction, { type: DRIVE_ITEM_TYPE_ID, action: 'preview' }),
      {
        method: 'POST',
        headers: {
          authorization: `Bearer ${await core.handlerToken({ subject: ADA.id })}`,
          'content-type': 'application/json',
        },
        body: JSON.stringify(call),
      },
    );
  };

  return {
    app,
    core,
    state,
    database,
    secrets,
    signedIn,
    post,
    preview,
    signDocumentServerToken,
    template: (locale: string, file: string) =>
      new Uint8Array(readFileSync(resolve(TEMPLATES_FOLDER, locale, file))),
  };
}

export type OfficeTestApp = ReturnType<typeof createOfficeTestApp>;
