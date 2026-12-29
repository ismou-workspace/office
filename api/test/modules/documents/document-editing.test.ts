import { ENTITY_GRANT, fillPath } from '@ismou-workspace/contracts';
import { driveItemKind } from '@ismou-workspace/drive-contracts';
import {
  type DocumentOpeningResult,
  OFFICE_API_PATHS,
  type OfficeEditor,
  SUPPORTED_FILES,
} from '@ismou-workspace/office-contracts';
import { jwtVerify, SignJWT } from 'jose';
import { describe, expect, it } from 'vitest';
import { documentFormat, OPENED_KINDS } from '../../../src/modules/documents/document-formats';
import {
  ADA,
  CALLBACK_URL,
  CORE_URL,
  createOfficeTestApp,
  DOCUMENT_SERVER_URL,
  driveItem,
  EDITED,
  type OfficeTestApp,
  REPORT_ID,
  SECRET,
} from '../../support/office-test-app';

const REPORT = { providerId: 'drive', ownerId: ADA.id, id: REPORT_ID, via: null };

interface EditorConfig {
  documentType: string;
  document: {
    fileType: string;
    key: string;
    title: string;
    url: string;
    permissions: { edit: boolean };
  };
  editorConfig: {
    mode: string;
    lang: string;
    callbackUrl: string;
    user: { id: string; name: string };
    customization: {
      uiTheme: string;
      goback?: { url: string; blank: boolean };
    };
  };
  token: string;
}

async function open(test: OfficeTestApp, opening: object = REPORT, cookie = test.signedIn()) {
  const response = await test.post(OFFICE_API_PATHS.documents, cookie, opening);
  const result = (await response.json()) as DocumentOpeningResult;
  const editor = result.status === 'opened' ? result.editor : (undefined as never);
  return { response, result, editor };
}

const configOf = (editor: OfficeEditor) => editor.config as unknown as EditorConfig;

/** The session id in a session's URL, as the Document Server is given it. */
const sessionOf = (url: string) => url.split('/').at(-2) ?? '';

const contentPath = (session: string) => fillPath(OFFICE_API_PATHS.sessionContent, { session });
const callbackPath = (session: string) => fillPath(OFFICE_API_PATHS.sessionCallback, { session });

/** The Document Server calling back, its claims signed in the body (or in its header). */
async function callback(
  test: OfficeTestApp,
  session: string,
  claims: Record<string, unknown>,
  { inHeader = false, secret = SECRET } = {},
) {
  const sign = (payload: Record<string, unknown>) =>
    new SignJWT(payload)
      .setProtectedHeader({ alg: 'HS256' })
      .sign(new TextEncoder().encode(secret));
  return test.app.request(callbackPath(session), {
    method: 'POST',
    headers: {
      'content-type': 'application/json',
      ...(inHeader && { authorization: `Bearer ${await sign({ payload: claims })}` }),
    },
    body: JSON.stringify(inHeader ? claims : { ...claims, token: await sign(claims) }),
  });
}

describe('opening a file', () => {
  it('signs the editor of a file the account may write, with a grant to read and save it', async () => {
    const test = createOfficeTestApp();

    const { response, editor } = await open(test);

    expect(response.status).toBe(200);
    expect(response.headers.get('cache-control')).toBe('no-store');
    expect(editor.documentServerUrl).toBe(DOCUMENT_SERVER_URL);
    expect(editor.document).toEqual({
      name: 'Report.docx',
      kind: 'document',
      mode: 'edit',
      backUrl: null,
    });
    const config = configOf(editor);
    expect(config.documentType).toBe('word');
    expect(config.document).toMatchObject({
      fileType: 'docx',
      title: 'Report.docx',
      permissions: { edit: true },
    });
    const session = sessionOf(config.document.url);
    expect(config.document.url).toBe(`${CALLBACK_URL}${contentPath(session)}`);
    expect(config.editorConfig).toMatchObject({
      mode: 'edit',
      lang: 'en',
      callbackUrl: `${CALLBACK_URL}${callbackPath(session)}`,
      user: { id: ADA.id, name: ADA.name },
    });
    // The Document Server checks the configuration against its token.
    const { token, ...signed } = config;
    const { payload } = await jwtVerify(token, new TextEncoder().encode(SECRET));
    expect(payload).toEqual(signed);

    const [exchange] = test.core.state.exchanges;
    expect(exchange?.get('scope')).toBe('drive.item:read drive.item:write');
    expect(JSON.parse(exchange?.get(ENTITY_GRANT.entityParam) ?? '')).toEqual({
      type: 'drive.item',
      ...REPORT,
    });
  });

  it('only shows a file the account may only read, with a grant to read it', async () => {
    const test = createOfficeTestApp({ permissions: ['read'] });

    const { editor } = await open(test, { ...REPORT, via: `drive.item:${REPORT_ID}` });

    expect(editor.document.mode).toBe('view');
    expect(configOf(editor).editorConfig.mode).toBe('view');
    expect(configOf(editor).document.permissions.edit).toBe(false);
    expect(test.core.state.exchanges[0]?.get('scope')).toBe('drive.item:read');
    expect(JSON.parse(test.core.state.exchanges[0]?.get(ENTITY_GRANT.entityParam) ?? '')).toEqual({
      type: 'drive.item',
      ...REPORT,
      via: { type: 'drive.item', id: REPORT_ID },
    });
  });

  it('only shows a file whose provider saves no new version, or that it can’t write back', async () => {
    const test = createOfficeTestApp({ operations: ['list', 'read', 'content'] });
    expect((await open(test)).editor.document.mode).toBe('view');

    const diagrams = createOfficeTestApp();
    diagrams.state.files.set('plan', {
      item: driveItem('Plan.vsdx', 'application/vnd.ms-visio.drawing.main+xml'),
      bytes: new Uint8Array(),
      updatedAt: '2026-11-02T10:00:00.000Z',
    });
    const { editor } = await open(diagrams, { ...REPORT, id: 'plan' });
    expect(editor.document).toEqual({
      name: 'Plan.vsdx',
      kind: 'diagram',
      mode: 'view',
      backUrl: null,
    });
    expect(configOf(editor).documentType).toBe('diagram');
  });

  it('says why folders, files of no kind it handles and missing files don’t open', async () => {
    const test = createOfficeTestApp();
    test.state.files.set('archive', {
      item: driveItem('Backup.zip', 'application/zip'),
      bytes: new Uint8Array(),
      updatedAt: '2026-11-02T10:00:00.000Z',
    });
    const reasonOf = async (id: string) => (await open(test, { ...REPORT, id })).result;

    expect(await reasonOf('folder')).toEqual({
      status: 'failed',
      reason: 'unsupported',
      file: { name: 'Projects', kind: 'folder' },
    });
    expect(await reasonOf('archive')).toEqual({
      status: 'failed',
      reason: 'unsupported',
      file: { name: 'Backup.zip', kind: null },
    });
    expect(await reasonOf('missing')).toEqual({ status: 'failed', reason: 'missing', file: null });
    expect(test.core.state.exchanges).toEqual([]);
  });

  it('says that the account may not read the file', async () => {
    const test = createOfficeTestApp();
    test.state.refusal = 403;
    expect((await open(test)).result).toEqual({
      status: 'failed',
      reason: 'forbidden',
      file: null,
    });
    test.state.refusal = 410;
    expect((await open(test)).result).toMatchObject({ reason: 'missing' });
  });

  it('says that no document server is set up', async () => {
    const test = createOfficeTestApp({ documentServer: false });
    expect((await open(test)).result).toEqual({
      status: 'failed',
      reason: 'not-set-up',
      file: { name: 'Report.docx', kind: 'document' },
    });
  });

  it('says that the document server doesn’t answer, asking it every ten seconds', async () => {
    const down = createOfficeTestApp();
    down.state.documentServer.down = true;
    expect((await open(down)).result).toMatchObject({ reason: 'not-responding' });
    expect(down.core.state.exchanges).toEqual([]);

    const test = createOfficeTestApp();
    expect((await open(test)).result.status).toBe('opened');
    test.state.documentServer.down = true;
    // The last answer is still believed.
    expect((await open(test)).result.status).toBe('opened');
  });

  it('opens exactly the file types it lists', () => {
    const { viewOnly, ...editable } = SUPPORTED_FILES;
    const listed = [
      ...Object.values(editable)
        .flat()
        .map((extension) => ({ extension, edits: true })),
      ...viewOnly.map((extension) => ({ extension, edits: false })),
    ];
    for (const { extension, edits } of listed) {
      const file = { ...driveItem(`File.${extension}`, null) };
      const kind = driveItemKind(file);
      expect(OPENED_KINDS, extension).toContain(kind);
      expect(documentFormat(file, kind ?? 'document')?.editable, extension).toBe(edits);
    }
  });

  it('needs a signed-in account allowing Office to read files', async () => {
    const test = createOfficeTestApp();

    expect((await test.post(OFFICE_API_PATHS.documents, '', REPORT)).status).toBe(401);
    expect(
      (await test.post(OFFICE_API_PATHS.documents, test.signedIn(['account:read']), REPORT)).status,
    ).toBe(403);
  });

  it('shows the light, compact editor, without logo, and with its way back to the core', async () => {
    const test = createOfficeTestApp();

    const { editor } = await open(test);

    expect(configOf(editor).editorConfig.customization).toEqual({
      uiTheme: 'default-light',
      compactHeader: true,
      about: false,
      feedback: false,
      goback: { url: CORE_URL, blank: false },
    });
  });

  it('leads back where the provider shows the file, else where the person came from', async () => {
    const test = createOfficeTestApp();
    const referrer = 'http://localhost:4200/folders/projects';
    const backOf = async (opening: object) => (await open(test, opening)).editor.document.backUrl;

    expect(await backOf({ ...REPORT, referrer })).toBe(referrer);
    // Where the provider shows the file comes first.
    test.state.entityUrl = 'http://localhost:4200/items/report';
    expect(await backOf({ ...REPORT, referrer })).toBe(test.state.entityUrl);
    test.state.entityUrl = null;
    expect(await backOf({ ...REPORT, referrer: null })).toBeNull();
    expect(await backOf(REPORT)).toBeNull();
  });

  it('gives the editor the same way back as the page, the core when there is none', async () => {
    const test = createOfficeTestApp();
    const referrer = 'http://localhost:4200/folders/projects';
    const gobackOf = async (opening: object) =>
      configOf((await open(test, opening)).editor).editorConfig.customization.goback?.url;

    expect(await gobackOf({ ...REPORT, referrer })).toBe(referrer);
    test.state.entityUrl = 'http://localhost:4200/items/report';
    expect(await gobackOf({ ...REPORT, referrer })).toBe(test.state.entityUrl);
    test.state.entityUrl = null;
    expect(await gobackOf(REPORT)).toBe(CORE_URL);
  });

  it('takes web pages only to lead back to', async () => {
    const test = createOfficeTestApp();

    for (const referrer of ['javascript:alert(1)', 'data:text/html,hi', 'not a url']) {
      expect((await open(test, { ...REPORT, referrer })).response.status).toBe(400);
    }
  });

  it('gives everyone opening the same version one key, so that they edit it together', async () => {
    const test = createOfficeTestApp();

    const first = configOf((await open(test)).editor);
    const second = configOf((await open(test)).editor);

    expect(second.document.key).toBe(first.document.key);
    expect(second.document.url).not.toBe(first.document.url);
    expect(first.document.key).toMatch(/^[A-Za-z0-9_=.-]{1,128}$/);
  });
});

describe('the Document Server reading a file', () => {
  it('streams the file through the core with the session’s grant', async () => {
    const test = createOfficeTestApp();
    const url = configOf((await open(test)).editor).document.url;
    const token = await test.signDocumentServerToken({ payload: { url }, operation: 'download' });

    const response = await test.app.request(url, { headers: { authorization: `Bearer ${token}` } });

    expect(response.status).toBe(200);
    expect(await response.text()).toBe('original document');
    expect(response.headers.get('content-type')).toBe(
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    );
    expect(test.state.coreCalls.at(-1)).toMatchObject({
      path: expect.stringContaining('/operations/content'),
      token: 'entity-grant-1',
    });
  });

  it('answers only the Document Server, for this file', async () => {
    const test = createOfficeTestApp();
    const url = configOf((await open(test)).editor).document.url;
    const read = async (token: string | undefined) =>
      (await test.app.request(url, token ? { headers: { authorization: `Bearer ${token}` } } : {}))
        .status;

    expect(await read(undefined)).toBe(401);
    expect(
      await read(
        await new SignJWT({ payload: { url } })
          .setProtectedHeader({ alg: 'HS256' })
          .sign(new TextEncoder().encode('another secret of thirty-two characters')),
      ),
    ).toBe(401);
    // The editor's configuration is signed with the secret too, and every browser gets it: it
    // names no address, so it reads nothing.
    expect(await read(configOf((await open(test)).editor).token)).toBe(401);
    const otherFile = `${CALLBACK_URL}${contentPath('another-session')}`;
    expect(await read(await test.signDocumentServerToken({ payload: { url: otherFile } }))).toBe(
      401,
    );
    const unknownSession = `${CALLBACK_URL}${contentPath('unknown')}`;
    const token = await test.signDocumentServerToken({ payload: { url: unknownSession } });
    expect(
      (await test.app.request(unknownSession, { headers: { authorization: `Bearer ${token}` } }))
        .status,
    ).toBe(404);
  });

  it('serves the file behind a proxy whose prefix it strips', async () => {
    const test = createOfficeTestApp({ callbackUrl: `${CALLBACK_URL}/office` });
    const url = configOf((await open(test)).editor).document.url;
    expect(url).toBe(`${CALLBACK_URL}/office${contentPath(sessionOf(url))}`);

    // The proxy took `/office` off: Office sees its own path, the token names the full address.
    const token = await test.signDocumentServerToken({ payload: { url } });
    const response = await test.app.request(contentPath(sessionOf(url)), {
      headers: { authorization: `Bearer ${token}` },
    });
    expect(response.status).toBe(200);
  });
});

describe('the Document Server saving a file', () => {
  const saved = { status: 2, url: `${DOCUMENT_SERVER_URL}/cache/edited.docx`, filetype: 'docx' };

  it('saves a new version through the core with the grant, then starts a new document', async () => {
    const test = createOfficeTestApp();
    const config = configOf((await open(test)).editor);
    const session = sessionOf(config.document.url);

    const response = await callback(test, session, { key: config.document.key, ...saved });

    expect(response.status).toBe(200);
    expect(await response.json()).toEqual({ error: 0 });
    expect(test.state.replaced).toEqual([
      { id: REPORT_ID, name: 'Report.docx', bytes: EDITED, token: 'entity-grant-1' },
    ]);
    // A new version, nobody editing: the next opening is another document.
    expect(configOf((await open(test)).editor).document.key).not.toBe(config.document.key);
  });

  it('reports no change itself: the file’s provider reports the version saved through it', async () => {
    const test = createOfficeTestApp();
    await test.core.clearChanges();
    const config = configOf((await open(test)).editor);

    await callback(test, sessionOf(config.document.url), { key: config.document.key, ...saved });

    expect(test.state.replaced).toHaveLength(1);
    expect(await test.core.changes()).toEqual([]);
  });

  it('keeps the document open across a force save, so that latecomers join it', async () => {
    const test = createOfficeTestApp();
    const config = configOf((await open(test)).editor);

    const response = await callback(
      test,
      sessionOf(config.document.url),
      { key: config.document.key, ...saved, status: 6 },
      { inHeader: true },
    );

    expect(await response.json()).toEqual({ error: 0 });
    expect(test.state.replaced).toHaveLength(1);
    expect(configOf((await open(test)).editor).document.key).toBe(config.document.key);
  });

  it('saves a document a viewer’s session reports through its latest editor', async () => {
    const test = createOfficeTestApp();
    const editing = configOf((await open(test)).editor);
    test.state.permissions = ['read'];
    const viewing = configOf((await open(test)).editor);
    expect(viewing.document.key).toBe(editing.document.key);

    await callback(test, sessionOf(viewing.document.url), { key: viewing.document.key, ...saved });

    expect(test.state.replaced.map(({ token }) => token)).toEqual(['entity-grant-1']);
  });

  it('saves nothing when people come and go, or leave it unchanged', async () => {
    const test = createOfficeTestApp();
    const config = configOf((await open(test)).editor);
    const session = sessionOf(config.document.url);
    const { key } = config.document;

    for (const status of [1, 4]) {
      expect(await (await callback(test, session, { key, status })).json()).toEqual({ error: 0 });
    }
    // Sessions over long ago have nothing left to say either.
    expect(await (await callback(test, 'unknown', { key, status: 4 })).json()).toEqual({
      error: 0,
    });
    expect(test.state.replaced).toEqual([]);
  });

  it('saves with the fresh grant an open editor renewed its session with', async () => {
    const test = createOfficeTestApp();
    const cookie = test.signedIn();
    const { editor } = await open(test, REPORT, cookie);
    const config = configOf(editor);
    const renewal = (session: string) =>
      test.post(fillPath(OFFICE_API_PATHS.sessionRenewal, { session }), cookie, {});

    expect(editor.sessionId).toBe(sessionOf(config.document.url));
    expect((await renewal(editor.sessionId)).status).toBe(204);
    expect(test.core.state.exchanges.at(-1)?.get('scope')).toBe('drive.item:read drive.item:write');
    expect((await renewal('unknown')).status).toBe(404);

    await callback(test, editor.sessionId, { key: config.document.key, ...saved });
    expect(test.state.replaced.map(({ token }) => token)).toEqual(['entity-grant-2']);
  });

  it('refuses unsigned callbacks, other documents and saves in another format', async () => {
    const test = createOfficeTestApp();
    const config = configOf((await open(test)).editor);
    const session = sessionOf(config.document.url);
    const { key } = config.document;

    const forged = await callback(test, session, { key, ...saved }, { secret: 'x'.repeat(40) });
    expect(forged.status).toBe(401);
    expect((await callback(test, session, { key: 'another', ...saved })).status).toBe(400);
    expect((await callback(test, session, { key, ...saved, filetype: 'doc' })).status).toBe(422);
    expect((await callback(test, 'unknown', { key, ...saved })).status).toBe(404);
    expect(test.state.replaced).toEqual([]);
  });
});
