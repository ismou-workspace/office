import { LiveTopicSchema } from '@ismou-workspace/contracts';
import {
  type DocumentServerSettings,
  OFFICE_API_PATHS,
  OFFICE_TOPICS,
  type OfficeEditor,
} from '@ismou-workspace/office-contracts';
import { describe, expect, it } from 'vitest';
import { documentServerSettings } from '../../../src/modules/settings/document-server-setting.entity';
import { createDocumentServerSettingRepository } from '../../../src/modules/settings/document-server-setting.repository';
import {
  ADA,
  CALLBACK_URL,
  createOfficeTestApp,
  DOCUMENT_SERVER_URL,
  PUBLIC_URL,
  REPORT_ID,
  SECRET,
} from '../../support/office-test-app';

const REPORT = { providerId: 'drive', ownerId: ADA.id, id: REPORT_ID, via: null };
const NEW_SECRET = 'another-secret-shared-with-the-new-server-9876';

/** Office as it starts, without a Document Server unless told, and an administrator's calls. */
function setup({ documentServer = false } = {}) {
  const test = createOfficeTestApp({ documentServer });
  const administrator = test.signedIn(undefined, 'en', true);
  const call = (cookie: string, method = 'GET', body?: unknown) =>
    test.app.request(OFFICE_API_PATHS.documentServerSettings, {
      method,
      headers: {
        cookie,
        origin: PUBLIC_URL,
        ...(body !== undefined && { 'content-type': 'application/json' }),
      },
      ...(body !== undefined && { body: JSON.stringify(body) }),
    });
  const settings = async (response: Response) => (await response.json()) as DocumentServerSettings;
  return { test, administrator, call, settings };
}

describe("Office's document server", () => {
  it('keeps its secret sealed, and seals the one an earlier version kept in the clear', async () => {
    const { test, administrator, call } = setup();
    await call(administrator, 'PUT', { url: DOCUMENT_SERVER_URL, secret: SECRET });
    const stored = () => test.database.select().from(documentServerSettings).get()?.secret;
    expect(stored()).toMatch(/^v1\./);
    expect(stored()).not.toContain(SECRET);

    test.database.update(documentServerSettings).set({ secret: NEW_SECRET }).run();
    const settings = createDocumentServerSettingRepository(test.database, test.secrets);
    settings.sealCleartext();
    expect(stored()).toMatch(/^v1\./);
    expect(settings.find()?.secret).toBe(NEW_SECRET);
  });

  it('is none at first: nothing opens', async () => {
    const { test, administrator, call, settings } = setup();
    expect(await settings(await call(administrator))).toEqual({
      configured: false,
      url: null,
      internalUrl: null,
      callbackUrl: null,
      secretHint: null,
      officeUrl: PUBLIC_URL,
      updatedAt: null,
    });
    const opened = await test.post(OFFICE_API_PATHS.documents, test.signedIn(), REPORT);
    expect(opened.status).toBe(503);
  });

  it('is set by an administrator, its secret never shown again', async () => {
    const { test, administrator, call, settings } = setup();
    const saved = await call(administrator, 'PUT', {
      url: `${DOCUMENT_SERVER_URL}/`,
      callbackUrl: CALLBACK_URL,
      secret: SECRET,
    });
    expect(saved.status).toBe(200);
    const read = await settings(await call(administrator));
    expect(read).toMatchObject({
      configured: true,
      url: DOCUMENT_SERVER_URL,
      internalUrl: null,
      callbackUrl: CALLBACK_URL,
      secretHint: SECRET.slice(-4),
    });
    expect(JSON.stringify(read)).not.toContain(SECRET);

    const opened = await test.post(OFFICE_API_PATHS.documents, test.signedIn(), REPORT);
    expect(opened.status).toBe(200);
    expect(((await opened.json()) as OfficeEditor).documentServerUrl).toBe(DOCUMENT_SERVER_URL);
  });

  it('keeps the saved secret when none is given, and asks for one at first', async () => {
    const { administrator, call, settings } = setup({ documentServer: true });
    expect((await settings(await call(administrator))).secretHint).toBe(SECRET.slice(-4));
    await call(administrator, 'PUT', { url: 'https://documents.example.com' });
    expect(await settings(await call(administrator))).toMatchObject({
      url: 'https://documents.example.com',
      secretHint: SECRET.slice(-4),
    });
    await call(administrator, 'PUT', { url: 'https://documents.example.com', secret: NEW_SECRET });
    expect((await settings(await call(administrator))).secretHint).toBe(NEW_SECRET.slice(-4));

    const fresh = setup();
    const refused = await fresh.call(fresh.administrator, 'PUT', { url: DOCUMENT_SERVER_URL });
    expect(refused.status).toBe(400);
    const short = await fresh.call(fresh.administrator, 'PUT', {
      url: DOCUMENT_SERVER_URL,
      secret: 'too short',
    });
    expect(short.status).toBe(400);
  });

  it('is removed by an administrator', async () => {
    const { test, administrator, call, settings } = setup({ documentServer: true });
    expect((await call(administrator, 'DELETE')).status).toBe(204);
    expect((await settings(await call(administrator))).configured).toBe(false);
    const opened = await test.post(OFFICE_API_PATHS.documents, test.signedIn(), REPORT);
    expect(opened.status).toBe(503);
  });

  it('is for administrators only', async () => {
    const { test, call } = setup({ documentServer: true });
    const member = test.signedIn();
    expect((await call(member)).status).toBe(403);
    expect(
      (await call(member, 'PUT', { url: DOCUMENT_SERVER_URL, secret: NEW_SECRET })).status,
    ).toBe(403);
    expect((await call(member, 'DELETE')).status).toBe(403);
  });
});

describe('live updates of the document server', () => {
  /** What every page showing the settings hears: the topic, for every account. */
  const DOCUMENT_SERVER_CHANGED = {
    kind: 'topic',
    accountId: null,
    topic: OFFICE_TOPICS.documentServer,
  };

  it('are topics an app may report', () => {
    for (const topic of Object.values(OFFICE_TOPICS)) {
      expect(LiveTopicSchema.parse(topic)).toBe(topic);
    }
  });

  it('reports the document server set or removed, for every account', async () => {
    const { test, administrator, call } = setup();
    await test.core.clearChanges();

    await call(administrator, 'PUT', { url: DOCUMENT_SERVER_URL, secret: SECRET });
    expect(await test.core.changes()).toEqual([DOCUMENT_SERVER_CHANGED]);
    await test.core.clearChanges();

    await call(administrator, 'DELETE');
    expect(await test.core.changes()).toEqual([DOCUMENT_SERVER_CHANGED]);
    await test.core.clearChanges();

    // None to remove: nothing changed.
    await call(administrator, 'DELETE');
    expect(await test.core.changes()).toEqual([]);
  });

  it('reports the document server the environment sets at the start, and only then', async () => {
    const seeded = setup({ documentServer: true });
    expect(await seeded.test.core.changes()).toEqual([DOCUMENT_SERVER_CHANGED]);

    const unset = setup();
    expect(await unset.test.core.changes()).toEqual([]);
  });

  it('reports nothing it refused', async () => {
    const { test, administrator, call } = setup();
    await test.core.clearChanges();
    const member = await call(test.signedIn(), 'PUT', { url: DOCUMENT_SERVER_URL, secret: SECRET });
    expect(member.status).toBe(403);
    const secretless = await call(administrator, 'PUT', { url: DOCUMENT_SERVER_URL });
    expect(secretless.status).toBe(400);
    expect(await test.core.changes()).toEqual([]);
  });
});
