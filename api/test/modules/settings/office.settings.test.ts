import {
  APP_PROTOCOL_PATHS,
  fillPath,
  SETTINGS_CALL_PART,
  SETTINGS_PARAMS,
  SETTINGS_VOCABULARY,
  type SettingsOverview,
  type SettingsPage,
  type SettingsResult,
} from '@ismou-workspace/contracts';
import { type DocumentOpeningResult, OFFICE_API_PATHS } from '@ismou-workspace/office-contracts';
import { describe, expect, it } from 'vitest';
import { documentServerSettings } from '../../../src/modules/settings/document-server-setting.entity';
import {
  ADA,
  CALLBACK_URL,
  createOfficeTestApp,
  DOCUMENT_SERVER_URL,
  type OfficeTestApp,
  REPORT_ID,
  SECRET,
} from '../../support/office-test-app';

const REPORT = { providerId: 'drive', ownerId: ADA.id, id: REPORT_ID, via: null };
const WRONG_SECRET = 'another-secret-shared-with-the-new-server-9876';

const address = (route: string, params: Record<string, string> = {}, locale = 'en') =>
  `${fillPath(route, { scope: 'administration', ...params })}?${SETTINGS_PARAMS.locale}=${locale}&${SETTINGS_PARAMS.vocabulary}=${SETTINGS_VOCABULARY}`;

const headers = async (test: OfficeTestApp) => ({
  authorization: `Bearer ${await test.core.settingsToken({ accountId: ADA.id, scope: 'administration' })}`,
});

async function page(test: OfficeTestApp, locale = 'en') {
  const route = address(APP_PROTOCOL_PATHS.settingsPage, { page: 'main' }, locale);
  const response = await test.app.request(route, { headers: await headers(test) });
  expect(response.status).toBe(200);
  return (await response.json()) as SettingsPage;
}

async function overview(test: OfficeTestApp) {
  const route = address(APP_PROTOCOL_PATHS.settingsOverview);
  const response = await test.app.request(route, { headers: await headers(test) });
  return (await response.json()) as SettingsOverview;
}

async function act(test: OfficeTestApp, action: string, input: Record<string, string> = {}) {
  const form = new FormData();
  form.set(SETTINGS_CALL_PART, JSON.stringify({ input }));
  const response = await test.app.request(address(APP_PROTOCOL_PATHS.settingsAction, { action }), {
    method: 'POST',
    headers: await headers(test),
    body: form,
  });
  return {
    status: response.status,
    body: (await response.json()) as SettingsResult & { error?: { fields?: object } },
  };
}

const textsOf = (settings: SettingsPage) => JSON.stringify(settings);

const open = async (test: OfficeTestApp) => {
  const response = await test.post(OFFICE_API_PATHS.documents, test.signedIn(), REPORT);
  return (await response.json()) as DocumentOpeningResult;
};

describe("Office's settings", () => {
  it('asks for a document server at first', async () => {
    const test = createOfficeTestApp({ documentServer: false });
    expect(textsOf(await page(test))).toContain('Documents can’t be opened yet');
    expect(textsOf(await page(test, 'fr'))).toContain('Les documents ne s’ouvrent pas encore');
    expect(await overview(test)).toMatchObject({
      summary: 'Not set up',
      attention: { label: 'To set up' },
    });
  });

  it('saves a server that answers and takes the secret, which is never shown again', async () => {
    const test = createOfficeTestApp({ documentServer: false });
    const saved = await act(test, 'set-server', {
      url: `${DOCUMENT_SERVER_URL}/`,
      secret: SECRET,
    });
    expect(saved).toEqual({ status: 200, body: { message: 'Document server saved' } });
    const stored = test.database.select().from(documentServerSettings).get();
    expect(stored?.url).toBe(DOCUMENT_SERVER_URL);
    expect(stored?.secret).not.toContain(SECRET);

    const shown = textsOf(await page(test));
    expect(shown).toContain(`Ends in ${SECRET.slice(-4)}`);
    expect(shown).not.toContain(SECRET);
    expect((await overview(test)).summary).toBe(DOCUMENT_SERVER_URL);
    expect((await open(test)).status).toBe('opened');
  });

  it('keeps the secret when none is typed, and shows the internal addresses', async () => {
    const test = createOfficeTestApp();
    const saved = await act(test, 'set-server', {
      url: 'https://documents.example.com',
      'internal-url': DOCUMENT_SERVER_URL,
      'callback-url': CALLBACK_URL,
    });
    expect(saved.status).toBe(200);
    const shown = textsOf(await page(test));
    expect(shown).toContain('https://documents.example.com');
    expect(shown).toContain(`${DOCUMENT_SERVER_URL}, ${CALLBACK_URL}`);
    expect(await open(test)).toMatchObject({
      editor: { documentServerUrl: 'https://documents.example.com' },
    });
  });

  it('says which of the address and the secret is wrong, and saves nothing', async () => {
    const test = createOfficeTestApp({ documentServer: false });
    const nowhere = await act(test, 'set-server', { url: 'http://nowhere.test', secret: SECRET });
    expect(nowhere.status).toBe(422);
    expect(nowhere.body.error?.fields).toEqual({ url: 'This address isn’t answering.' });

    const refused = await act(test, 'set-server', {
      url: DOCUMENT_SERVER_URL,
      secret: WRONG_SECRET,
    });
    expect(refused.status).toBe(422);
    expect(refused.body.error?.fields).toEqual({ secret: 'The server refused this secret.' });

    const short = await act(test, 'set-server', { url: DOCUMENT_SERVER_URL, secret: 'short' });
    expect(short.status).toBe(422);
    const secretless = await act(test, 'set-server', { url: DOCUMENT_SERVER_URL });
    expect(secretless.status).toBe(422);
    expect(test.database.select().from(documentServerSettings).all()).toEqual([]);
  });

  it('tries the connection without saving', async () => {
    const test = createOfficeTestApp({ documentServer: false });
    const tried = await act(test, 'test-server', { url: DOCUMENT_SERVER_URL, secret: SECRET });
    expect(tried.status).toBe(200);
    expect(JSON.stringify(tried.body.form)).toContain('The server answers. Version 9.1.0.');
    expect(JSON.stringify(tried.body)).not.toContain(SECRET);
    expect(test.database.select().from(documentServerSettings).all()).toEqual([]);
  });

  it('removes the server', async () => {
    const test = createOfficeTestApp();
    expect((await act(test, 'remove-server')).body.message).toBe('Document server removed');
    expect((await overview(test)).summary).toBe('Not set up');
    expect(await open(test)).toMatchObject({ reason: 'not-set-up' });
  });

  it('starts with the server the environment names', async () => {
    const test = createOfficeTestApp();
    expect((await overview(test)).summary).toBe(DOCUMENT_SERVER_URL);
  });

  it('answers administration tokens only', async () => {
    const test = createOfficeTestApp();
    const token = await test.core.settingsToken({ accountId: ADA.id, scope: 'account' });
    const response = await test.app.request(
      address(APP_PROTOCOL_PATHS.settingsPage, { page: 'main' }),
      { headers: { authorization: `Bearer ${token}` } },
    );
    expect(response.status).toBe(403);
  });
});
