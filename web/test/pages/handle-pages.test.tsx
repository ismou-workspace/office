import { fillPath, formatHandleQuery } from '@ismou-workspace/contracts';
import { DRIVE_ITEM_TYPE_ID } from '@ismou-workspace/drive-contracts';
import {
  EDITOR_SESSION_RENEWAL_MS,
  OFFICE_API_PATHS,
  type OfficeEditor,
} from '@ismou-workspace/office-contracts';
import { createQueryClient } from '@ismou-workspace/web-kit';
import { QueryClientProvider } from '@tanstack/react-query';
import { act, cleanup, render, screen, waitFor } from '@testing-library/react';
import { createMemoryRouter, RouterProvider } from 'react-router';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { OFFICE_WEB_PATHS } from '../../src/app.paths';
import { appRoutes } from '../../src/app.router';

const REPORT = { providerId: 'drive', ownerId: 'ada', id: 'report', via: null, kind: 'document' };

const EDITOR: OfficeEditor = {
  sessionId: 'session',
  documentServerUrl: 'http://documents.test',
  document: { name: 'Report.docx', kind: 'document', mode: 'edit' },
  config: {
    documentType: 'word',
    document: { key: 'key' },
    editorConfig: { customization: { goback: { url: 'http://drive.test/items/report' } } },
    token: 'signed',
  },
};

/** The Document Server's browser API, as its script defines it. */
function stubDocsApi() {
  const editors: { placeholder: string; config: Record<string, unknown>; destroyed: boolean }[] =
    [];
  window.DocsAPI = {
    DocEditor: class {
      readonly entry;
      constructor(placeholder: string, config: Record<string, unknown>) {
        expect(document.getElementById(placeholder)).not.toBeNull();
        this.entry = { placeholder, config, destroyed: false };
        editors.push(this.entry);
      }
      destroyEditor() {
        this.entry.destroyed = true;
      }
    },
  };
  return editors;
}

interface ApiCall {
  path: string;
  body: unknown;
}

/** Office's API: answers by path, and remembers what it was asked. */
function stubApi(answers: Record<string, () => Response>) {
  const calls: ApiCall[] = [];
  vi.stubGlobal('fetch', async (input: RequestInfo | URL, init?: RequestInit) => {
    const path = String(input);
    calls.push({ path, body: init?.body ? JSON.parse(String(init.body)) : undefined });
    const answer = answers[path];
    if (!answer) throw new Error(`Unexpected request to ${path}.`);
    return answer();
  });
  return calls;
}

const json =
  (body: unknown, status = 200) =>
  () =>
    new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } });

function renderAt(path: string, queryClient = createQueryClient()) {
  const router = createMemoryRouter(appRoutes, { initialEntries: [path] });
  render(
    <QueryClientProvider client={queryClient}>
      <RouterProvider router={router} />
    </QueryClientProvider>,
  );
  return router;
}

/** Office's own favicon, as its `index.html` links it. */
const OFFICE_FAVICON = '/assets/favicon-office-0123abcd.svg';

const faviconHref = () => document.head.querySelector('link[rel~="icon"]')?.getAttribute('href');

beforeEach(() => {
  delete window.DocsAPI;
  const favicon = document.createElement('link');
  favicon.rel = 'icon';
  favicon.type = 'image/svg+xml';
  favicon.href = OFFICE_FAVICON;
  document.head.append(favicon);
});

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  vi.restoreAllMocks();
  for (const link of document.head.querySelectorAll('link[rel~="icon"]')) link.remove();
});

describe('the open page', () => {
  it('opens the file the query names in the Document Server’s editor, filling the page', async () => {
    const editors = stubDocsApi();
    const calls = stubApi({ [OFFICE_API_PATHS.documents]: json(EDITOR) });

    renderAt(`${OFFICE_WEB_PATHS.open}?${formatHandleQuery(REPORT)}`);

    await waitFor(() => expect(editors).toHaveLength(1));
    expect(calls).toEqual([
      {
        path: OFFICE_API_PATHS.documents,
        body: { providerId: 'drive', ownerId: 'ada', id: 'report', via: null, referrer: null },
      },
    ]);
    // Its signed configuration as it is, the editor's own way back included.
    expect(editors[0]?.config).toMatchObject(EDITOR.config);
    const placeholder = document.getElementById(editors[0]?.placeholder ?? '');
    expect(placeholder?.parentElement?.dataset.slot).toBe('full-page-surface-content');
    // No bar of Office's own: the editor's header names the document and leads back.
    expect(screen.queryByRole('heading', { name: 'Report.docx' })).toBeNull();
    expect(screen.queryByRole('link')).toBeNull();
    // Loading until the editor says it is ready.
    expect(screen.getByRole('status')).toBeTruthy();
    const events = editors[0]?.config.events as { onAppReady: () => void } | undefined;
    act(() => events?.onAppReady());
    expect(screen.queryByRole('status')).toBeNull();
  });

  it('names the tab after the document, with its kind’s icon, until the page goes', async () => {
    stubDocsApi();
    stubApi({
      [OFFICE_API_PATHS.documents]: json({
        ...EDITOR,
        document: { name: 'Budget.xlsx', kind: 'spreadsheet', mode: 'edit' },
      }),
    });
    document.title = 'Office · Ismou';

    renderAt(`${OFFICE_WEB_PATHS.open}?${formatHandleQuery(REPORT)}`);

    await waitFor(() => expect(document.title).toBe('Budget.xlsx | Office · Ismou'));
    expect(faviconHref()).toBe('/icons/spreadsheet.svg');
    cleanup();
    expect(document.title).toBe('Office · Ismou');
    expect(faviconHref()).toBe(OFFICE_FAVICON);
  });

  it('tells Office’s API the page the person came from, if another app’s', async () => {
    stubDocsApi();
    const calls = stubApi({ [OFFICE_API_PATHS.documents]: json(EDITOR) });
    const referrer = vi.spyOn(document, 'referrer', 'get');
    referrer.mockReturnValue('http://drive.test/folders/projects');

    renderAt(`${OFFICE_WEB_PATHS.open}?${formatHandleQuery(REPORT)}`);

    await waitFor(() => expect(calls).toHaveLength(1));
    expect(calls[0]?.body).toMatchObject({ referrer: 'http://drive.test/folders/projects' });
    cleanup();

    // Office's own pages are no way back.
    referrer.mockReturnValue(`${window.location.origin}/somewhere`);
    renderAt(`${OFFICE_WEB_PATHS.open}?${formatHandleQuery({ ...REPORT, id: 'other' })}`);
    await waitFor(() => expect(calls).toHaveLength(2));
    expect(calls[1]?.body).toMatchObject({ referrer: null });
  });

  it('keys its opening under the file’s type, and opens it once whatever changes', async () => {
    const editors = stubDocsApi();
    const calls = stubApi({ [OFFICE_API_PATHS.documents]: json(EDITOR) });
    const queryClient = createQueryClient();

    renderAt(`${OFFICE_WEB_PATHS.open}?${formatHandleQuery(REPORT)}`, queryClient);
    await waitFor(() => expect(editors).toHaveLength(1));

    const keys = queryClient
      .getQueryCache()
      .findAll({ queryKey: ['entities', DRIVE_ITEM_TYPE_ID] });
    expect(keys.map(({ queryKey }) => queryKey)).toEqual([
      ['entities', DRIVE_ITEM_TYPE_ID, 'open', 'drive', 'ada', 'report', null, null],
    ]);
    // A live notice on files, or a reset: the editor stays as it is, its session too.
    await act(() => queryClient.invalidateQueries({ queryKey: ['entities', DRIVE_ITEM_TYPE_ID] }));
    await act(() => queryClient.invalidateQueries());
    expect(calls).toHaveLength(1);
    expect(editors).toHaveLength(1);
  });

  it('renews its session while the editor is open, and stops once the page goes', async () => {
    vi.useFakeTimers({ toFake: ['setInterval', 'clearInterval'] });
    const editors = stubDocsApi();
    const renewal = fillPath(OFFICE_API_PATHS.sessionRenewal, { session: EDITOR.sessionId });
    const calls = stubApi({
      [OFFICE_API_PATHS.documents]: json(EDITOR),
      [renewal]: () => new Response(null, { status: 204 }),
    });

    renderAt(`${OFFICE_WEB_PATHS.open}?${formatHandleQuery(REPORT)}`);
    await waitFor(() => expect(editors).toHaveLength(1));
    act(() => vi.advanceTimersByTime(EDITOR_SESSION_RENEWAL_MS));
    expect(calls.map(({ path }) => path)).toEqual([OFFICE_API_PATHS.documents, renewal]);

    cleanup();
    vi.advanceTimersByTime(EDITOR_SESSION_RENEWAL_MS);
    expect(calls).toHaveLength(2);
    vi.useRealTimers();
  });

  it('takes the editor down when the page goes', async () => {
    const editors = stubDocsApi();
    stubApi({ [OFFICE_API_PATHS.documents]: json(EDITOR) });

    renderAt(`${OFFICE_WEB_PATHS.open}?${formatHandleQuery(REPORT)}`);
    await waitFor(() => expect(editors).toHaveLength(1));
    cleanup();

    expect(editors[0]?.destroyed).toBe(true);
  });

  it('says why the file can’t be opened', async () => {
    stubDocsApi();
    stubApi({
      [OFFICE_API_PATHS.documents]: json(
        { error: { message: 'Office can’t open this kind of file.' } },
        415,
      ),
    });

    renderAt(`${OFFICE_WEB_PATHS.open}?${formatHandleQuery(REPORT)}`);

    expect(await screen.findByText('Office can’t open this kind of file.')).toBeTruthy();
    expect(screen.getByRole('heading', { name: 'Unable to open this document' })).toBeTruthy();
  });

  it('says so when the Document Server’s script can’t be loaded', async () => {
    stubApi({ [OFFICE_API_PATHS.documents]: json(EDITOR) });

    renderAt(`${OFFICE_WEB_PATHS.open}?${formatHandleQuery(REPORT)}`);
    const script = await waitFor(() => {
      const found = document.head.querySelector<HTMLScriptElement>(
        'script[src="http://documents.test/web-apps/apps/api/documents/api.js"]',
      );
      expect(found).not.toBeNull();
      return found as HTMLScriptElement;
    });
    act(() => {
      script.dispatchEvent(new Event('error'));
    });

    expect(await screen.findByText(/The document server can’t be reached/)).toBeTruthy();
  });

  it('names no file without one in its query', async () => {
    stubApi({});

    renderAt(OFFICE_WEB_PATHS.open);

    expect(await screen.findByText(/this address names no file/)).toBeTruthy();
  });
});
