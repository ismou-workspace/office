import { PlatformProvider, relayed } from '@ismou-workspace/app-react';
import {
  APP_PROTOCOL_PATHS,
  type AppSessionState,
  CORE_API_PATHS,
  DEFAULT_PREFERENCES,
  fillPath,
  formatHandleQuery,
} from '@ismou-workspace/contracts';
import { DRIVE_ITEM_TYPE_ID } from '@ismou-workspace/drive-contracts';
import {
  EDITOR_SESSION_RENEWAL_MS,
  OFFICE_API_PATHS,
  type OfficeEditor,
  type OpeningFailure,
} from '@ismou-workspace/office-contracts';
import { createQueryClient } from '@ismou-workspace/web-kit';
import { QueryClientProvider } from '@tanstack/react-query';
import { act, fireEvent, render, screen } from '@testing-library/react';
import { createMemoryRouter, RouterProvider } from 'react-router';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { OFFICE_WEB_PATHS } from '../../src/app.paths';
import { appRoutes } from '../../src/app.router';
import { sameSite } from '../../src/features/header/use-back';

const REPORT = { providerId: 'drive', ownerId: 'ada', id: 'report', via: null, kind: 'document' };
const OPEN = `${OFFICE_WEB_PATHS.open}?${formatHandleQuery(REPORT)}`;

const EDITOR: OfficeEditor = {
  sessionId: 'session',
  documentServerUrl: 'http://documents.test',
  document: { name: 'Report.docx', kind: 'document', mode: 'edit', backUrl: null },
  config: { documentType: 'word', document: { key: 'key' }, token: 'signed' },
};

interface Events {
  onAppReady: () => void;
  onDocumentStateChange: (event: { data: boolean }) => void;
  onError: () => void;
}

/** The Document Server's browser API, as its script defines it. */
function stubDocsApi() {
  const editors: { config: Record<string, unknown>; destroyed: boolean }[] = [];
  window.DocsAPI = {
    DocEditor: class {
      readonly entry;
      constructor(_placeholder: string, config: Record<string, unknown>) {
        this.entry = { config, destroyed: false };
        editors.push(this.entry);
      }
      destroyEditor() {
        this.entry.destroyed = true;
      }
    },
  };
  return editors;
}

interface Options {
  path?: string;
  opening?: unknown;
  administrator?: boolean;
  locale?: 'en' | 'fr';
  renewal?: number;
}

function renderOffice({
  path = OPEN,
  opening = { status: 'opened', editor: EDITOR },
  administrator = false,
  locale = 'en',
  renewal = 204,
}: Options = {}) {
  const session: AppSessionState = {
    status: 'authenticated',
    appId: 'office',
    account: {
      id: '0a7d3c52-6f1e-4b8a-9c2d-1e4f5a6b7c8d',
      email: 'ada@example.com',
      name: 'Ada Lovelace',
      avatar: { kind: 'generated', seed: '0a7d3c52-6f1e-4b8a-9c2d-1e4f5a6b7c8d' },
    },
    permissions: ['account:read', 'drive.item:read', 'drive.item:write'],
    preferences: { ...DEFAULT_PREFERENCES, locale },
    administrator,
    coreUrl: 'http://core.test/',
  };
  const sent: string[] = [];
  vi.stubGlobal(
    'fetch',
    vi.fn<typeof fetch>(async (input, init) => {
      const url = new URL(String(input), 'http://web.test');
      sent.push(`${init?.method ?? 'GET'} ${url.pathname}`);
      if (url.pathname === APP_PROTOCOL_PATHS.session) return Response.json(session);
      if (url.pathname === OFFICE_API_PATHS.documents) return Response.json(opening);
      if (url.pathname.endsWith('/renewal')) return new Response(null, { status: renewal });
      if (url.pathname === relayed(CORE_API_PATHS.entityProviders)) {
        return Response.json({
          providers: [
            {
              type: DRIVE_ITEM_TYPE_ID,
              provider: {
                id: 'drive',
                name: 'Drive',
                url: 'http://drive.test/',
                iconUrl: 'http://drive.test/icon.svg',
                operations: [],
                consented: true,
                external: false,
              },
            },
          ],
        });
      }
      if (
        url.pathname.startsWith(
          relayed(fillPath(CORE_API_PATHS.entities, { type: DRIVE_ITEM_TYPE_ID })),
        )
      ) {
        return new Response('', { status: 404 });
      }
      return new Response('', { status: 404 });
    }),
  );
  const router = createMemoryRouter(appRoutes, { initialEntries: [path] });
  render(
    <QueryClientProvider client={createQueryClient()}>
      <PlatformProvider>
        <RouterProvider router={router} />
      </PlatformProvider>
    </QueryClientProvider>,
  );
  return { sent };
}

const failure = (reason: OpeningFailure) => ({
  status: 'failed',
  reason,
  file: { name: 'Report.docx', kind: 'document' },
});

const line = () => screen.getByText(/…$|Saved|View only|Not saved/, { selector: '[role=status]' });

afterEach(() => {
  vi.useRealTimers();
  delete window.DocsAPI;
});

describe('what didn’t open', () => {
  it.each([
    ['not-responding', 'The document server isn’t responding', 'Try again'],
    ['unsupported', 'Office can’t open this type of file', 'Download'],
    ['missing', 'No document to open', 'Go to Drive'],
    ['not-set-up', 'Office isn’t set up yet', 'Back'],
    ['forbidden', 'Office can’t read your files', 'Open settings'],
  ] as const)('%s says why and offers a way on', async (reason, title, button) => {
    renderOffice({ opening: failure(reason) });
    expect(await screen.findByText(title)).toBeDefined();
    expect((await screen.findAllByRole('button', { name: button })).length).toBeGreaterThan(0);
  });

  it('sends an administrator to the settings when nothing is set up', async () => {
    renderOffice({ opening: failure('not-set-up'), administrator: true });
    expect(await screen.findByRole('button', { name: 'Open settings' })).toBeDefined();
  });

  it('tries again when asked', async () => {
    const { sent } = renderOffice({ opening: failure('not-responding') });
    fireEvent.click(await screen.findByRole('button', { name: 'Try again' }));
    await vi.waitFor(() =>
      expect(sent.filter((one) => one === `POST ${OFFICE_API_PATHS.documents}`)).toHaveLength(2),
    );
  });

  it('takes a link without a file for a missing one, in French too', async () => {
    renderOffice({ path: OFFICE_WEB_PATHS.open, locale: 'fr' });
    expect(await screen.findByText('Aucun document à ouvrir')).toBeDefined();
  });
});

describe('the line under the name', () => {
  const events = (editors: ReturnType<typeof stubDocsApi>) => editors[0]?.config.events as Events;

  it('follows the editor, and takes it down on leaving', async () => {
    const editors = stubDocsApi();
    renderOffice();
    await screen.findByRole('heading', { name: 'Report.docx' });
    expect(line().textContent).toBe('Opening…');
    await vi.waitFor(() => expect(editors).toHaveLength(1));
    act(() => events(editors).onAppReady());
    expect(line().textContent).toBe('Saved automatically');
    act(() => events(editors).onDocumentStateChange({ data: true }));
    expect(line().textContent).toBe('Saving…');
    act(() => events(editors).onError());
    expect(line().textContent).toBe('Not saved: the connection was lost');
  });

  it('says a document is only viewed', async () => {
    const editors = stubDocsApi();
    renderOffice({
      opening: {
        status: 'opened',
        editor: { ...EDITOR, document: { ...EDITOR.document, mode: 'view' } },
      },
    });
    await vi.waitFor(() => expect(editors).toHaveLength(1));
    act(() => events(editors).onAppReady());
    expect(line().textContent).toBe('View only');
  });

  it('says it is not saved when the session can’t be renewed', async () => {
    vi.useFakeTimers({ shouldAdvanceTime: true });
    const editors = stubDocsApi();
    renderOffice({ renewal: 403 });
    await vi.waitFor(() => expect(editors).toHaveLength(1));
    await act(() => vi.advanceTimersByTimeAsync(EDITOR_SESSION_RENEWAL_MS));
    await vi.waitFor(() => expect(line().textContent).toBe('Not saved: the connection was lost'));
  });
});

describe('back', () => {
  it('returns to the previous page only within the same site', () => {
    const here = 'https://office.example.org/handle';
    expect(sameSite('https://drive.example.org/folders/1', here)).toBe(true);
    expect(sameSite('https://elsewhere.net/', here)).toBe(false);
    expect(sameSite('', here)).toBe(false);
    expect(sameSite('http://10.0.0.2/', 'http://10.0.0.1/')).toBe(false);
  });
});

describe('the home page', () => {
  it('says what Office opens and leads where files are', async () => {
    renderOffice({ path: '/' });
    expect(await screen.findByText(/It doesn’t store any files itself/)).toBeDefined();
    expect(await screen.findByRole('button', { name: 'Go to Drive' })).toBeDefined();
    expect(screen.getByText('docx, odt, rtf, txt')).toBeDefined();
    expect(screen.getByText('md, vsdx, odg, and older doc, xls, and ppt files')).toBeDefined();
  });
});
