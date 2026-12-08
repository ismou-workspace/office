import {
  type DocumentServerSettings,
  OFFICE_API_PATHS,
  OFFICE_TOPICS,
} from '@ismou-workspace/office-contracts';
import { createQueryClient } from '@ismou-workspace/web-kit';
import { QueryClientProvider } from '@tanstack/react-query';
import { act, cleanup, renderHook, waitFor } from '@testing-library/react';
import type { ReactNode } from 'react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { useDocumentServer } from '../../src/features/settings/use-document-server';

const SETTINGS: DocumentServerSettings = {
  configured: true,
  url: 'http://documents.test',
  internalUrl: null,
  callbackUrl: null,
  secretHint: 'cret',
  officeUrl: 'http://localhost:4500',
  updatedAt: '2026-12-08T10:00:00.000Z',
};

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
});

describe('the document server’s settings', () => {
  it('read again when their topic is reported', async () => {
    const fetch = vi.fn(
      async (_input: RequestInfo | URL) =>
        new Response(JSON.stringify(SETTINGS), {
          headers: { 'content-type': 'application/json' },
        }),
    );
    vi.stubGlobal('fetch', fetch);
    const queryClient = createQueryClient();
    const wrapper = ({ children }: { children: ReactNode }) => (
      <QueryClientProvider client={queryClient}>{children}</QueryClientProvider>
    );

    const { result } = renderHook(() => useDocumentServer(), { wrapper });
    await waitFor(() => expect(result.current.data).toEqual(SETTINGS));
    expect(fetch).toHaveBeenCalledTimes(1);
    expect(String(fetch.mock.calls[0]?.[0])).toBe(OFFICE_API_PATHS.documentServerSettings);

    // As a live notice of the topic refetches it.
    await act(() => queryClient.invalidateQueries({ queryKey: [OFFICE_TOPICS.documentServer] }));
    expect(fetch).toHaveBeenCalledTimes(2);
  });
});
