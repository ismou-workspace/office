import {
  DOCUMENT_SERVER_SECRET_MIN_LENGTH,
  type DocumentServerSettings,
  OFFICE_API_PATHS,
} from '@ismou-workspace/office-contracts';
import { createQueryClient } from '@ismou-workspace/web-kit';
import { QueryClientProvider } from '@tanstack/react-query';
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { DocumentServerForm } from '../../src/features/settings/document-server-form';

const FIRST: DocumentServerSettings = {
  configured: false,
  url: null,
  internalUrl: null,
  callbackUrl: null,
  secretHint: null,
  officeUrl: 'http://localhost:4500',
  updatedAt: null,
};

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
});

const field = (label: RegExp | string) => screen.getByLabelText(label) as HTMLInputElement;
const type = (label: RegExp | string, value: string) =>
  fireEvent.change(field(label), { target: { value } });
const save = () => screen.getByRole('button', { name: 'Save' }) as HTMLButtonElement;

function renderForm(settings: DocumentServerSettings) {
  const bodies: unknown[] = [];
  vi.stubGlobal('fetch', async (input: RequestInfo | URL, init?: RequestInit) => {
    if (init?.method === 'PUT') {
      bodies.push(JSON.parse(String(init.body)));
      expect(String(input)).toBe(OFFICE_API_PATHS.documentServerSettings);
    }
    return new Response(JSON.stringify({ ...settings, configured: true }), {
      headers: { 'content-type': 'application/json' },
    });
  });
  render(
    <QueryClientProvider client={createQueryClient()}>
      <DocumentServerForm settings={settings} />
    </QueryClientProvider>,
  );
  return bodies;
}

describe('the document server form', () => {
  it('needs an address, and a secret long enough at first', () => {
    renderForm(FIRST);
    expect(save().disabled).toBe(true);

    type('Address', 'http://documents.test');
    expect(save().disabled).toBe(true);

    type('Secret', 'x'.repeat(DOCUMENT_SERVER_SECRET_MIN_LENGTH - 1));
    expect(save().disabled).toBe(true);

    type('Secret', 'x'.repeat(DOCUMENT_SERVER_SECRET_MIN_LENGTH));
    expect(save().disabled).toBe(false);
  });

  it('sends blank optional addresses as none, and no secret when it keeps the saved one', async () => {
    const bodies = renderForm({
      ...FIRST,
      configured: true,
      url: 'http://documents.test',
      secretHint: 'cret',
    });
    type('Address', ' http://documents.example ');
    fireEvent.click(save());

    await waitFor(() => expect(bodies).toHaveLength(1));
    expect(bodies[0]).toEqual({
      url: 'http://documents.example',
      internalUrl: null,
      callbackUrl: null,
    });
  });
});
