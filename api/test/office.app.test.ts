import {
  APP_PROTOCOL_PATHS,
  type AppManifest,
  AppManifestSchema,
} from '@ismou-workspace/contracts';
import { kindIconPath } from '@ismou-workspace/office-contracts';
import { kindIconSvg } from '@ismou-workspace/ui/brand/kind-icons';
import { describe, expect, it } from 'vitest';
import { createOfficeTestApp } from './support/office-test-app';

const OPENED = ['document', 'spreadsheet', 'presentation', 'pdf', 'markdown', 'diagram'];

const TEMPLATES = {
  document: '/templates/document.docx',
  spreadsheet: '/templates/spreadsheet.xlsx',
  presentation: '/templates/presentation.pptx',
  form: '/templates/form.pdf',
};

describe('Office', () => {
  it('handles files for other apps, out of the app switcher, and provides nothing', async () => {
    const { app } = createOfficeTestApp();
    const manifest = (await (await app.request(APP_PROTOCOL_PATHS.manifest)).json()) as AppManifest;

    expect(manifest.id).toBe('office');
    expect(manifest.listed).toBe(false);
    expect(manifest.permissions).toEqual(['account:read', 'drive.item:read', 'drive.item:write']);
    expect(manifest.types.map(({ id }) => id)).toEqual(['drive.item']);
    expect(manifest.provides).toEqual({});
    expect(manifest.handles).toEqual({ 'drive.item': { open: OPENED, preview: OPENED } });
    expect(AppManifestSchema.safeParse(manifest).success).toBe(true);
  });

  it('supports every kind it handles, with its icon, and a template for those it creates', async () => {
    const { app } = createOfficeTestApp();
    const manifest = (await (await app.request(APP_PROTOCOL_PATHS.manifest)).json()) as AppManifest;

    expect(manifest.kinds).toEqual({
      'drive.item': [
        { kind: 'document', icon: '/icons/document.svg', template: TEMPLATES.document },
        { kind: 'spreadsheet', icon: '/icons/spreadsheet.svg', template: TEMPLATES.spreadsheet },
        {
          kind: 'presentation',
          icon: '/icons/presentation.svg',
          template: TEMPLATES.presentation,
        },
        { kind: 'form', icon: '/icons/form.svg', template: TEMPLATES.form },
        { kind: 'pdf', icon: '/icons/pdf.svg' },
        { kind: 'markdown', icon: '/icons/markdown.svg' },
        { kind: 'diagram', icon: '/icons/diagram.svg' },
      ],
    });
  });

  it('serves the icon of each kind it handles, for other apps to show', async () => {
    const { app } = createOfficeTestApp();

    const response = await app.request(kindIconPath('spreadsheet'));

    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toBe('image/svg+xml; charset=utf-8');
    expect(response.headers.get('cache-control')).toBe('public, no-cache');
    expect(response.headers.get('etag')).toBeTruthy();
    expect(response.headers.get('cross-origin-resource-policy')).toBe('cross-origin');
    expect(await response.text()).toBe(kindIconSvg('spreadsheet'));
    expect((await app.request(kindIconPath('folder'))).status).toBe(404);
    expect((await app.request('/icons/document.png')).status).toBe(404);
  });
});

describe('the templates', () => {
  it('serves each template as its kind’s file, cacheable', async () => {
    const test = createOfficeTestApp();
    const types = {
      document: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      spreadsheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      presentation: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      form: 'application/pdf',
    };

    for (const [kind, path] of Object.entries(TEMPLATES) as [keyof typeof TEMPLATES, string][]) {
      const response = await test.app.request(path);

      expect(response.status).toBe(200);
      expect(response.headers.get('content-type')).toBe(types[kind]);
      expect(response.headers.get('cache-control')).toBe('public, max-age=86400');
      const file = path.split('/').at(-1) ?? '';
      expect(new Uint8Array(await response.arrayBuffer())).toEqual(test.template('en', file));
    }
  });

  it('serves them in the language asked, English otherwise', async () => {
    const test = createOfficeTestApp();
    const bytes = async (query: string) =>
      new Uint8Array(await (await test.app.request(`${TEMPLATES.document}${query}`)).arrayBuffer());

    const french = test.template('fr', 'document.docx');
    const english = test.template('en', 'document.docx');
    expect(french).not.toEqual(english);
    expect(await bytes('?locale=fr')).toEqual(french);
    expect(await bytes('?locale=fr-FR')).toEqual(french);
    expect(await bytes('?locale=de')).toEqual(english);
    expect(await bytes('')).toEqual(english);
  });

  it('serves only its templates', async () => {
    const { app } = createOfficeTestApp();

    for (const path of [
      '/templates/pdf.pdf',
      '/templates/document.xlsx',
      '/templates/..%2Fen%2Fdocument.docx',
      '/templates/NOTICE',
    ]) {
      expect((await app.request(path)).status).toBe(404);
    }
  });
});
