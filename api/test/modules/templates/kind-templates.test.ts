import { LOCALES } from '@ismou-workspace/contracts';
import { describe, expect, it } from 'vitest';
import { createKindTemplates, KIND_TEMPLATES } from '../../../src/modules/templates/kind-templates';
import { TEMPLATES_FOLDER } from '../../support/office-test-app';

/** What each template starts with: a ZIP (Office Open XML) or a PDF. */
const SIGNATURES = { document: 'PK', spreadsheet: 'PK', presentation: 'PK', form: '%PDF' };

describe('kind templates', () => {
  it('has a template of every kind in every language', async () => {
    const templates = createKindTemplates({ templatesFolder: TEMPLATES_FOLDER });

    for (const locale of LOCALES) {
      for (const [kind, { file }] of Object.entries(KIND_TEMPLATES)) {
        const bytes = await templates.read(file, locale);
        const signature = SIGNATURES[kind as keyof typeof SIGNATURES];
        expect(new TextDecoder().decode(bytes.slice(0, signature.length))).toBe(signature);
      }
    }
  });
});
