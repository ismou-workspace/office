import { describe, expect, it } from 'vitest';
import {
  documentFormat,
  documentKey,
  previewKey,
} from '../../../src/modules/documents/document-formats';

const ref = { type: 'drive.item', providerId: 'drive', ownerId: 'ada', id: 'report' };

describe('document formats', () => {
  it('opens a file in the editor of its extension, editable when it writes it back', () => {
    expect(documentFormat({ name: 'Report.docx', contentType: null }, 'document')).toEqual({
      fileType: 'docx',
      documentType: 'word',
      editable: true,
    });
    expect(documentFormat({ name: 'Budget.ODS', contentType: null }, 'spreadsheet')).toEqual({
      fileType: 'ods',
      documentType: 'cell',
      editable: true,
    });
    expect(documentFormat({ name: 'Old.ppt', contentType: null }, 'presentation')).toEqual({
      fileType: 'ppt',
      documentType: 'slide',
      editable: false,
    });
    expect(documentFormat({ name: 'Scan.pdf', contentType: null }, 'pdf')?.documentType).toBe(
      'pdf',
    );
  });

  it('only shows diagrams and Markdown', () => {
    expect(documentFormat({ name: 'Plan.vsdx', contentType: null }, 'diagram')).toEqual({
      fileType: 'vsdx',
      documentType: 'diagram',
      editable: false,
    });
    expect(documentFormat({ name: 'README.md', contentType: null }, 'markdown')).toEqual({
      fileType: 'md',
      documentType: 'word',
      editable: false,
    });
  });

  it('falls back on the content type when the name says nothing it knows', () => {
    expect(
      documentFormat(
        {
          name: 'Report',
          contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        },
        'document',
      )?.fileType,
    ).toBe('docx');
    expect(
      documentFormat({ name: 'notes.v2', contentType: 'text/csv; charset=utf-8' }, 'spreadsheet')
        ?.fileType,
    ).toBe('csv');
    expect(
      documentFormat({ name: 'Archive', contentType: 'application/zip' }, 'document'),
    ).toBeUndefined();
  });

  it('keys each version of a file, and its previews apart', () => {
    const key = documentKey(ref, '2026-11-02T10:00:00.000Z');

    expect(key).toMatch(/^[A-Za-z0-9_-]{43}$/);
    expect(documentKey(ref, '2026-11-02T10:00:00.000Z')).toBe(key);
    expect(documentKey(ref, '2026-11-03T10:00:00.000Z')).not.toBe(key);
    expect(documentKey({ ...ref, id: 'other' }, '2026-11-02T10:00:00.000Z')).not.toBe(key);
    expect(previewKey(ref, '2026-11-02T10:00:00.000Z')).toMatch(/^preview-/);
    expect(previewKey(ref, '2026-11-02T10:00:00.000Z')).not.toContain(key);
  });
});
