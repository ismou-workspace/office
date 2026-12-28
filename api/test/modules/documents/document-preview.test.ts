import { describe, expect, it } from 'vitest';
import { CALLBACK_URL, createOfficeTestApp, PNG } from '../../support/office-test-app';

describe('previewing a file', () => {
  it('answers a picture of its first page, drawn by the Document Server', async () => {
    const test = createOfficeTestApp();

    const response = await test.preview();

    expect(response.status).toBe(200);
    expect(response.headers.get('content-type')).toBe('image/png');
    expect(new Uint8Array(await response.arrayBuffer())).toEqual(PNG);
    const [conversion] = test.state.documentServer.conversions;
    expect(conversion).toMatchObject({
      filetype: 'docx',
      outputtype: 'png',
      title: 'Report.docx',
      thumbnail: { first: true },
    });
    expect(String(conversion?.key)).toMatch(/^preview-/);
    expect(String(conversion?.url)).toMatch(new RegExp(`^${CALLBACK_URL}/`));
    // The Document Server read the file through Office, Office through the core with the grant.
    expect(test.state.documentServer.read).toEqual([new TextEncoder().encode('original document')]);
    expect(test.state.coreCalls.map(({ token }) => token)).toEqual([
      'preview-grant',
      'preview-grant',
    ]);
  });

  it('forgets the session it opened for the Document Server', async () => {
    const test = createOfficeTestApp();
    await test.preview();
    const url = String(test.state.documentServer.conversions[0]?.url);
    const token = await test.signDocumentServerToken({ payload: { url } });

    const response = await test.app.request(url, { headers: { authorization: `Bearer ${token}` } });

    expect(response.status).toBe(404);
  });

  it('says why when the Document Server can’t draw it', async () => {
    const failing = createOfficeTestApp();
    failing.state.documentServer.conversionError = -4;
    const refused = await failing.preview();
    expect(refused.status).toBe(502);
    expect(await refused.json()).toEqual({
      error: { message: 'The document server couldn’t draw this file (error -4).' },
    });

    const down = createOfficeTestApp();
    down.state.documentServer.down = true;
    const unreachable = await down.preview();
    expect(unreachable.status).toBe(502);
    expect(await unreachable.json()).toEqual({
      error: { message: 'The document server can’t be reached.' },
    });
  });

  it('draws no folder', async () => {
    const test = createOfficeTestApp();

    expect((await test.preview('folder')).status).toBe(415);
    expect(test.state.documentServer.conversions).toEqual([]);
  });
});
