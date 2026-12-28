import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { DOCS_API_PATH, loadDocsApi } from '../../src/features/editor/docs-api';

const scripts = () => [...document.head.querySelectorAll<HTMLScriptElement>('script')];

beforeEach(() => {
  delete window.DocsAPI;
});

afterEach(() => {
  for (const script of scripts()) script.remove();
  delete window.DocsAPI;
});

describe('loading the Document Server’s script', () => {
  it('loads it once for everyone asking, and answers its API when it is there', async () => {
    const url = 'http://once.test';
    const first = loadDocsApi(url);
    const second = loadDocsApi(url);
    expect(scripts().filter((script) => script.src === `${url}${DOCS_API_PATH}`)).toHaveLength(1);

    const api = { DocEditor: class {} } as never;
    window.DocsAPI = api;
    scripts()[0]?.dispatchEvent(new Event('load'));

    expect(await first).toBe(api);
    expect(await second).toBe(api);
    // Already defined: no second script.
    expect(await loadDocsApi(url)).toBe(api);
    expect(scripts()).toHaveLength(1);
  });

  it('says so when the script defines nothing', async () => {
    const load = loadDocsApi('http://empty.test');
    scripts()[0]?.dispatchEvent(new Event('load'));

    await expect(load).rejects.toThrow('DocsAPI is missing.');
  });

  it('forgets a failed load and its script, so that asking again tries again', async () => {
    const url = 'http://down.test';
    const failed = loadDocsApi(url);
    scripts()[0]?.dispatchEvent(new Event('error'));
    await expect(failed).rejects.toThrow(`Unable to load ${url}${DOCS_API_PATH}.`);
    expect(scripts()).toHaveLength(0);

    const again = loadDocsApi(url);
    expect(scripts()).toHaveLength(1);
    window.DocsAPI = { DocEditor: class {} } as never;
    scripts()[0]?.dispatchEvent(new Event('load'));
    await expect(again).resolves.toBe(window.DocsAPI);
  });
});
