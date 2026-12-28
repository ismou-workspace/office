/*
 * The ONLYOFFICE Document Server's browser API (`DocsAPI`), loaded from the server itself:
 * the editor and the server must be of the same version.
 */

/** An editor mounted in the page. */
export interface DocEditor {
  destroyEditor(): void;
}

export interface DocsApi {
  DocEditor: new (placeholderId: string, config: Record<string, unknown>) => DocEditor;
}

declare global {
  interface Window {
    DocsAPI?: DocsApi;
  }
}

/** Where a Document Server serves its browser API. */
export const DOCS_API_PATH = '/web-apps/apps/api/documents/api.js';

const loads = new Map<string, Promise<DocsApi>>();

/** Loads the Document Server's script once; a failed load may be tried again. */
export function loadDocsApi(documentServerUrl: string): Promise<DocsApi> {
  if (window.DocsAPI) return Promise.resolve(window.DocsAPI);
  const src = `${documentServerUrl}${DOCS_API_PATH}`;
  let load = loads.get(src);
  if (!load) {
    load = new Promise<DocsApi>((resolve, reject) => {
      const script = document.createElement('script');
      script.src = src;
      script.async = true;
      script.onload = () =>
        window.DocsAPI ? resolve(window.DocsAPI) : reject(new Error('DocsAPI is missing.'));
      script.onerror = () => {
        loads.delete(src);
        script.remove();
        reject(new Error(`Unable to load ${src}.`));
      };
      document.head.append(script);
    });
    loads.set(src, load);
  }
  return load;
}
