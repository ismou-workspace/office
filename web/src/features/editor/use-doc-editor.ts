import type { OfficeEditor } from '@ismou-workspace/office-contracts';
import { useEffect, useRef, useState } from 'react';
import { type DocEditor, loadDocsApi } from './docs-api';

export interface DocEditorState {
  /** `failed`: the Document Server's script didn't load. */
  load: 'loading' | 'ready' | 'failed';
  /** Changes on their way to the server. */
  saving: boolean;
  /** The editor lost the connection, or said it can't go on. */
  lost: boolean;
}

const LOADING: DocEditorState = { load: 'loading', saving: false, lost: false };

let placeholders = 0;

/**
 * Mounts the Document Server's editor in the element `surfaceRef` points at, with the signed
 * configuration Office's API answered, and takes it down when the page goes.
 */
export function useDocEditor(editor: OfficeEditor, phone: boolean) {
  const surfaceRef = useRef<HTMLDivElement>(null);
  const [state, setState] = useState<DocEditorState>(LOADING);

  useEffect(() => {
    const surface = surfaceRef.current;
    let cancelled = false;
    let instance: DocEditor | undefined;
    const change = (next: Partial<DocEditorState>) => setState((now) => ({ ...now, ...next }));
    setState(LOADING);
    loadDocsApi(editor.documentServerUrl).then(
      (docsApi) => {
        if (cancelled || !surface) return;
        // The editor replaces its placeholder with its frame: a fresh one each time.
        const placeholder = document.createElement('div');
        placeholders += 1;
        placeholder.id = `office-editor-${placeholders}`;
        surface.replaceChildren(placeholder);
        instance = new docsApi.DocEditor(placeholder.id, {
          ...editor.config,
          ...(phone && { type: 'mobile' }),
          events: {
            onAppReady: () => change({ load: 'ready' }),
            onDocumentStateChange: (event: { data: boolean }) =>
              change({ saving: event.data, ...(event.data && { lost: false }) }),
            onError: () => change({ lost: true }),
          },
        });
      },
      () => {
        if (!cancelled) change({ load: 'failed' });
      },
    );
    return () => {
      cancelled = true;
      instance?.destroyEditor();
      surface?.replaceChildren();
    };
  }, [editor, phone]);

  return { surfaceRef, state };
}
