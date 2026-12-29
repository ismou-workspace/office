import { type OpenBarRequest, useOpenBar, usePageContext } from '@ismou-workspace/app-react';
import type { HandleTarget, PageEntity } from '@ismou-workspace/contracts';
import { DRIVE_ITEM_TYPE_ID } from '@ismou-workspace/drive-contracts';
import { useEffect, useRef } from 'react';
import { viaPointer } from '../../api/documents.api';

/**
 * Artemis reads the open file as last saved: the page names it in its context, and Ctrl+J asks
 * the bar about it with the file attached.
 */
export function useDocumentAsk(target: HandleTarget | null, name: string | undefined) {
  const openBar = useOpenBar();
  const entities: PageEntity[] =
    target && name
      ? [
          {
            type: DRIVE_ITEM_TYPE_ID,
            providerId: target.providerId,
            ownerId: target.ownerId,
            id: target.id,
            via: viaPointer(target.via),
            title: name,
            selected: true,
          },
        ]
      : [];
  usePageContext({
    ...(name && { title: name }),
    description: 'A file open in Office. Artemis reads the last saved version.',
    entities,
  });

  const ask = useRef<OpenBarRequest>({ mode: 'ask' });
  ask.current = { mode: 'ask', attach: entities };
  // The page has no bar: its key is the page's own. Inside the editor's frame it is the editor's.
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.key.toLowerCase() !== 'j' || !(event.ctrlKey || event.metaKey)) return;
      event.preventDefault();
      openBar(ask.current);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [openBar]);
}
