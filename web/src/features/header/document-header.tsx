import { type OpenBarRequest, useOpenBar, usePageContext } from '@ismou-workspace/app-react';
import type { HandleTarget, PageEntity } from '@ismou-workspace/contracts';
import { DRIVE_ITEM_TYPE_ID } from '@ismou-workspace/drive-contracts';
import { IconButton, KindIcon, PageHead } from '@ismou-workspace/ui';
import { kindOf } from '@ismou-workspace/ui/brand/kind-icons';
import { ChatCircleIcon } from '@phosphor-icons/react';
import { useEffect, useRef } from 'react';
import { viaPointer } from '../../api/documents.api';
import { useMessages } from '../../translations';

export interface DocumentHeaderProps {
  target: HandleTarget | null;
  name: string | undefined;
  /** The line under the name. */
  line: string;
  /** The kind Office answers, when it does. */
  kind?: string | null | undefined;
  onBack: () => void;
}

/** Back, the file's name and how it stands, its kind, and Artemis with the file attached. */
export function DocumentHeader({ target, name, line, kind, onBack }: DocumentHeaderProps) {
  const t = useMessages();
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
  // The page has no bar: its key is the header's. Inside the editor's frame it is the editor's.
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.key.toLowerCase() !== 'j' || !(event.ctrlKey || event.metaKey)) return;
      event.preventDefault();
      openBar(ask.current);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [openBar]);

  const known = kind && kind !== 'form' ? kind : name ? kindOf(null, name) : undefined;

  return (
    <div className="px-7 phone:px-4">
      <PageHead
        title={name ?? t.appName}
        onBack={onBack}
        sentence={<span role="status">{line}</span>}
        tools={
          <>
            {known && <KindIcon kind={known as ReturnType<typeof kindOf>} size={40} />}
            <IconButton
              icon={ChatCircleIcon}
              label={t.header.ask}
              title={t.header.readsSaved}
              onClick={() => openBar(ask.current)}
            />
          </>
        }
      />
    </div>
  );
}
