import type { HandleTarget } from '@ismou-workspace/contracts';
import { KindIcon, PageHead } from '@ismou-workspace/ui';
import { kindOf } from '@ismou-workspace/ui/brand/kind-icons';
import { useMessages } from '../../translations';
import { useDocumentAsk } from './use-document-ask';

export interface DocumentHeaderProps {
  target: HandleTarget | null;
  name: string | undefined;
  /** The line under the name. */
  line: string;
  /** The kind Office answers, when it does. */
  kind?: string | null | undefined;
  onBack: () => void;
}

/** Back, the file's name and how it stands, and its kind. Over the opening and failure states. */
export function DocumentHeader({ target, name, line, kind, onBack }: DocumentHeaderProps) {
  const t = useMessages();
  useDocumentAsk(target, name);

  const known = kind && kind !== 'form' ? kind : name ? kindOf(null, name) : undefined;

  return (
    <div className="px-4">
      <PageHead
        title={name ?? t.appName}
        onBack={onBack}
        sentence={<span role="status">{line}</span>}
        tools={known && <KindIcon kind={known as ReturnType<typeof kindOf>} size={40} />}
      />
    </div>
  );
}
