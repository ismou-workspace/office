import { AppAccount, AppBar, usePageContext } from '@ismou-workspace/app-react';
import { SUPPORTED_FILES } from '@ismou-workspace/office-contracts';
import { AppPage, Button, GroupTitle, List, Row, Words } from '@ismou-workspace/ui';
import type { Kind } from '@ismou-workspace/ui/brand/kind-icons';
import { navigateToUrl } from '@ismou-workspace/web-kit';
import { useFileProvider } from '../features/editor/use-provider';
import { useMessages } from '../translations';

const OLDER = ['doc', 'xls', 'ppt'] as const;

/** `a, b and c`: the last two joined by the word, as the page's own sentences join them. */
const joinWithAnd = (items: readonly string[], and: string) => {
  const last = items.at(-1) ?? '';
  return items.length > 1 ? `${items.slice(0, -1).join(', ')} ${and} ${last}` : last;
};

/** Office has no page of its own: other apps open their files here. */
export function HomePage() {
  const t = useMessages();
  const provider = useFileProvider();
  usePageContext({
    title: t.appName,
    description: 'What Office opens. It stores no files itself.',
  });

  const older = SUPPORTED_FILES.viewOnly.filter((type) => OLDER.includes(type as never));
  const others = SUPPORTED_FILES.viewOnly.filter((type) => !OLDER.includes(type as never));
  const rows: { id: string; kind: Kind; title: string; types: string }[] = [
    ['documents', 'document'] as const,
    ['spreadsheets', 'spreadsheet'] as const,
    ['presentations', 'presentation'] as const,
    ['forms', 'pdf'] as const,
  ].map(([id, kind]) => ({
    id,
    kind,
    title: t.home[id],
    types: SUPPORTED_FILES[id].join(', '),
  }));
  rows.push({
    id: 'viewOnly',
    kind: 'markdown',
    title: t.home.viewOnly,
    types: t.home.viewOnlyDetail(others.join(', '), joinWithAnd(older, t.home.and)),
  });

  return (
    <AppPage
      words={
        <Words
          places={[{ id: 'home', label: t.appName, href: '/' }]}
          current="home"
          onSelect={() => {}}
        />
      }
      account={<AppAccount />}
      bar={<AppBar />}
    >
      <div className="mx-auto grid max-w-140 justify-items-start">
        <p className="text-reading">{t.home.text}</p>
        {provider && (
          <Button className="mt-7" variant="white" onClick={() => navigateToUrl(provider.url)}>
            {t.states.goTo(provider.name)}
          </Button>
        )}
        <GroupTitle>{t.home.supported}</GroupTitle>
        <List className="w-full">
          {rows.map((row) => (
            <li key={row.id}>
              <Row media={{ kind: row.kind }} title={row.title} detail={row.types} />
            </li>
          ))}
        </List>
      </div>
    </AppPage>
  );
}
