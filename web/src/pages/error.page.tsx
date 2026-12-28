import { Button, Empty } from '@ismou-workspace/ui';
import { useNavigate } from 'react-router';
import { OFFICE_WEB_PATHS } from '../app.paths';
import { useMessages } from '../translations';

export function NotFoundPage() {
  const t = useMessages().states;
  const navigate = useNavigate();
  return (
    <Empty
      title={t.notFound}
      action={
        <Button variant="ink" onClick={() => void navigate(OFFICE_WEB_PATHS.home)}>
          {t.home}
        </Button>
      }
    />
  );
}

/** A rendering that failed. */
export function ErrorPage() {
  const t = useMessages();
  return (
    <Empty
      title={t.states.brokenTitle}
      action={
        <Button variant="ink" onClick={() => window.location.reload()}>
          {t.common.retry}
        </Button>
      }
    />
  );
}
