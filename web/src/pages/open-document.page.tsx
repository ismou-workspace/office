import { useAppSession } from '@ismou-workspace/app-react';
import { type HandleTarget, parseHandleQuery } from '@ismou-workspace/contracts';
import { kindIconPath, type OfficeEditor } from '@ismou-workspace/office-contracts';
import { Button, Empty, Spinner, useFavicon, usePageTitle } from '@ismou-workspace/ui';
import { navigateToUrl } from '@ismou-workspace/web-kit';
import { useState } from 'react';
import { useSearchParams } from 'react-router';
import { downloadUrl } from '../api/documents.api';
import { useDocEditor } from '../features/editor/use-doc-editor';
import {
  pageReferrer,
  useFileName,
  useOpening,
  useSessionRenewal,
} from '../features/editor/use-opening';
import { usePhone } from '../features/editor/use-phone';
import { useFileProvider } from '../features/editor/use-provider';
import { DocumentHeader } from '../features/header/document-header';
import { useBack } from '../features/header/use-back';
import { useDocumentAsk } from '../features/header/use-document-ask';
import { useMessages } from '../translations';

/** `open`: another app sends someone here to see, or edit, one of its files. */
export function OpenDocumentPage() {
  const [searchParams] = useSearchParams();
  const target = parseHandleQuery(searchParams);
  return target ? <OpenedFile target={target} /> : <Missing target={null} />;
}

/** The head of the opening and failure states, over what they say; the window's own colour. */
function Frame({ header, children }: { header: React.ReactNode; children: React.ReactNode }) {
  return (
    <div data-screen className="flex h-dvh flex-col bg-mist">
      {header}
      <div className="grid min-h-0 flex-1 content-start justify-items-center gap-2 overflow-auto px-14 pt-2 pb-7 phone:px-2">
        {children}
      </div>
    </div>
  );
}

function OpenedFile({ target }: { target: HandleTarget }) {
  const t = useMessages();
  const opening = useOpening(target, pageReferrer());
  const name = useFileName(target);
  const back = useBack(null);

  if (opening.data?.status === 'opened') {
    return <Editor target={target} editor={opening.data.editor} />;
  }
  if (opening.data?.status === 'failed') {
    const { reason, file } = opening.data;
    return (
      <Failure
        target={target}
        reason={reason}
        name={file?.name ?? name}
        kind={file?.kind}
        onRetry={() => void opening.refetch()}
      />
    );
  }
  if (opening.isError) {
    return (
      <Failure
        target={target}
        reason="not-responding"
        name={name}
        onRetry={() => void opening.refetch()}
      />
    );
  }
  return (
    <Frame
      header={<DocumentHeader target={target} name={name} line={t.header.opening} onBack={back} />}
    >
      <div
        role="status"
        className="grid justify-items-center gap-2 px-7 py-18 text-center text-grey"
      >
        <Spinner />
        <b className="text-balance font-medium text-ink text-title">
          {t.states.openingTitle(name)}
        </b>
        <p>{t.states.openingText}</p>
      </div>
    </Frame>
  );
}

interface FailureProps {
  target: HandleTarget | null;
  reason: 'not-set-up' | 'not-responding' | 'unsupported' | 'missing' | 'forbidden';
  name?: string | undefined;
  kind?: string | null | undefined;
  onRetry?: () => void;
}

/** Why nothing opened, and what to do. */
function Failure({ target, reason, name, kind, onRetry }: FailureProps) {
  const t = useMessages();
  const { administrator, coreUrl } = useAppSession();
  const provider = useFileProvider();
  const back = useBack(null);
  const settings = (path: string) => () => navigateToUrl(new URL(path, coreUrl).href);
  const goBack = { label: t.common.back, onAct: back };

  const said = {
    'not-set-up': {
      title: t.states.notSetUpTitle,
      text: administrator ? t.states.notSetUpAdmin : t.states.notSetUpText,
      action: administrator
        ? { label: t.states.openSettings, onAct: settings('/settings/admin/services/office') }
        : goBack,
    },
    'not-responding': {
      title: t.states.notRespondingTitle,
      text: t.states.notRespondingText,
      action: { label: t.common.retry, onAct: () => onRetry?.() },
    },
    unsupported: {
      title: t.states.unsupportedTitle,
      text: t.states.unsupportedText,
      action: target
        ? { label: t.states.download, onAct: () => window.location.assign(downloadUrl(target)) }
        : goBack,
    },
    missing: {
      title: t.states.missingTitle,
      text: t.states.missingText,
      action: provider
        ? { label: t.states.goTo(provider.name), onAct: () => navigateToUrl(provider.url) }
        : goBack,
    },
    forbidden: {
      title: t.states.forbiddenTitle,
      text: t.states.forbiddenText,
      action: { label: t.states.openSettings, onAct: settings('/settings/apps/office') },
    },
  }[reason];

  return (
    <Frame
      header={
        <DocumentHeader target={target} name={name} kind={kind} line={t.appName} onBack={back} />
      }
    >
      <Empty
        title={said.title}
        action={
          <Button variant="ink" onClick={said.action.onAct}>
            {said.action.label}
          </Button>
        }
      >
        {said.text}
      </Empty>
    </Frame>
  );
}

function Missing({ target }: { target: null }) {
  return <Failure target={target} reason="missing" />;
}

/** Names the browser tab after the document, and gives it the icon of its kind. */
function DocumentTab({ name, kind }: OfficeEditor['document']) {
  usePageTitle(name);
  useFavicon(kindIconPath(kind));
  return null;
}

function Editor({ target, editor }: { target: HandleTarget; editor: OfficeEditor }) {
  const t = useMessages();
  const phone = usePhone();
  const { surfaceRef, state } = useDocEditor(editor, phone);
  const [unrenewed, setUnrenewed] = useState(false);
  useSessionRenewal(editor.sessionId, () => setUnrenewed(true));
  useDocumentAsk(target, editor.document.name);

  const { document: file } = editor;
  return (
    <div data-screen className="relative h-dvh bg-white">
      <DocumentTab {...file} />
      <div ref={surfaceRef} className="size-full" />
      {(state.lost || unrenewed) && (
        <p
          role="status"
          className="absolute inset-x-0 top-0 bg-butter-soft px-4 py-2 text-center text-small"
        >
          {t.header.notSaved}
        </p>
      )}
      {state.load === 'loading' && (
        <div
          role="status"
          className="absolute inset-0 grid content-center justify-items-center gap-2 bg-white text-center"
        >
          <Spinner />
          <b className="font-medium text-title">{t.states.openingTitle(file.name)}</b>
          <p className="text-grey">{t.states.openingText}</p>
        </div>
      )}
      {state.load === 'failed' && (
        <Empty
          className="absolute inset-0 content-center bg-white"
          title={t.states.notRespondingTitle}
          action={
            <Button variant="ink" onClick={() => window.location.reload()}>
              {t.common.retry}
            </Button>
          }
        >
          {t.states.notRespondingText}
        </Empty>
      )}
    </div>
  );
}
