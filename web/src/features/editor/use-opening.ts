import { entityQueryKeys } from '@ismou-workspace/app-react';
import type { HandleTarget } from '@ismou-workspace/contracts';
import { DRIVE_ITEM_TYPE_ID } from '@ismou-workspace/drive-contracts';
import { EDITOR_SESSION_RENEWAL_MS } from '@ismou-workspace/office-contracts';
import { useQuery } from '@tanstack/react-query';
import { useEffect, useRef } from 'react';
import { openDocument, readName, renewSession } from '../../api/documents.api';

/*
 * Opening starts a session at the server: one request per page, never sent again by itself (a
 * refocus, a remount, the file changing: the Document Server keeps the editor up to date, and a
 * new session would remount it), only when asked.
 */
const ONCE = {
  staleTime: 'static',
  gcTime: Number.POSITIVE_INFINITY,
  retry: false,
} as const;

const keyOf = ({ providerId, ownerId, id, via }: HandleTarget) =>
  [...entityQueryKeys.lists(DRIVE_ITEM_TYPE_ID), 'open', providerId, ownerId, id, via] as const;

/** The longest referrer Office's API takes. */
const MAX_REFERRER_LENGTH = 2048;

/** The page (another app's) that sent the person here, if the browser says it. */
export function pageReferrer(): string | null {
  const referrer = URL.parse(document.referrer);
  const usable =
    referrer &&
    referrer.origin !== window.location.origin &&
    /^https?:$/.test(referrer.protocol) &&
    referrer.href.length <= MAX_REFERRER_LENGTH;
  return usable ? referrer.href : null;
}

/** An editing session on the file the page names, or why there is none. */
export function useOpening(target: HandleTarget, referrer: string | null) {
  const { providerId, ownerId, id, via } = target;
  return useQuery({
    queryKey: [...keyOf(target), referrer],
    queryFn: ({ signal }) => openDocument({ providerId, ownerId, id, via, referrer }, signal),
    ...ONCE,
  });
}

/** The file's name while it opens; none if it can't be read. */
export function useFileName(target: HandleTarget): string | undefined {
  return useQuery({
    queryKey: [...keyOf(target), 'name'],
    queryFn: ({ signal }) => readName(target, signal),
    ...ONCE,
  }).data;
}

/** Renews the editing session while the editor is open (`EDITOR_SESSION_RENEWAL_MS`). */
export function useSessionRenewal(sessionId: string, onFail: () => void) {
  const failed = useRef(onFail);
  failed.current = onFail;
  useEffect(() => {
    const timer = window.setInterval(() => {
      renewSession(sessionId).catch(() => failed.current());
    }, EDITOR_SESSION_RENEWAL_MS);
    return () => window.clearInterval(timer);
  }, [sessionId]);
}
