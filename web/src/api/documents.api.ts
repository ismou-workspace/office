import { type EntityTarget, entityOperationUrl, readEntity } from '@ismou-workspace/app-react';
import { fillPath, type HandleTarget } from '@ismou-workspace/contracts';
import { DRIVE_ITEM_OPERATIONS, DRIVE_ITEM_TYPE_ID } from '@ismou-workspace/drive-contracts';
import {
  type DocumentOpening,
  type DocumentOpeningResult,
  DocumentOpeningResultSchema,
  OFFICE_API_PATHS,
} from '@ismou-workspace/office-contracts';
import { fetchJson, fetchNoContent } from '@ismou-workspace/web-kit';
import { z } from 'zod';

/** Starts an editing session on a file: the editor, or why there is none. */
export function openDocument(
  opening: DocumentOpening,
  signal?: AbortSignal,
): Promise<DocumentOpeningResult> {
  return fetchJson(OFFICE_API_PATHS.documents, DocumentOpeningResultSchema, {
    method: 'POST',
    body: opening,
    signal,
  });
}

/** Keeps an open editor's session: a fresh grant, so the document can still be saved. */
export function renewSession(sessionId: string): Promise<void> {
  return fetchNoContent(fillPath(OFFICE_API_PATHS.sessionRenewal, { session: sessionId }), {
    method: 'POST',
  });
}

const target = ({ providerId, ownerId, id, via }: HandleTarget): EntityTarget => ({
  type: DRIVE_ITEM_TYPE_ID,
  providerId,
  ownerId,
  id,
  via: viaPointer(via),
});

/** The pointer of the shared item a file is reached through. */
export const viaPointer = (id: string | null | undefined) =>
  id ? { type: DRIVE_ITEM_TYPE_ID, id } : null;

/** The file's name, said while it opens. */
export async function readName(file: HandleTarget, signal?: AbortSignal): Promise<string> {
  const { entity } = await readEntity(target(file), z.object({ name: z.string() }), signal);
  return entity.data.name;
}

export const downloadUrl = (file: HandleTarget) =>
  entityOperationUrl(target(file), DRIVE_ITEM_OPERATIONS.content);
