import {
  ApiErrorBodySchema,
  CORE_API_PATHS,
  ENTITY_PARAMS,
  type EntityGrantTarget,
  type EntityResult,
  entityResultSchema,
  fillPath,
  formatPointer,
} from '@ismou-workspace/contracts';
import {
  DRIVE_FILE_PART,
  DRIVE_ITEM_OPERATIONS,
  type DriveItem,
  DriveItemSchema,
} from '@ismou-workspace/drive-contracts';
import { HTTPException } from 'hono/http-exception';
import type { ContentfulStatusCode } from 'hono/utils/http-status';

/*
 * Files, as Office reaches them: through the core, like any app's entities, never knowing which
 * app provides them. With the account's token (opening) or a grant the core issued
 * for one file (the Document Server reading and saving it).
 */

/** One call to the core's API, authenticated one way or the other. */
export type CoreCall = (path: string, init?: RequestInit) => Promise<Response>;

/** The refusals of the core (or of the provider, relayed) that say something about the request. */
const RELAYED_STATUSES = new Set([400, 403, 404, 409, 410, 413, 415, 422]);

/** The core's answer as an error: its own refusals as they are, anything else a 502. */
async function refusal(response: Response): Promise<HTTPException> {
  const body = ApiErrorBodySchema.safeParse(await response.json().catch(() => null));
  if (RELAYED_STATUSES.has(response.status)) {
    return new HTTPException(response.status as ContentfulStatusCode, {
      message: body.success ? body.data.error.message : 'The file can’t be reached.',
    });
  }
  return new HTTPException(502, { message: 'The file’s app didn’t answer as expected.' });
}

function withQuery(path: string, params: Record<string, string | undefined>): string {
  const query = new URLSearchParams(
    Object.entries(params).filter((entry): entry is [string, string] => entry[1] !== undefined),
  ).toString();
  return query ? `${path}?${query}` : path;
}

const viaParam = ({ via }: Pick<EntityGrantTarget, 'via'>) => ({
  [ENTITY_PARAMS.via]: via ? formatPointer(via) : undefined,
});

const entityPath = ({ type, providerId, ownerId, id }: EntityGrantTarget) =>
  fillPath(CORE_API_PATHS.entity, { type, providerId, ownerId, entityId: id });

const operationPath = (target: EntityGrantTarget, operation: string) =>
  withQuery(
    fillPath(CORE_API_PATHS.entityOperation, {
      type: target.type,
      providerId: target.providerId,
      ownerId: target.ownerId,
      entityId: target.id,
      operation,
    }),
    viaParam(target),
  );

const FileResultSchema = entityResultSchema(DriveItemSchema);

async function fileResult(response: Response): Promise<EntityResult<DriveItem>> {
  const parsed = FileResultSchema.safeParse(await response.json().catch(() => null));
  if (!parsed.success) {
    throw new HTTPException(502, { message: 'The file’s app answered off contract.' });
  }
  return parsed.data;
}

/** A file to upload: its name, bytes and content type. */
export interface FileUpload {
  name: string;
  bytes: ArrayBuffer | Uint8Array<ArrayBuffer>;
  contentType: string;
}

function fileForm({ name, bytes, contentType }: FileUpload): FormData {
  const form = new FormData();
  form.set(DRIVE_FILE_PART, new File([bytes], name, { type: contentType }));
  return form;
}

/** Reads a file (or a folder): its envelope, its provider, what the caller holds on it. */
export async function readFile(
  call: CoreCall,
  target: EntityGrantTarget,
): Promise<EntityResult<DriveItem>> {
  const response = await call(withQuery(entityPath(target), viaParam(target)));
  if (!response.ok) throw await refusal(response);
  return fileResult(response);
}

/** The file's bytes, as its provider answers them (streamed). */
export async function fileContent(call: CoreCall, target: EntityGrantTarget): Promise<Response> {
  const response = await call(operationPath(target, DRIVE_ITEM_OPERATIONS.content), {
    headers: { accept: '*/*' },
  });
  if (!response.ok) throw await refusal(response);
  return response;
}

/** Saves a new version of the file: its new bytes, under its name. */
export async function replaceFileContent(
  call: CoreCall,
  target: EntityGrantTarget,
  file: FileUpload,
): Promise<void> {
  const response = await call(operationPath(target, DRIVE_ITEM_OPERATIONS.replaceContent), {
    method: 'PUT',
    body: fileForm(file),
  });
  if (!response.ok) throw await refusal(response);
}
