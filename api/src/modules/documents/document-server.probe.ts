import { SignJWT } from 'jose';
import { z } from 'zod';

/*
 * Whether a Document Server answers, and takes a secret: asked before anything is saved and
 * before a document opens (api.onlyoffice.com/docs/docs-api/additional-api/command-service).
 */

/** A server that answers does it within this delay. */
const ANSWER_TIMEOUT_MS = 5_000;

/** The command service's error for a token it can't verify. */
const INVALID_TOKEN = 6;

const VersionSchema = z.object({ error: z.number(), version: z.string().optional() });

export type DocumentServerProbe =
  | { version: string }
  /** What is wrong: the address (nothing, or no Document Server there) or the secret. */
  | { wrong: 'url' | 'secret' };

const send = (fetch: typeof globalThis.fetch, url: string, init: RequestInit = {}) =>
  fetch(url, { ...init, redirect: 'error', signal: AbortSignal.timeout(ANSWER_TIMEOUT_MS) });

/** Whether the server at `baseUrl` says it is well (`/healthcheck` answers `true`). */
export async function isAnswering(fetch: typeof globalThis.fetch, baseUrl: string) {
  try {
    const response = await send(fetch, `${baseUrl}/healthcheck`);
    return response.ok && (await response.text()).trim() === 'true';
  } catch {
    return false;
  }
}

/** The server's version, asked with a command signed with `secret`. */
export async function probeDocumentServer(
  fetch: typeof globalThis.fetch,
  baseUrl: string,
  secret: string,
): Promise<DocumentServerProbe> {
  if (!(await isAnswering(fetch, baseUrl))) return { wrong: 'url' };
  const sign = (payload: Record<string, unknown>) =>
    new SignJWT(payload)
      .setProtectedHeader({ alg: 'HS256', typ: 'JWT' })
      .sign(new TextEncoder().encode(secret));
  const command = { c: 'version' };
  try {
    const response = await send(fetch, `${baseUrl}/command`, {
      method: 'POST',
      headers: {
        'content-type': 'application/json',
        authorization: `Bearer ${await sign({ payload: command })}`,
      },
      body: JSON.stringify({ ...command, token: await sign(command) }),
    });
    if (response.status === 401 || response.status === 403) return { wrong: 'secret' };
    const answer = VersionSchema.safeParse(await response.json());
    if (answer.data?.error === INVALID_TOKEN) return { wrong: 'secret' };
    const version = answer.data?.error === 0 ? answer.data.version : undefined;
    return version ? { version } : { wrong: 'url' };
  } catch {
    return { wrong: 'url' };
  }
}
