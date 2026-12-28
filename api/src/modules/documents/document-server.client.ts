import { HTTPException } from 'hono/http-exception';
import { errors, type JWTPayload, jwtVerify, SignJWT } from 'jose';
import { z } from 'zod';
import type { DocumentServerConfig } from '../settings/document-server-settings.service';
import { isAnswering } from './document-server.probe';

/*
 * The ONLYOFFICE Document Server, as Office talks to it: JWTs signed with the secret both share
 * (HS256), both ways (api.onlyoffice.com/docs/docs-api/additional-api/signature), its
 * Conversion API, and the files it makes.
 */

const ALGORITHM = 'HS256';

/** A conversion answers within this delay (the server converts while the request waits). */
const CONVERSION_TIMEOUT_MS = 60_000;
/** A file the Document Server made downloads within this delay. */
const DOWNLOAD_TIMEOUT_MS = 30_000;

/** How long the server's answer about its health is believed. */
const HEALTH_TTL_MS = 10_000;

/** The pictures previews draw, in pixels: the first page, whole, within this square. */
const THUMBNAIL_SIZE = 512;

export interface DocumentServerClientOptions {
  /** The Document Server in use, read at each call (administrators change it). */
  config: () => DocumentServerConfig;
  /** Outbound HTTP to the Document Server (tests). Defaults to the global `fetch`. */
  fetch?: typeof globalThis.fetch;
}

/** What a conversion answers (`Accept: application/json`). */
const ConversionResultSchema = z.object({
  endConvert: z.boolean().optional(),
  fileUrl: z.string().optional(),
  fileType: z.string().optional(),
  percent: z.number().optional(),
  error: z.number().optional(),
});

export interface ThumbnailRequest {
  /** The conversion's key: the Document Server caches its result under it. */
  key: string;
  fileType: string;
  title: string;
  /** Where the Document Server reads the file. */
  url: string;
}

const unreachable = () =>
  new HTTPException(502, { message: 'The document server can’t be reached.' });
const tooSlow = () =>
  new HTTPException(502, { message: 'The document server didn’t answer in time.' });

const isTimeout = (error: unknown) =>
  error instanceof DOMException && (error.name === 'TimeoutError' || error.name === 'AbortError');

export function createDocumentServerClient({
  config,
  fetch = globalThis.fetch,
}: DocumentServerClientOptions) {
  const secret = () => new TextEncoder().encode(config().jwtSecret);

  const sign = (payload: JWTPayload) =>
    new SignJWT(payload).setProtectedHeader({ alg: ALGORITHM, typ: 'JWT' }).sign(secret());

  async function verify(token: string): Promise<JWTPayload | undefined> {
    try {
      return (await jwtVerify(token, secret(), { algorithms: [ALGORITHM] })).payload;
    } catch (error) {
      if (error instanceof errors.JOSEError) return undefined;
      throw error;
    }
  }

  /** A URL of the Document Server as browsers reach it, rewritten to how this server does. */
  function internalUrl(url: string): string {
    const { publicUrl, internalUrl: internal } = config();
    return url.startsWith(`${publicUrl}/`) ? `${internal}${url.slice(publicUrl.length)}` : url;
  }

  async function send(url: string, init: RequestInit, timeoutMs: number): Promise<Response> {
    try {
      return await fetch(url, {
        ...init,
        redirect: 'error',
        signal: AbortSignal.timeout(timeoutMs),
      });
    } catch (error) {
      throw isTimeout(error) ? tooSlow() : unreachable();
    }
  }

  /** A file the Document Server made: a saved document, a converted picture. */
  async function download(url: string): Promise<ArrayBuffer> {
    const response = await send(internalUrl(url), {}, DOWNLOAD_TIMEOUT_MS);
    if (!response.ok) {
      throw new HTTPException(502, {
        message: `The document server’s file can’t be read (${response.status}).`,
      });
    }
    try {
      return await response.arrayBuffer();
    } catch (error) {
      throw isTimeout(error) ? tooSlow() : unreachable();
    }
  }

  let health: { url: string; until: number; answering: Promise<boolean> } | undefined;

  return {
    /** Whether the server says it is well, asked at most every ten seconds. */
    isResponding(): Promise<boolean> {
      const url = config().internalUrl;
      if (health?.url !== url || health.until <= Date.now()) {
        const answering = isAnswering(fetch, url);
        health = { url, until: Date.now() + HEALTH_TTL_MS, answering };
      }
      return health.answering;
    },

    /** The editor's configuration, with its `token`: the Document Server refuses it unsigned. */
    async signConfig<Config extends Record<string, unknown>>(
      editorConfig: Config,
    ): Promise<Config & { token: string }> {
      return { ...editorConfig, token: await sign(editorConfig) };
    },

    /**
     * The claims of a request the Document Server signed: the token of its `Authorization`
     * header (claims wrapped in `payload`), else the `token` of its body (claims at the top).
     * `undefined` when neither holds a valid one.
     */
    async verifyRequest(
      authorization: string | undefined,
      bodyToken?: unknown,
    ): Promise<Record<string, unknown> | undefined> {
      const bearer = authorization?.match(/^Bearer\s+(\S+)$/i)?.[1];
      if (bearer) {
        const claims = await verify(bearer);
        if (claims) {
          const wrapped = claims.payload;
          return wrapped && typeof wrapped === 'object'
            ? (wrapped as Record<string, unknown>)
            : claims;
        }
      }
      if (typeof bodyToken === 'string') return verify(bodyToken);
      return undefined;
    },

    /** A PNG of the file's first page, from the Conversion API. */
    async thumbnail({ key, fileType, title, url }: ThumbnailRequest): Promise<ArrayBuffer> {
      const request = {
        async: false,
        filetype: fileType,
        key,
        outputtype: 'png',
        title,
        url,
        thumbnail: { aspect: 1, first: true, width: THUMBNAIL_SIZE, height: THUMBNAIL_SIZE },
      };
      const token = await sign(request);
      // Signed in the body (what the Document Server recommends) and in the header (what it
      // reads unless told otherwise).
      const response = await send(
        `${config().internalUrl}/converter`,
        {
          method: 'POST',
          headers: {
            accept: 'application/json',
            'content-type': 'application/json',
            authorization: `Bearer ${await sign({ payload: request })}`,
          },
          body: JSON.stringify({ ...request, token }),
        },
        CONVERSION_TIMEOUT_MS,
      );
      if (!response.ok) {
        throw new HTTPException(502, {
          message: `The document server refused the conversion (${response.status}).`,
        });
      }
      const result = ConversionResultSchema.safeParse(await response.json().catch(() => null));
      if (!result.success) {
        throw new HTTPException(502, { message: 'The document server answered off contract.' });
      }
      const { error, endConvert, fileUrl } = result.data;
      if (error !== undefined && error !== 0) {
        throw new HTTPException(502, {
          message: `The document server couldn’t draw this file (error ${error}).`,
        });
      }
      if (!endConvert || !fileUrl) throw tooSlow();
      return download(fileUrl);
    },

    download,
  };
}

export type DocumentServerClient = ReturnType<typeof createDocumentServerClient>;
