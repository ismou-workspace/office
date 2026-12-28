import { OFFICE_API_PATHS } from '@ismou-workspace/office-contracts';
import { Hono } from 'hono';
import { HTTPException } from 'hono/http-exception';
import { z } from 'zod';
import type { DocumentService } from './document.service';
import type { DocumentServerClient } from './document-server.client';

export interface DocumentServerRoutesOptions {
  documentService: DocumentService;
  documentServer: DocumentServerClient;
}

/**
 * What a download request's token says: the address it reads, always named (another token signed
 * with the secret, the editor's configuration's, names none and reads nothing).
 */
const DownloadClaimsSchema = z.object({ url: z.string() });

/** What a callback's token says (`api.onlyoffice.com/docs/docs-api/usage-api/callback-handler`). */
const CallbackClaimsSchema = z.object({
  key: z.string().min(1),
  status: z.number().int(),
  url: z.string().optional(),
  filetype: z.string().optional(),
});

const unsigned = () =>
  new HTTPException(401, { message: 'The document server’s signature is missing or wrong.' });

/**
 * What only the Document Server calls, authenticated by the JWT it signs with the secret it
 * shares with Office (never a cookie: these paths are exempt from CSRF protection). Whatever it
 * says, Office reads from the signed claims, never the unsigned body.
 */
export function createDocumentServerRoutes({
  documentService,
  documentServer,
}: DocumentServerRoutesOptions) {
  return new Hono()
    .get(OFFICE_API_PATHS.sessionContent, async (context) => {
      const claims = await documentServer.verifyRequest(context.req.header('authorization'));
      const parsed = DownloadClaimsSchema.safeParse(claims);
      if (!claims || !parsed.success) throw unsigned();
      // A token for another file's address is no token for this one. The address is the one
      // Office gave the Document Server, its prefix included (behind a proxy, the path this
      // server sees may lack it).
      const { url } = parsed.data;
      const session = context.req.param('session');
      if (URL.parse(url)?.href !== documentService.contentUrl(session)) {
        throw unsigned();
      }
      return documentService.content(session);
    })
    .post(OFFICE_API_PATHS.sessionCallback, async (context) => {
      const body: unknown = await context.req.json().catch(() => null);
      const bodyToken =
        body && typeof body === 'object' && 'token' in body ? body.token : undefined;
      const claims = await documentServer.verifyRequest(
        context.req.header('authorization'),
        bodyToken,
      );
      const parsed = CallbackClaimsSchema.safeParse(claims);
      if (!claims) throw unsigned();
      if (!parsed.success) {
        throw new HTTPException(400, { message: 'The callback is off contract.' });
      }
      await documentService.callback(context.req.param('session'), parsed.data);
      // The answer the Document Server expects: anything else shows an error in the editor.
      return context.json({ error: 0 });
    });
}
