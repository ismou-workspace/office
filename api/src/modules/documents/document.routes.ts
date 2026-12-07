import type { RequirePermissions } from '@ismou-workspace/app-server';
import {
  DocumentOpeningSchema,
  OFFICE_API_PATHS,
  type OfficeEditor,
} from '@ismou-workspace/office-contracts';
import { validate } from '@ismou-workspace/server-kit';
import { Hono } from 'hono';
import { HTTPException } from 'hono/http-exception';
import type { DocumentService } from './document.service';

/**
 * The app session of the request: editing calls the core for the account, which a native
 * client's app token can't do.
 */
function required<Session>(session: Session | undefined): Session {
  if (!session) throw new HTTPException(401, { message: 'Open documents from the web client.' });
  return session;
}

export interface DocumentRoutesOptions {
  documentService: DocumentService;
  requirePermissions: RequirePermissions;
}

/** What the web client asks: an editor on a file, and keeping its session while it is open. */
export function createDocumentRoutes({
  documentService,
  requirePermissions,
}: DocumentRoutesOptions) {
  return new Hono()
    .post(
      OFFICE_API_PATHS.documents,
      requirePermissions('drive.item:read'),
      validate('json', DocumentOpeningSchema),
      async (context) => {
        context.header('Cache-Control', 'no-store');
        const editor = await documentService.open(
          required(context.get('appSession')),
          context.req.valid('json'),
        );
        return context.json(editor satisfies OfficeEditor);
      },
    )
    .post(
      OFFICE_API_PATHS.sessionRenewal,
      requirePermissions('drive.item:read'),
      async (context) => {
        await documentService.renew(
          required(context.get('appSession')),
          context.req.param('session'),
        );
        return context.body(null, 204);
      },
    );
}
