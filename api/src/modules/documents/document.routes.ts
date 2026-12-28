import type { RequirePermissions } from '@ismou-workspace/app-server';
import {
  type DocumentOpeningResult,
  DocumentOpeningSchema,
  OFFICE_API_PATHS,
} from '@ismou-workspace/office-contracts';
import { validate } from '@ismou-workspace/server-kit';
import { Hono } from 'hono';
import type { DocumentService } from './document.service';

/**
 * The app session of the request: editing calls the core for the account, which a native
 * client's app token can't do.
 */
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
        const result = await documentService.open(
          context.get('appSession'),
          context.req.valid('json'),
        );
        return context.json(result satisfies DocumentOpeningResult);
      },
    )
    .post(
      OFFICE_API_PATHS.sessionRenewal,
      requirePermissions('drive.item:read'),
      async (context) => {
        await documentService.renew(context.get('appSession'), context.req.param('session'));
        return context.body(null, 204);
      },
    );
}
