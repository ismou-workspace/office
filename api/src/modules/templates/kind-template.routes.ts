import { OFFICE_API_PATHS } from '@ismou-workspace/office-contracts';
import { Hono } from 'hono';
import { HTTPException } from 'hono/http-exception';
import { type KindTemplates, templateLocale, templateNamed } from './kind-templates';

/** The templates change only with a release: they may be kept a day. */
const TEMPLATE_CACHE_CONTROL = 'public, max-age=86400';

export interface KindTemplateRoutesOptions {
  kindTemplates: KindTemplates;
}

/**
 * The blank files new files of a kind start from (`/templates/document.docx?locale=fr`), as the
 * manifest declares them: public, like the kinds' icons. The core fetches them for the apps
 * creating files.
 */
export function createKindTemplateRoutes({ kindTemplates }: KindTemplateRoutesOptions) {
  return new Hono().get(OFFICE_API_PATHS.kindTemplate, async (context) => {
    const template = templateNamed(context.req.param('file'));
    if (!template) throw new HTTPException(404, { message: 'Not found.' });
    const bytes = await kindTemplates.read(
      template.file,
      templateLocale(context.req.query('locale')),
    );
    return context.body(bytes, 200, {
      'content-type': template.contentType,
      'cache-control': TEMPLATE_CACHE_CONTROL,
    });
  });
}
