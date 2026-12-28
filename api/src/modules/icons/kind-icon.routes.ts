import { OFFICE_API_PATHS } from '@ismou-workspace/office-contracts';
import { createSvgImageRoutes } from '@ismou-workspace/server-kit';
import { isKind, kindIconSvg } from '@ismou-workspace/ui/brand/kind-icons';

/**
 * The icons of the kinds Office handles (`/icons/document.svg`), which other apps show next to
 * its actions: public, like the app's own icon, and revalidated on each use, so a release's
 * redrawn icons show at once.
 */
export function createKindIconRoutes() {
  return createSvgImageRoutes({
    path: OFFICE_API_PATHS.kindIcon,
    find: ({ file }) => {
      const kind = file?.match(/^([a-z]+)\.svg$/)?.[1];
      // Office makes no folder.
      return kind && kind !== 'folder' && isKind(kind) ? kindIconSvg(kind) : undefined;
    },
  });
}
