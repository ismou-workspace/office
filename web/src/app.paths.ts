import { APP_PROTOCOL_PATHS, fillPath } from '@ismou-workspace/contracts';
import { DRIVE_ITEM_ACTIONS, DRIVE_ITEM_TYPE_ID } from '@ismou-workspace/drive-contracts';

const handlePath = (action: string) =>
  fillPath(APP_PROTOCOL_PATHS.handle, { type: DRIVE_ITEM_TYPE_ID, action });

/** Pages of Office's web client: other apps send people to its handle pages. */
export const OFFICE_WEB_PATHS = {
  /** What Office is, for someone landing here on their own. */
  home: '/',
  /** A file, in the editor (`HandleTarget` in the query). */
  open: handlePath(DRIVE_ITEM_ACTIONS.open),
} as const;
