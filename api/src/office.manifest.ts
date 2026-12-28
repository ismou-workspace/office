import type { AppManifestDeclaration, SupportedKind } from '@ismou-workspace/contracts';
import {
  DRIVE_ITEM_ACTIONS,
  DRIVE_ITEM_TYPE_ID,
  driveItemType,
} from '@ismou-workspace/drive-contracts';
import { kindIconPath } from '@ismou-workspace/office-contracts';
import {
  OPENED_KINDS,
  PREVIEWED_KINDS,
  SUPPORTED_KINDS,
} from './modules/documents/document-formats';
import { KIND_TEMPLATES, kindTemplatePath } from './modules/templates/kind-templates';

const hasTemplate = (kind: string): kind is keyof typeof KIND_TEMPLATES => kind in KIND_TEMPLATES;

/** Each kind Office supports: its icon, and the template new files of it start from, if any. */
const supportedKinds: SupportedKind[] = SUPPORTED_KINDS.map((kind) => ({
  kind,
  icon: kindIconPath(kind),
  ...(hasTemplate(kind) && { template: kindTemplatePath(kind) }),
}));

export const officeManifest: AppManifestDeclaration = {
  id: 'office',
  name: 'Office',
  description:
    'Open, edit and create documents, spreadsheets and presentations, wherever your files are.',
  // Signing in needs the account; files are read to show them and written to save them. Office
  // keeps none: it opens other apps' files, through the core.
  permissions: ['account:read', 'drive.item:read', 'drive.item:write'],
  types: [driveItemType],
  // Other apps send people here: Office has no page of its own to open from the app switcher.
  listed: false,
  tint: 'blue',
  settings: { scopes: ['administration'], place: 'apps' },
  kinds: { [DRIVE_ITEM_TYPE_ID]: supportedKinds },
  handles: {
    [DRIVE_ITEM_TYPE_ID]: {
      [DRIVE_ITEM_ACTIONS.open]: [...OPENED_KINDS],
      [DRIVE_ITEM_ACTIONS.preview]: [...PREVIEWED_KINDS],
    },
  },
};
