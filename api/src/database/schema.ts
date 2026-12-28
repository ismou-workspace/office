import { platformTables } from '@ismou-workspace/app-server';

/* Every table of Office. Import as a namespace: `import * as schema`. */

export const { appKeys, appSessions, appSignInAttempts } = platformTables;
export { officeSessions } from '../modules/documents/office-session.entity';
export { documentServerSettings } from '../modules/settings/document-server-setting.entity';
