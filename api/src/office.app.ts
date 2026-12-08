import { createPlatform, type PlatformConfig } from '@ismou-workspace/app-server';
import { DRIVE_ITEM_ACTIONS, DRIVE_ITEM_TYPE_ID } from '@ismou-workspace/drive-contracts';
import { DOCUMENT_SERVER_PATH_PREFIX } from '@ismou-workspace/office-contracts';
import {
  createApiApp,
  createSilentLogger,
  type Logger,
  type SecretBox,
} from '@ismou-workspace/server-kit';
import { appFaviconSvg } from '@ismou-workspace/ui/brand';
import type { OfficeDatabase } from './database/office-database';
import { createDocumentRoutes } from './modules/documents/document.routes';
import { createDocumentService } from './modules/documents/document.service';
import { createDocumentServerClient } from './modules/documents/document-server.client';
import { createDocumentServerRoutes } from './modules/documents/document-server.routes';
import { createOfficeSessionRepository } from './modules/documents/office-session.repository';
import { createKindIconRoutes } from './modules/icons/kind-icon.routes';
import { createDocumentServerSettingRepository } from './modules/settings/document-server-setting.repository';
import { createDocumentServerSettingsRoutes } from './modules/settings/document-server-settings.routes';
import { createDocumentServerSettingsService } from './modules/settings/document-server-settings.service';
import { createKindTemplateRoutes } from './modules/templates/kind-template.routes';
import { createKindTemplates } from './modules/templates/kind-templates';
import type { OfficeConfig } from './office.config';
import { officeManifest } from './office.manifest';

export interface OfficeAppOptions {
  database: OfficeDatabase;
  config: OfficeConfig;
  /** Seals the Document Server's secret in the database, under Office's key (`loadSecretKey`). */
  secrets: SecretBox;
  /** Logs every request and platform failures. Without one (tests), nothing is logged. */
  logger?: Logger;
  /** Outbound HTTP to the core (tests). Defaults to the global `fetch`. */
  fetch?: typeof globalThis.fetch;
  /** Outbound HTTP to the Document Server (tests). Defaults to the global `fetch`. */
  documentServerFetch?: typeof globalThis.fetch;
}

/** What `@ismou-workspace/app-server` needs to know about Office. */
export function officePlatformConfig(
  config: OfficeConfig,
  fetch?: typeof globalThis.fetch,
): PlatformConfig {
  return {
    appUrl: config.publicUrl,
    coreUrl: config.coreUrl,
    coreInternalUrl: config.coreInternalUrl,
    manifest: officeManifest,
    icon: appFaviconSvg('office'),
    fetch,
  };
}

/**
 * Composition root of Office: an editor other apps send people to. It keeps no file: it opens
 * them through the core, and lets an ONLYOFFICE Document Server edit them, read and saved with
 * a grant the core issued for each. The secret it shares with that server never leaves the two.
 */
export function createOfficeApp({
  database,
  config,
  secrets,
  logger,
  fetch,
  documentServerFetch,
}: OfficeAppOptions) {
  // The platform takes the handlers, while the services take the platform's core client and
  // changes: the handlers reach the document service once calls come in.
  const platform = createPlatform({
    database,
    config: officePlatformConfig(config, fetch),
    logger,
    onAccountDeleted: (accountId) => documentService.forget(accountId),
    handlers: {
      [DRIVE_ITEM_TYPE_ID]: {
        [DRIVE_ITEM_ACTIONS.preview]: (call) => documentService.preview(call),
      },
    },
  });
  const settings = createDocumentServerSettingRepository(database, secrets);
  settings.sealCleartext();
  const settingsService = createDocumentServerSettingsService({
    settings,
    officeUrl: config.publicUrl,
    changes: platform.changes,
  });
  settingsService.seed(config.documentServerSeed);
  const documentServer = createDocumentServerClient({
    config: settingsService.config,
    fetch: documentServerFetch,
  });
  const documentService = createDocumentService({
    sessions: createOfficeSessionRepository(database),
    core: platform.core,
    entityGrants: platform.entityGrants,
    documentServer,
    documentServerConfig: settingsService.config,
    officeUrl: config.publicUrl,
    coreUrl: config.coreUrl,
    logger: logger ?? createSilentLogger(),
  });

  return createApiApp({
    publicUrl: config.publicUrl,
    routes: [
      platform.routes,
      createKindIconRoutes(),
      createKindTemplateRoutes({
        kindTemplates: createKindTemplates({ templatesFolder: config.templatesFolder }),
      }),
      createDocumentRoutes({ documentService, requirePermissions: platform.requirePermissions }),
      createDocumentServerRoutes({ documentService, documentServer }),
      createDocumentServerSettingsRoutes({
        settingsService,
        requireAdministrator: platform.requireAdministrator,
      }),
    ],
    // Other apps show the kinds' icons next to Office's actions, the editor as its logo.
    crossOriginResources: ['/icons/'],
    csrfExemptPrefixes: [DOCUMENT_SERVER_PATH_PREFIX],
    webClient: config.webRoot
      ? {
          root: config.webRoot,
          serverPrefixes: ['/api/', '/.well-known/', '/icons/', '/templates/'],
        }
      : undefined,
    logger,
  });
}
