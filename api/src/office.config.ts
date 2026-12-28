import { resolve } from 'node:path';
import { DOCUMENT_SERVER_SECRET_MIN_LENGTH } from '@ismou-workspace/office-contracts';
import {
  appUrlVariable,
  originVariable,
  parseEnvironment,
  portVariable,
  secretKeyVariable,
  webRootVariable,
} from '@ismou-workspace/server-kit';
import { z } from 'zod';
import type { DocumentServerSeed } from './modules/settings/document-server-settings.service';

/** An absolute http(s) URL, kept with its path (a server behind a prefix), without trailing slash. */
const baseUrlVariable = () =>
  z.url({ protocol: /^https?$/ }).transform((value) => {
    const url = new URL(value);
    return `${url.origin}${url.pathname.replace(/\/+$/, '')}`;
  });

/** A base URL that may be left out, or empty. */
const optionalBaseUrlVariable = () =>
  z
    .string()
    .optional()
    .transform((value) => value || undefined)
    .pipe(baseUrlVariable().optional());

// Defaults are relative to this module, which resolves identically from `src/` and bundled `dist/`.
const OfficeEnvironmentSchema = z.object({
  PORT: portVariable(4500),
  /** Public URL of the app, as enrolled by the core: an origin, maybe with a base path. */
  PUBLIC_URL: appUrlVariable(),
  /** Origin of the core this app trusts. */
  CORE_URL: originVariable(),
  /** Where this server reaches the core directly (the core runs it, on the loopback interface). */
  CORE_INTERNAL_URL: originVariable().optional(),
  /*
   * The ONLYOFFICE Document Server, set by administrators in Office's settings. When these name
   * one and none is set yet, Office starts with it (a deployment configured once).
   */
  /** The Document Server as browsers reach it: the editor loads from there. */
  ONLYOFFICE_URL: optionalBaseUrlVariable(),
  /** The Document Server as this server reaches it (conversions, saved files); `ONLYOFFICE_URL` by default. */
  ONLYOFFICE_INTERNAL_URL: optionalBaseUrlVariable(),
  /**
   * The secret Office and the Document Server share (its `JWT_SECRET`): it signs what Office
   * sends and authenticates what the Document Server calls. It never leaves the two servers.
   */
  ONLYOFFICE_JWT_SECRET: z
    .string()
    .min(DOCUMENT_SERVER_SECRET_MIN_LENGTH, 'Use a secret of 32 characters at least.')
    .optional(),
  /** Office as the Document Server reaches it (files, callbacks); `PUBLIC_URL` by default. */
  ONLYOFFICE_CALLBACK_URL: optionalBaseUrlVariable(),
  DATABASE_PATH: z.string().min(1).default('./data/office.db'),
  /** The key sealing the Document Server's secret in the database; by default, a file beside it. */
  SECRET_KEY: secretKeyVariable(),
  WEB_ROOT: webRootVariable(resolve(import.meta.dirname, '../../web/dist')),
  MIGRATIONS_FOLDER: z
    .string()
    .min(1)
    .default(resolve(import.meta.dirname, '../drizzle')),
  /** The blank files new files start from, by locale (`<locale>/document.docx`...). */
  TEMPLATES_FOLDER: z
    .string()
    .min(1)
    .default(resolve(import.meta.dirname, '../templates')),
});

export function loadOfficeConfig(environment = process.env) {
  const variables = parseEnvironment(OfficeEnvironmentSchema, environment);
  return {
    port: variables.PORT,
    publicUrl: variables.PUBLIC_URL,
    coreUrl: variables.CORE_URL,
    coreInternalUrl: variables.CORE_INTERNAL_URL,
    /** The Document Server Office starts with, when none is set yet. */
    documentServerSeed:
      variables.ONLYOFFICE_URL && variables.ONLYOFFICE_JWT_SECRET
        ? ({
            url: variables.ONLYOFFICE_URL,
            internalUrl: variables.ONLYOFFICE_INTERNAL_URL ?? null,
            callbackUrl: variables.ONLYOFFICE_CALLBACK_URL ?? null,
            secret: variables.ONLYOFFICE_JWT_SECRET,
          } satisfies DocumentServerSeed)
        : undefined,
    databasePath: variables.DATABASE_PATH,
    secretKey: variables.SECRET_KEY,
    webRoot: variables.WEB_ROOT,
    migrationsFolder: variables.MIGRATIONS_FOLDER,
    templatesFolder: variables.TEMPLATES_FOLDER,
  };
}

export type OfficeConfig = ReturnType<typeof loadOfficeConfig>;
