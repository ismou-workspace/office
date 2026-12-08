import type { CoreChangesClient } from '@ismou-workspace/app-server';
import {
  type DocumentServerInputSchema,
  type DocumentServerSettings,
  OFFICE_TOPICS,
} from '@ismou-workspace/office-contracts';
import { HTTPException } from 'hono/http-exception';
import type { z } from 'zod';
import type {
  DocumentServerRecord,
  DocumentServerSettingRepository,
} from './document-server-setting.repository';

/** How many last characters of the secret administrators see, to recognize it. */
const SECRET_HINT_LENGTH = 4;

/** The Document Server as Office talks to it. */
export interface DocumentServerConfig {
  /** As browsers reach it: the editor loads from there. */
  publicUrl: string;
  /** As this server reaches it (conversions, saved files). */
  internalUrl: string;
  /** The secret both share: it signs what Office sends and authenticates what it calls. */
  jwtSecret: string;
  /** Where the Document Server reaches Office. */
  callbackUrl: string;
}

/** A Document Server as the environment may set it at first (`seed`). */
export type DocumentServerSeed = Omit<DocumentServerRecord, 'updatedBy' | 'updatedAt'>;

export interface DocumentServerSettingsServiceOptions {
  settings: DocumentServerSettingRepository;
  /** Office's public URL: where the Document Server reaches it unless told otherwise. */
  officeUrl: string;
  /**
   * Reports to the core that the Document Server changed (the `document-server` topic, for every
   * account: administrators' pages show it), for live updates (fire and forget).
   */
  changes?: Pick<CoreChangesClient, 'topic'>;
}

/**
 * The Document Server Office uses, set by administrators of the platform's apps: none at first
 * (unless the environment names one), and nothing opens until one is set.
 */
export function createDocumentServerSettingsService({
  settings: repository,
  officeUrl,
  changes,
}: DocumentServerSettingsServiceOptions) {
  /** The Document Server changed: the settings pages showing it read it again. */
  const changed = () => void changes?.topic(null, OFFICE_TOPICS.documentServer);

  const toConfig = (record: DocumentServerRecord): DocumentServerConfig => ({
    publicUrl: record.url,
    internalUrl: record.internalUrl ?? record.url,
    jwtSecret: record.secret,
    callbackUrl: record.callbackUrl ?? officeUrl,
  });

  function settings(): DocumentServerSettings {
    const record = repository.find();
    return {
      configured: record !== undefined,
      url: record?.url ?? null,
      internalUrl: record?.internalUrl ?? null,
      callbackUrl: record?.callbackUrl ?? null,
      secretHint: record ? record.secret.slice(-SECRET_HINT_LENGTH) : null,
      officeUrl,
      updatedAt: record?.updatedAt.toISOString() ?? null,
    };
  }

  return {
    /** The Document Server to use now; a 503 until an administrator set one. */
    config(): DocumentServerConfig {
      const record = repository.find();
      if (!record) {
        throw new HTTPException(503, {
          message: 'Office has no document server yet: an administrator sets one in its settings.',
        });
      }
      return toConfig(record);
    },

    settings,

    /** Sets the Document Server. Without a secret, the saved one stays. */
    update(
      input: z.output<typeof DocumentServerInputSchema>,
      updatedBy: string,
    ): DocumentServerSettings {
      const secret = input.secret ?? repository.find()?.secret;
      if (!secret) {
        throw new HTTPException(400, { message: 'Give the secret the document server uses.' });
      }
      repository.replace({
        url: input.url,
        internalUrl: input.internalUrl,
        callbackUrl: input.callbackUrl,
        secret,
        updatedBy,
        updatedAt: new Date(),
      });
      changed();
      return settings();
    },

    /** Forgets the Document Server: nothing opens until another is set. */
    clear() {
      if (repository.delete()) changed();
    },

    /**
     * Sets the Document Server the environment names (`ONLYOFFICE_*`) when none is set yet: a
     * deployment configured once; administrators change it in the settings afterwards.
     */
    seed(initial: DocumentServerSeed | undefined) {
      if (!initial || repository.find()) return;
      repository.replace({ ...initial, updatedBy: 'environment', updatedAt: new Date() });
      changed();
    },
  };
}

export type DocumentServerSettingsService = ReturnType<typeof createDocumentServerSettingsService>;
