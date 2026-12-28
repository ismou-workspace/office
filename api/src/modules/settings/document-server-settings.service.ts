import { HTTPException } from 'hono/http-exception';
import type {
  DocumentServerRecord,
  DocumentServerSettingRepository,
} from './document-server-setting.repository';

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
}

/**
 * The Document Server Office uses, set by administrators of the platform's apps: none at first
 * (unless the environment names one), and nothing opens until one is set.
 */
export function createDocumentServerSettingsService({
  settings: repository,
  officeUrl,
}: DocumentServerSettingsServiceOptions) {
  const toConfig = (record: DocumentServerRecord): DocumentServerConfig => ({
    publicUrl: record.url,
    internalUrl: record.internalUrl ?? record.url,
    jwtSecret: record.secret,
    callbackUrl: record.callbackUrl ?? officeUrl,
  });

  /** The Document Server to use now; none until one is set with a secret Office can open. */
  function usable(): DocumentServerConfig | undefined {
    const record = repository.find();
    return record?.secret === undefined
      ? undefined
      : toConfig({ ...record, secret: record.secret });
  }

  function save(server: DocumentServerSeed, updatedBy: string) {
    repository.replace({ ...server, updatedBy, updatedAt: new Date() });
  }

  return {
    usable,

    /** As `usable`, with a 503 when there is none. */
    config(): DocumentServerConfig {
      const config = usable();
      if (!config) {
        throw new HTTPException(503, {
          message: 'Office has no document server yet: an administrator sets one in its settings.',
        });
      }
      return config;
    },

    /** As set, for the settings page. */
    stored: () => repository.find(),

    save,

    /** Forgets the Document Server: nothing opens until another is set. */
    clear: () => repository.delete(),

    /**
     * Sets the Document Server the environment names (`ONLYOFFICE_*`) when none is set yet: a
     * deployment configured once; administrators change it in the settings afterwards.
     */
    seed(initial: DocumentServerSeed | undefined) {
      if (initial && !usable()) save(initial, 'environment');
    },
  };
}

export type DocumentServerSettingsService = ReturnType<typeof createDocumentServerSettingsService>;
