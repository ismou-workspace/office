import type { SecretBox } from '@ismou-workspace/server-kit';
import { eq } from 'drizzle-orm';
import type { OfficeDatabase } from '../../database/office-database';
import { documentServerSettings } from './document-server-setting.entity';

const DOCUMENT_SERVER_ROW = 'document-server';

/** The Document Server Office uses, as stored. */
export interface DocumentServerRecord {
  url: string;
  internalUrl: string | null;
  callbackUrl: string | null;
  secret: string;
  updatedBy: string;
  updatedAt: Date;
}

export type StoredDocumentServer = Omit<DocumentServerRecord, 'secret'> & {
  secret: string | undefined;
};

/** The Document Server: its secret sealed in the database, opened as it is read. */
export function createDocumentServerSettingRepository(
  database: OfficeDatabase,
  secrets: SecretBox,
) {
  const row = () =>
    database
      .select()
      .from(documentServerSettings)
      .where(eq(documentServerSettings.id, DOCUMENT_SERVER_ROW))
      .get();

  return {
    /** The Document Server; its secret `undefined` when Office's key can't open it. */
    find(): StoredDocumentServer | undefined {
      const found = row();
      return (
        found && {
          url: found.url,
          internalUrl: found.internalUrl,
          callbackUrl: found.callbackUrl,
          secret: secrets.open(found.secret),
          updatedBy: found.updatedBy,
          updatedAt: found.updatedAt,
        }
      );
    },

    replace(record: DocumentServerRecord): void {
      const values = { ...record, secret: secrets.seal(record.secret) };
      database
        .insert(documentServerSettings)
        .values({ id: DOCUMENT_SERVER_ROW, ...values })
        .onConflictDoUpdate({ target: documentServerSettings.id, set: values })
        .run();
    },

    /** Forgets the Document Server; whether there was one. */
    delete(): boolean {
      const { changes } = database
        .delete(documentServerSettings)
        .where(eq(documentServerSettings.id, DOCUMENT_SERVER_ROW))
        .run();
      return changes > 0;
    },
  };
}

export type DocumentServerSettingRepository = ReturnType<
  typeof createDocumentServerSettingRepository
>;
