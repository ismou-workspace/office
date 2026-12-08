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
    /** The Document Server; none when it isn't set, or when Office's key can't open its secret. */
    find(): DocumentServerRecord | undefined {
      const found = row();
      const secret = found && secrets.open(found.secret);
      return found && secret !== undefined
        ? {
            url: found.url,
            internalUrl: found.internalUrl,
            callbackUrl: found.callbackUrl,
            secret,
            updatedBy: found.updatedBy,
            updatedAt: found.updatedAt,
          }
        : undefined;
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

    /** Seals the secret earlier versions kept in the clear: once, at the start. */
    sealCleartext(): void {
      const found = row();
      if (!found || secrets.isSealed(found.secret)) return;
      database
        .update(documentServerSettings)
        .set({ secret: secrets.seal(found.secret) })
        .where(eq(documentServerSettings.id, DOCUMENT_SERVER_ROW))
        .run();
    },
  };
}

export type DocumentServerSettingRepository = ReturnType<
  typeof createDocumentServerSettingRepository
>;
