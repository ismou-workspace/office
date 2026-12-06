import { integer, sqliteTable, text } from 'drizzle-orm/sqlite-core';

/**
 * The Document Server Office uses, as an administrator set it: one row at most. The secret it
 * shares with Office never leaves the server (administrators see its last characters only).
 */
export const documentServerSettings = sqliteTable('document_server_settings', {
  /** Always `DOCUMENT_SERVER_ROW`: there is one Document Server. */
  id: text().primaryKey(),
  url: text().notNull(),
  internalUrl: text(),
  callbackUrl: text(),
  /** Sealed (`SecretBox`): never in the clear. */
  secret: text().notNull(),
  /** The administrator who set it last (the core's account id), or `environment`. */
  updatedBy: text().notNull(),
  updatedAt: integer({ mode: 'timestamp_ms' }).notNull(),
});
