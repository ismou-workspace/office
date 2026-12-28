import { randomUUID } from 'node:crypto';
import { index, integer, sqliteTable, text } from 'drizzle-orm/sqlite-core';

/**
 * A file the Document Server works on for Office: someone editing or viewing it, or a preview
 * being drawn. The Document Server reaches the file and saves it through its session, with a
 * grant the core issued for that one file: it outlives its account's sign-out (an editor saves
 * after its last editor left), never the grant's expiry.
 */
export const officeSessions = sqliteTable(
  'office_sessions',
  {
    id: text()
      .primaryKey()
      .$defaultFn(() => randomUUID()),
    entityType: text().notNull(),
    providerId: text().notNull(),
    ownerId: text().notNull(),
    entityId: text().notNull(),
    /** `<type>:<id>` of the share the file is reached through, or `null`. */
    via: text(),
    /** The account editing or viewing; `null` for a preview, asked by an app. */
    accountId: text(),
    /** `edit`, `view` or `preview`. */
    mode: text({ enum: ['edit', 'view', 'preview'] }).notNull(),
    /** The file's name, as saved back. */
    fileName: text().notNull(),
    /** The extension the Document Server knows the file by. */
    fileType: text().notNull(),
    /** The Document Server's key: shared by everyone editing the same version together. */
    documentKey: text().notNull(),
    /** The core's grant, limited to this file. */
    grantToken: text().notNull(),
    grantExpiresAt: integer({ mode: 'timestamp_ms' }).notNull(),
    /** When the Document Server said nobody edits the document anymore. */
    closedAt: integer({ mode: 'timestamp_ms' }),
    createdAt: integer({ mode: 'timestamp_ms' }).notNull(),
  },
  (table) => [
    index('office_sessions_entity_idx').on(
      table.entityType,
      table.providerId,
      table.ownerId,
      table.entityId,
    ),
    index('office_sessions_document_key_idx').on(table.documentKey),
  ],
);
