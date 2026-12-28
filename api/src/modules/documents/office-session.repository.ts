import type { EntityGrant } from '@ismou-workspace/app-server';
import {
  type EntityGrantTarget,
  type EntityRef,
  formatPointer,
  parsePointer,
} from '@ismou-workspace/contracts';
import { and, desc, eq, gt, isNull, lte } from 'drizzle-orm';
import type { OfficeDatabase } from '../../database/office-database';
import { officeSessions } from './office-session.entity';

export type OfficeSessionMode = 'edit' | 'view' | 'preview';

export interface OfficeSessionInput {
  entity: EntityGrantTarget;
  accountId: string | null;
  mode: OfficeSessionMode;
  fileName: string;
  fileType: string;
  documentKey: string;
  /** The core's grant on the file: an access token for the core, limited to it. */
  grant: EntityGrant;
}

export interface OfficeSession extends OfficeSessionInput {
  id: string;
  closedAt: Date | null;
  createdAt: Date;
}

type OfficeSessionRow = typeof officeSessions.$inferSelect;

function toOfficeSession(row: OfficeSessionRow): OfficeSession {
  return {
    id: row.id,
    entity: {
      type: row.entityType,
      providerId: row.providerId,
      ownerId: row.ownerId,
      id: row.entityId,
      via: parsePointer(row.via ?? undefined) ?? null,
    },
    accountId: row.accountId,
    mode: row.mode,
    fileName: row.fileName,
    fileType: row.fileType,
    documentKey: row.documentKey,
    grant: { accessToken: row.grantToken, expiresAt: row.grantExpiresAt },
    closedAt: row.closedAt,
    createdAt: row.createdAt,
  };
}

const sameEntity = ({ type, providerId, ownerId, id }: EntityRef) =>
  and(
    eq(officeSessions.entityType, type),
    eq(officeSessions.providerId, providerId),
    eq(officeSessions.ownerId, ownerId),
    eq(officeSessions.entityId, id),
  );

export function createOfficeSessionRepository(database: OfficeDatabase) {
  return {
    create(input: OfficeSessionInput, now: Date): OfficeSession {
      const row = database
        .insert(officeSessions)
        .values({
          entityType: input.entity.type,
          providerId: input.entity.providerId,
          ownerId: input.entity.ownerId,
          entityId: input.entity.id,
          via: input.entity.via ? formatPointer(input.entity.via) : null,
          accountId: input.accountId,
          mode: input.mode,
          fileName: input.fileName,
          fileType: input.fileType,
          documentKey: input.documentKey,
          grantToken: input.grant.accessToken,
          grantExpiresAt: input.grant.expiresAt,
          createdAt: now,
        })
        .returning()
        .get();
      return toOfficeSession(row);
    },

    /** A session whose grant still holds. */
    findLive(id: string, now: Date): OfficeSession | undefined {
      const row = database
        .select()
        .from(officeSessions)
        .where(and(eq(officeSessions.id, id), gt(officeSessions.grantExpiresAt, now)))
        .get();
      return row && toOfficeSession(row);
    },

    /** The key of the file's document still open at the Document Server, to join its editors. */
    findOpenDocumentKey(entity: EntityRef, now: Date): string | undefined {
      return database
        .select({ documentKey: officeSessions.documentKey })
        .from(officeSessions)
        .where(
          and(
            sameEntity(entity),
            isNull(officeSessions.closedAt),
            gt(officeSessions.grantExpiresAt, now),
            // A preview's key is its own.
            eq(officeSessions.mode, 'edit'),
          ),
        )
        .orderBy(desc(officeSessions.createdAt))
        .get()?.documentKey;
    },

    /** The latest live editing session of a document: what saves it, whoever's callback it is. */
    findLiveEditor(documentKey: string, now: Date): OfficeSession | undefined {
      const row = database
        .select()
        .from(officeSessions)
        .where(
          and(
            eq(officeSessions.documentKey, documentKey),
            eq(officeSessions.mode, 'edit'),
            gt(officeSessions.grantExpiresAt, now),
          ),
        )
        .orderBy(desc(officeSessions.createdAt))
        .get();
      return row && toOfficeSession(row);
    },

    /** The session's grant, renewed: the session lives as long as the new one. */
    updateGrant(id: string, grant: EntityGrant): void {
      database
        .update(officeSessions)
        .set({ grantToken: grant.accessToken, grantExpiresAt: grant.expiresAt })
        .where(eq(officeSessions.id, id))
        .run();
    },

    /** Nobody edits the document anymore: the next opening starts another one. */
    closeDocument(documentKey: string, now: Date): void {
      database
        .update(officeSessions)
        .set({ closedAt: now })
        .where(and(eq(officeSessions.documentKey, documentKey), isNull(officeSessions.closedAt)))
        .run();
    },

    delete(id: string): void {
      database.delete(officeSessions).where(eq(officeSessions.id, id)).run();
    },

    deleteExpired(now: Date): void {
      database.delete(officeSessions).where(lte(officeSessions.grantExpiresAt, now)).run();
    },

    deleteByAccount(accountId: string): void {
      database.delete(officeSessions).where(eq(officeSessions.accountId, accountId)).run();
    },
  };
}

export type OfficeSessionRepository = ReturnType<typeof createOfficeSessionRepository>;
