import { type Database, openDatabase } from '@ismou-workspace/server-kit';
import type { OfficeConfig } from '../office.config';
import * as schema from './schema';

export type OfficeDatabase = Database<typeof schema>;

/** Opens Office's database and applies pending migrations. */
export function openOfficeDatabase(
  config: Pick<OfficeConfig, 'databasePath' | 'migrationsFolder'>,
) {
  return openDatabase({
    path: config.databasePath,
    schema,
    migrationsFolder: config.migrationsFolder,
  });
}
