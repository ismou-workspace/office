import {
  createLogger,
  createSecretBox,
  loadSecretKey,
  startHttpServer,
} from '@ismou-workspace/server-kit';
import { openOfficeDatabase } from './database/office-database';
import { createOfficeApp } from './office.app';
import { loadOfficeConfig } from './office.config';

const logger = createLogger({ name: 'office-api' });
const config = loadOfficeConfig();
const { database, close } = openOfficeDatabase(config);
const secrets = createSecretBox(
  loadSecretKey({ databasePath: config.databasePath, key: config.secretKey }),
);
const app = createOfficeApp({ database, config, secrets, logger });
startHttpServer({ app, port: config.port, name: 'office-api', logger, onShutdown: close });
