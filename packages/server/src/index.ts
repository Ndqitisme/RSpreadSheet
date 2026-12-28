/**
 * `@rspreadsheet/server` — Public API
 * Licensed under MIT OR Apache-2.0.
 */

export {
  SERVER_ENV_VARS,
  buildServerArgs,
  buildServerEnv,
  formatTimezoneOffset,
  parseTimezoneOffsetMinutes,
  validateServerOptions,
  type RSpreadsheetServerOptions,
} from './options.js';

export {
  ServerBinaryNotFoundError,
  resolveServerBinaryPath,
  type ResolveServerBinaryOptions,
} from './binary.js';

export {
  startRSpreadsheetServer,
  type RSpreadsheetServerHandle,
  type ServerHealthStatus,
  type ServerStopResult,
} from './runner.js';
