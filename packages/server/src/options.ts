/**
 * Typed configuration, validation, CLI argument mapping, and secure environment
 * variable mapping for `rspreadsheet-server`.
 *
 * Mirrors `crates/rspreadsheet-server/src/main.rs` 100%, while guaranteeing that
 * authentication secrets (`pin`, `token`, `readOnlyToken`, `hmacSecret`) are
 * ALWAYS delivered via `RSPREADSHEET_*` environment variables and NEVER emitted
 * into command-line `argv` (preventing exposure in `ps` / `Get-Process`).
 */

export interface RSpreadsheetServerOptions {
  /** Bind IP address (`--bind`, default in binary: `0.0.0.0`). */
  readonly bind?: string;
  /** TCP port (`--port`, `0` = OS ephemeral port, default in binary: `8787`). */
  readonly port?: number;
  /** Fixed room identifier (`--room`, `[a-zA-Z0-9_-]{1,64}`). */
  readonly room?: string;
  /** Durable WAL & workbook directory (`--data-dir`). */
  readonly dataDir?: string;
  /** Specific `.xlsx` file to share with atomic backup saves (`--xlsx`). */
  readonly xlsx?: string;
  /** 6-digit read-write room PIN (`RSPREADSHEET_PIN` env only, never in argv). */
  readonly pin?: string;
  /** Read-write Bearer access token (`RSPREADSHEET_TOKEN` env only, never in argv). */
  readonly token?: string;
  /** Read-only viewer Bearer token (`RSPREADSHEET_READ_ONLY_TOKEN` env only, never in argv). */
  readonly readOnlyToken?: string;
  /** HMAC-SHA256 secret for `rsws1.*` tokens (`RSPREADSHEET_HMAC_SECRET` env only, never in argv). */
  readonly hmacSecret?: string;
  /** Static web UI directory (`--static-dir`). */
  readonly staticDir?: string;
  /** Periodic atomic `.xlsx` save interval in seconds (`--save-interval-secs`, `0` = on exit). */
  readonly saveIntervalSecs?: number;
  /** Explicit path to the `rspreadsheet-server` executable (overrides auto-resolution). */
  readonly binaryPath?: string;
  /** Working directory for the spawned server process. */
  readonly cwd?: string;
  /** Additional environment variables merged into the spawned server process. */
  readonly env?: Readonly<Record<string, string | undefined>>;
  /** Startup readiness timeout in milliseconds waiting for `GET /health` (default: `15000`). */
  readonly startupTimeoutMs?: number;
  /** Polling interval in milliseconds while probing `GET /health` (default: `50`). */
  readonly healthPollIntervalMs?: number;
  /** Optional callback receiving each line written to server stdout. */
  readonly onStdout?: (line: string) => void;
  /** Optional callback receiving each line written to server stderr. */
  readonly onStderr?: (line: string) => void;
}

/**
 * Environment variable names accepted by `crates/rspreadsheet-server/src/main.rs`
 * plus the binary override variable `RSPREADSHEET_SERVER_BIN`.
 */
export const SERVER_ENV_VARS = {
  BINARY: 'RSPREADSHEET_SERVER_BIN',
  BIND: 'RSPREADSHEET_BIND',
  PORT: 'RSPREADSHEET_PORT',
  ROOM: 'RSPREADSHEET_ROOM',
  DATA_DIR: 'RSPREADSHEET_DATA_DIR',
  XLSX: 'RSPREADSHEET_XLSX',
  PIN: 'RSPREADSHEET_PIN',
  TOKEN: 'RSPREADSHEET_TOKEN',
  READ_ONLY_TOKEN: 'RSPREADSHEET_READ_ONLY_TOKEN',
  HMAC_SECRET: 'RSPREADSHEET_HMAC_SECRET',
  STATIC_DIR: 'RSPREADSHEET_STATIC_DIR',
  SAVE_INTERVAL_SECS: 'RSPREADSHEET_SAVE_INTERVAL_SECS',
} as const;

const ROOM_ID_PATTERN = /^[a-zA-Z0-9_-]{1,64}$/;
const SIX_DIGIT_PIN_PATTERN = /^[0-9]{6}$/;
const WINDOWS_RESERVED_DEVICES = new Set([
  'CON',
  'PRN',
  'AUX',
  'NUL',
  'COM1',
  'COM2',
  'COM3',
  'COM4',
  'COM5',
  'COM6',
  'COM7',
  'COM8',
  'COM9',
  'LPT1',
  'LPT2',
  'LPT3',
  'LPT4',
  'LPT5',
  'LPT6',
  'LPT7',
  'LPT8',
  'LPT9',
]);

function isValidIpv4(ip: string): boolean {
  const parts = ip.split('.');
  if (parts.length !== 4) {
    return false;
  }
  for (const part of parts) {
    if (!/^(?:0|[1-9][0-9]{0,2})$/.test(part)) {
      return false;
    }
    const num = Number(part);
    if (num < 0 || num > 255) {
      return false;
    }
  }
  return true;
}

function isValidIpv6(ip: string): boolean {
  if (!ip.includes(':') || /[^0-9a-fA-F:.]/.test(ip)) {
    return false;
  }
  const doubleColonParts = ip.split('::');
  if (doubleColonParts.length > 2) {
    return false;
  }
  const left = doubleColonParts[0] ? doubleColonParts[0].split(':') : [];
  const right = doubleColonParts[1] ? doubleColonParts[1].split(':') : [];
  const hasCompression = doubleColonParts.length === 2;

  const checkGroup = (group: string, isLast: boolean): number => {
    if (isLast && group.includes('.')) {
      return isValidIpv4(group) ? 2 : -1;
    }
    return /^[0-9a-fA-F]{1,4}$/.test(group) ? 1 : -1;
  };

  let totalWords = 0;
  for (let i = 0; i < left.length; i += 1) {
    const g = left[i];
    if (g === undefined) return false;
    const words = checkGroup(g, !hasCompression && i === left.length - 1);
    if (words < 0) return false;
    totalWords += words;
  }
  for (let i = 0; i < right.length; i += 1) {
    const g = right[i];
    if (g === undefined) return false;
    const words = checkGroup(g, i === right.length - 1);
    if (words < 0) return false;
    totalWords += words;
  }
  return hasCompression ? totalWords < 8 : totalWords === 8;
}

function assertNonEmptyPath(value: string, fieldName: string): string {
  const trimmed = value.trim();
  if (trimmed.length === 0) {
    throw new RangeError(`Invalid ${fieldName}: path cannot be empty or whitespace.`);
  }
  if (trimmed.includes('\0')) {
    throw new RangeError(`Invalid ${fieldName}: path cannot contain NUL bytes.`);
  }
  return trimmed;
}

function assertValidSecret(value: string, fieldName: string, allowSpaces: boolean): string {
  if (value.includes('\0') || value.includes('\r') || value.includes('\n')) {
    throw new RangeError(`Invalid ${fieldName}: cannot contain NUL or newline characters.`);
  }
  const trimmed = allowSpaces ? value : value.trim();
  if (trimmed.length === 0) {
    throw new RangeError(`Invalid ${fieldName}: secret value cannot be empty or whitespace.`);
  }
  return trimmed;
}

/**
 * Validates all fields of {@link RSpreadsheetServerOptions} against the exact constraints
 * enforced by `crates/rspreadsheet-server`.
 */
export function validateServerOptions(options: RSpreadsheetServerOptions): void {
  if (options.bind !== undefined) {
    const trimmed = options.bind.trim();
    if (trimmed.length === 0 || (!isValidIpv4(trimmed) && !isValidIpv6(trimmed))) {
      throw new RangeError(
        `Invalid bind IP address ${JSON.stringify(options.bind)}: expected an IPv4 or IPv6 address (e.g. "0.0.0.0", "127.0.0.1", "::1").`,
      );
    }
  }

  if (options.port !== undefined) {
    if (
      typeof options.port !== 'number' ||
      !Number.isInteger(options.port) ||
      options.port < 0 ||
      options.port > 65535
    ) {
      throw new RangeError(
        `Invalid port ${String(options.port)}: expected an integer in range 0..65535.`,
      );
    }
  }

  if (options.saveIntervalSecs !== undefined) {
    if (
      typeof options.saveIntervalSecs !== 'number' ||
      !Number.isSafeInteger(options.saveIntervalSecs) ||
      options.saveIntervalSecs < 0
    ) {
      throw new RangeError(
        `Invalid saveIntervalSecs ${String(options.saveIntervalSecs)}: expected a non-negative safe integer.`,
      );
    }
  }

  if (options.room !== undefined) {
    if (
      !ROOM_ID_PATTERN.test(options.room) ||
      WINDOWS_RESERVED_DEVICES.has(options.room.toUpperCase())
    ) {
      throw new RangeError(
        `Invalid room ID ${JSON.stringify(options.room)}: expected 1..64 ASCII characters [a-zA-Z0-9_-] and not a reserved Windows device name.`,
      );
    }
  }

  if (options.dataDir !== undefined) {
    assertNonEmptyPath(options.dataDir, 'dataDir');
  }
  if (options.xlsx !== undefined) {
    assertNonEmptyPath(options.xlsx, 'xlsx');
  }
  if (options.staticDir !== undefined) {
    assertNonEmptyPath(options.staticDir, 'staticDir');
  }

  if (options.pin !== undefined) {
    if (!SIX_DIGIT_PIN_PATTERN.test(options.pin)) {
      throw new RangeError('Invalid pin: expected exactly 6 ASCII digits ("000000".."999999").');
    }
  }

  let normalizedToken: string | undefined;
  let normalizedReadOnlyToken: string | undefined;

  if (options.token !== undefined) {
    normalizedToken = assertValidSecret(options.token, 'token', false);
  }
  if (options.readOnlyToken !== undefined) {
    normalizedReadOnlyToken = assertValidSecret(options.readOnlyToken, 'readOnlyToken', false);
  }
  if (
    normalizedToken !== undefined &&
    normalizedReadOnlyToken !== undefined &&
    normalizedToken === normalizedReadOnlyToken
  ) {
    throw new RangeError('Invalid token configuration: token and readOnlyToken must be distinct.');
  }

  if (options.hmacSecret !== undefined) {
    assertValidSecret(options.hmacSecret, 'hmacSecret', true);
  }

  if (options.startupTimeoutMs !== undefined) {
    if (
      typeof options.startupTimeoutMs !== 'number' ||
      !Number.isFinite(options.startupTimeoutMs) ||
      options.startupTimeoutMs < 100
    ) {
      throw new RangeError(
        `Invalid startupTimeoutMs ${String(options.startupTimeoutMs)}: expected a finite number >= 100.`,
      );
    }
  }

  if (options.healthPollIntervalMs !== undefined) {
    if (
      typeof options.healthPollIntervalMs !== 'number' ||
      !Number.isFinite(options.healthPollIntervalMs) ||
      options.healthPollIntervalMs < 10
    ) {
      throw new RangeError(
        `Invalid healthPollIntervalMs ${String(options.healthPollIntervalMs)}: expected a finite number >= 10.`,
      );
    }
  }
}

/**
 * Maps strongly-typed {@link RSpreadsheetServerOptions} to the exact CLI flags accepted by
 * `crates/rspreadsheet-server/src/main.rs`.
 *
 * Security guarantee: authentication secrets (`pin`, `token`, `readOnlyToken`, `hmacSecret`)
 * are intentionally excluded from the returned `argv` array and MUST be passed via
 * {@link buildServerEnv} (`RSPREADSHEET_*` environment variables) so they are never visible in
 * OS process listings (`ps` / `Get-Process`).
 */
export function buildServerArgs(options: RSpreadsheetServerOptions = {}): string[] {
  validateServerOptions(options);

  const args: string[] = [];

  if (options.bind !== undefined) {
    args.push('--bind', options.bind.trim());
  }
  if (options.port !== undefined) {
    args.push('--port', String(options.port));
  }
  if (options.room !== undefined) {
    args.push('--room', options.room);
  }
  if (options.dataDir !== undefined) {
    args.push('--data-dir', options.dataDir.trim());
  }
  if (options.xlsx !== undefined) {
    args.push('--xlsx', options.xlsx.trim());
  }
  if (options.staticDir !== undefined) {
    args.push('--static-dir', options.staticDir.trim());
  }
  if (options.saveIntervalSecs !== undefined) {
    args.push('--save-interval-secs', String(options.saveIntervalSecs));
  }

  return args;
}

/**
 * Builds the child process environment map, injecting authentication secrets (`pin`, `token`,
 * `readOnlyToken`, `hmacSecret`) securely via `RSPREADSHEET_*` environment variables instead of
 * command-line arguments.
 */
export function buildServerEnv(
  options: RSpreadsheetServerOptions = {},
  baseEnv: Readonly<Record<string, string | undefined>> = process.env,
): Record<string, string> {
  validateServerOptions(options);

  const env: Record<string, string> = {};
  for (const [key, value] of Object.entries(baseEnv)) {
    if (value !== undefined) {
      env[key] = value;
    }
  }

  if (options.env !== undefined) {
    for (const [key, value] of Object.entries(options.env)) {
      if (value === undefined) {
        delete env[key];
      } else {
        env[key] = value;
      }
    }
  }

  if (options.pin !== undefined) {
    env[SERVER_ENV_VARS.PIN] = options.pin;
  }
  if (options.token !== undefined) {
    env[SERVER_ENV_VARS.TOKEN] = options.token.trim();
  }
  if (options.readOnlyToken !== undefined) {
    env[SERVER_ENV_VARS.READ_ONLY_TOKEN] = options.readOnlyToken.trim();
  }
  if (options.hmacSecret !== undefined) {
    env[SERVER_ENV_VARS.HMAC_SECRET] = options.hmacSecret;
  }

  return env;
}
