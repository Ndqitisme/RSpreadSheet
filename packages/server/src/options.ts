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
  /** Room timezone for TODAY()/NOW() (`--timezone`, e.g. `"UTC"`, `"+07:00"`, or minutes `-720..840`). */
  readonly timezone?: string | number;
  /** Additional trusted browser WebSocket origins (`--allowed-origin`, exact `http(s)://host[:port]`, no `*`). */
  readonly allowedOrigins?: readonly string[];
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
  TIMEZONE: 'RSPREADSHEET_TIMEZONE',
  ALLOWED_ORIGINS: 'RSPREADSHEET_ALLOWED_ORIGINS',
} as const;

const MIN_TIMEZONE_OFFSET_MINUTES = -720;
const MAX_TIMEZONE_OFFSET_MINUTES = 840;

/**
 * Parses a room timezone specification (`"UTC"`, `"+07:00"`, `"UTC+7"`, or integer minutes `-720..840`)
 * into a validated offset in minutes relative to UTC.
 */
export function parseTimezoneOffsetMinutes(raw: string | number): number {
  if (typeof raw === 'number') {
    if (
      !Number.isInteger(raw) ||
      raw < MIN_TIMEZONE_OFFSET_MINUTES ||
      raw > MAX_TIMEZONE_OFFSET_MINUTES
    ) {
      throw new RangeError(
        `Invalid timezone offset ${String(raw)}: expected integer minutes in ${MIN_TIMEZONE_OFFSET_MINUTES}..${MAX_TIMEZONE_OFFSET_MINUTES}.`,
      );
    }
    return raw === 0 ? 0 : raw;
  }
  if (typeof raw !== 'string') {
    throw new RangeError('Invalid timezone: expected a string (e.g. "UTC", "+07:00") or integer minutes.');
  }
  if (raw.includes('\0') || raw.includes('\r') || raw.includes('\n')) {
    throw new RangeError(`Invalid timezone ${JSON.stringify(raw)}: cannot contain NUL or newline characters.`);
  }
  const trimmed = raw.trim();
  if (trimmed.length === 0) {
    throw new RangeError('Invalid timezone: value cannot be empty.');
  }
  const upper = trimmed.toUpperCase();
  if (upper === 'UTC' || upper === 'GMT' || upper === 'Z') {
    return 0;
  }
  const hasPrefix = upper.startsWith('UTC') || upper.startsWith('GMT');
  const rest = hasPrefix ? upper.slice(3) : upper;

  const colonIdx = rest.indexOf(':');
  if (colonIdx !== -1) {
    const m = /^([+-])([0-9]{1,2}):([0-9]{2})$/.exec(rest);
    if (!m) {
      throw new RangeError(
        `Invalid timezone ${JSON.stringify(raw)}: expected ±HH:MM (e.g. "+07:00", "-05:00", "+05:30").`,
      );
    }
    const sign = m[1] === '-' ? -1 : 1;
    const hours = Number(m[2]);
    const mins = Number(m[3]);
    if (mins >= 60) {
      throw new RangeError(`Invalid timezone ${JSON.stringify(raw)}: minutes must be in 00..59.`);
    }
    return parseTimezoneOffsetMinutes(sign * (hours * 60 + mins));
  }

  if (hasPrefix) {
    const m = /^([+-])([0-9]{1,2})$/.exec(rest);
    if (!m) {
      throw new RangeError(`Invalid timezone ${JSON.stringify(raw)}: expected UTC±H or UTC±HH:MM.`);
    }
    const sign = m[1] === '-' ? -1 : 1;
    return parseTimezoneOffsetMinutes(sign * Number(m[2]) * 60);
  }

  if (!/^[+-]?[0-9]+$/.test(rest)) {
    throw new RangeError(
      `Invalid timezone ${JSON.stringify(raw)}: expected UTC, ±HH:MM (e.g. "+07:00"), or integer minutes (-720..840).`,
    );
  }
  return parseTimezoneOffsetMinutes(Number(rest));
}

/** Formats a validated room timezone offset in minutes into `"UTC"` or `"±HH:MM"`. */
export function formatTimezoneOffset(offsetMinutes: number): string {
  const valid = parseTimezoneOffsetMinutes(offsetMinutes);
  if (valid === 0) return 'UTC';
  const sign = valid > 0 ? '+' : '-';
  const abs = Math.abs(valid);
  const hours = String(Math.floor(abs / 60)).padStart(2, '0');
  const mins = String(abs % 60).padStart(2, '0');
  return `${sign}${hours}:${mins}`;
}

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

function assertValidSecret(value: string, fieldName: string): string {
  if (value.includes('\0') || value.includes('\r') || value.includes('\n')) {
    throw new RangeError(`Invalid ${fieldName}: cannot contain NUL or newline characters.`);
  }
  const trimmed = value.trim();
  if (trimmed.length === 0) {
    throw new RangeError(`Invalid ${fieldName}: secret value cannot be empty or whitespace.`);
  }
  return trimmed;
}

function assertValidAllowedOrigin(value: string): string {
  if (typeof value !== 'string') {
    throw new RangeError('Invalid allowedOrigins entry: expected a string.');
  }
  if (value.includes('\0') || value.includes('\r') || value.includes('\n')) {
    throw new RangeError(
      `Invalid allowedOrigins entry ${JSON.stringify(value)}: cannot contain NUL or newline characters.`,
    );
  }
  const trimmed = value.trim();
  if (trimmed.length === 0) {
    throw new RangeError(
      'Invalid allowedOrigins entry: origin cannot be empty or whitespace.',
    );
  }
  if (trimmed.includes('*')) {
    throw new RangeError(
      `Invalid allowedOrigins entry ${JSON.stringify(trimmed)}: wildcard "*" is not supported; specify an exact http://host[:port] or https://host[:port] origin.`,
    );
  }
  const sep = trimmed.indexOf('://');
  if (sep <= 0) {
    throw new RangeError(
      `Invalid allowedOrigins entry ${JSON.stringify(trimmed)}: expected exact http://host[:port] or https://host[:port].`,
    );
  }
  const scheme = trimmed.slice(0, sep).toLowerCase();
  if (scheme !== 'http' && scheme !== 'https') {
    throw new RangeError(
      `Invalid allowedOrigins entry ${JSON.stringify(trimmed)}: only http:// and https:// schemes are supported.`,
    );
  }
  const authority = trimmed.slice(sep + 3);
  if (
    authority.length === 0 ||
    /[\s/\\@?#]/.test(authority)
  ) {
    throw new RangeError(
      `Invalid allowedOrigins entry ${JSON.stringify(trimmed)}: expected exact scheme://host[:port] without path, query, or userinfo.`,
    );
  }

  let host: string;
  let portStr: string | undefined;
  if (authority.startsWith('[')) {
    const closeIdx = authority.indexOf(']');
    if (closeIdx <= 1) {
      throw new RangeError(`Invalid allowedOrigins entry ${JSON.stringify(trimmed)}: malformed IPv6 host.`);
    }
    const innerIpv6 = authority.slice(1, closeIdx);
    if (!isValidIpv6(innerIpv6)) {
      throw new RangeError(`Invalid allowedOrigins entry ${JSON.stringify(trimmed)}: invalid IPv6 host.`);
    }
    host = authority.slice(0, closeIdx + 1);
    const rest = authority.slice(closeIdx + 1);
    if (rest.length > 0) {
      if (!rest.startsWith(':')) {
        throw new RangeError(`Invalid allowedOrigins entry ${JSON.stringify(trimmed)}: malformed IPv6 port.`);
      }
      portStr = rest.slice(1);
    }
  } else {
    const colonIdx = authority.indexOf(':');
    if (colonIdx === -1) {
      host = authority;
    } else {
      host = authority.slice(0, colonIdx);
      portStr = authority.slice(colonIdx + 1);
    }
    if (
      host.length === 0 ||
      host.startsWith('.') ||
      host.endsWith('.') ||
      host.includes('..') ||
      !/^[a-zA-Z0-9._-]+$/.test(host)
    ) {
      throw new RangeError(`Invalid allowedOrigins entry ${JSON.stringify(trimmed)}: invalid host ${JSON.stringify(host)}.`);
    }
  }

  if (portStr !== undefined) {
    if (!/^[0-9]+$/.test(portStr)) {
      throw new RangeError(`Invalid allowedOrigins entry ${JSON.stringify(trimmed)}: invalid port.`);
    }
    const port = Number(portStr);
    if (!Number.isInteger(port) || port < 1 || port > 65535) {
      throw new RangeError(`Invalid allowedOrigins entry ${JSON.stringify(trimmed)}: port must be in 1..65535.`);
    }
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

  if (options.timezone !== undefined) {
    parseTimezoneOffsetMinutes(options.timezone);
  }

  if (options.allowedOrigins !== undefined) {
    if (!Array.isArray(options.allowedOrigins)) {
      throw new RangeError('Invalid allowedOrigins: expected an array of origin strings.');
    }
    for (const origin of options.allowedOrigins) {
      assertValidAllowedOrigin(origin);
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
    normalizedToken = assertValidSecret(options.token, 'token');
  }
  if (options.readOnlyToken !== undefined) {
    normalizedReadOnlyToken = assertValidSecret(options.readOnlyToken, 'readOnlyToken');
  }
  if (
    normalizedToken !== undefined &&
    normalizedReadOnlyToken !== undefined &&
    normalizedToken === normalizedReadOnlyToken
  ) {
    throw new RangeError('Invalid token configuration: token and readOnlyToken must be distinct.');
  }

  if (options.hmacSecret !== undefined) {
    assertValidSecret(options.hmacSecret, 'hmacSecret');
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
  if (options.timezone !== undefined) {
    args.push('--timezone', formatTimezoneOffset(parseTimezoneOffsetMinutes(options.timezone)));
  }
  if (options.allowedOrigins !== undefined) {
    for (const origin of options.allowedOrigins) {
      args.push('--allowed-origin', origin.trim());
    }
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
    env[SERVER_ENV_VARS.HMAC_SECRET] = options.hmacSecret.trim();
  }

  return env;
}
