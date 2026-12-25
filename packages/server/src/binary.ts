import { accessSync, constants, statSync } from 'node:fs';
import { delimiter, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { SERVER_ENV_VARS } from './options.js';

export interface ResolveServerBinaryOptions {
  /** Override environment variables (defaults to `process.env`). */
  readonly env?: Readonly<Record<string, string | undefined>>;
  /** Override platform identifier (defaults to `process.platform`). */
  readonly platform?: string;
  /** Override CPU architecture identifier (defaults to `process.arch`). */
  readonly arch?: string;
  /** Override working directory used when probing local monorepo targets (defaults to `process.cwd()`). */
  readonly cwd?: string;
  /** Override `@rspreadsheet/server` package root directory (defaults to parent of `dist/`). */
  readonly packageRoot?: string;
  /** Override `PATH` delimiter (defaults to `node:path` `delimiter`). */
  readonly pathDelimiter?: string;
}

/**
 * Thrown when no runnable `rspreadsheet-server` native executable can be found.
 */
export class ServerBinaryNotFoundError extends Error {
  public readonly searchedPaths: readonly string[];

  public constructor(message: string, searchedPaths: readonly string[]) {
    super(message);
    this.name = 'ServerBinaryNotFoundError';
    this.searchedPaths = [...searchedPaths];
  }
}

function getBinaryFileName(platform: string): string {
  return platform === 'win32' ? 'rspreadsheet-server.exe' : 'rspreadsheet-server';
}

function isExecutableFile(candidate: string, platform: string): boolean {
  try {
    const stat = statSync(candidate);
    if (!stat.isFile()) {
      return false;
    }
    accessSync(candidate, platform === 'win32' ? constants.F_OK : constants.X_OK);
    return true;
  } catch {
    return false;
  }
}

function getDefaultPackageRoot(): string {
  const currentFile = fileURLToPath(import.meta.url);
  return resolve(dirname(currentFile), '..');
}

function collectAncestorRoots(startDir: string, maxLevels: number): string[] {
  const roots: string[] = [];
  let current = resolve(startDir);
  for (let i = 0; i <= maxLevels; i += 1) {
    roots.push(current);
    const parent = dirname(current);
    if (parent === current) {
      break;
    }
    current = parent;
  }
  return roots;
}

function getPathEnvValue(env: Readonly<Record<string, string | undefined>>): string {
  if (typeof env.PATH === 'string' && env.PATH.length > 0) {
    return env.PATH;
  }
  if (typeof env.Path === 'string' && env.Path.length > 0) {
    return env.Path;
  }
  for (const [key, value] of Object.entries(env)) {
    if (key.toLowerCase() === 'path' && typeof value === 'string' && value.length > 0) {
      return value;
    }
  }
  return '';
}

function formatInstallInstructions(binaryName: string, searched: readonly string[]): string {
  const preview =
    searched.length > 0
      ? `\nSearched locations:\n${searched.slice(0, 12).map((p) => `  - ${p}`).join('\n')}${searched.length > 12 ? `\n  ... (${searched.length - 12} more)` : ''}`
      : '';

  return [
    `Could not locate native "${binaryName}" binary.${preview}`,
    '',
    'To resolve this, do one of the following:',
    '  1. Build from the RSpreadsheet monorepo:',
    '       cargo build --release --manifest-path crates/rspreadsheet-server/Cargo.toml',
    `  2. Set ${SERVER_ENV_VARS.BINARY}=/absolute/path/to/${binaryName}`,
    '  3. Pass { binaryPath: "/path/to/rspreadsheet-server" } to startRSpreadsheetServer(...)',
    '  4. Place the platform binary under packages/server/bin/<platform>-<arch>/',
    '  5. Or deploy using Docker (see packages/server/Dockerfile and docker-compose.yml).',
  ].join('\n');
}

/**
 * Resolves the absolute path to the native `rspreadsheet-server` executable in strict priority order:
 * 1. `explicitPath` argument (if supplied — fails immediately if missing)
 * 2. `RSPREADSHEET_SERVER_BIN` environment variable (if set — fails immediately if missing)
 * 3. Bundled package binary: `packages/server/bin/<platform>-<arch>/rspreadsheet-server[.exe]`
 * 4. Local monorepo build outputs: `target/release/` then `target/w2b-server/release/`
 * 5. System `PATH`
 */
export function resolveServerBinaryPath(
  explicitPath?: string,
  resolveOptions: ResolveServerBinaryOptions = {},
): string {
  const env = resolveOptions.env ?? process.env;
  const platform = resolveOptions.platform ?? process.platform;
  const arch = resolveOptions.arch ?? process.arch;
  const cwd = resolveOptions.cwd ?? process.cwd();
  const packageRoot = resolveOptions.packageRoot ?? getDefaultPackageRoot();
  const pathDelim = resolveOptions.pathDelimiter ?? delimiter;
  const binaryName = getBinaryFileName(platform);

  // 1. Explicit caller-supplied path.
  if (explicitPath !== undefined && explicitPath.trim().length > 0) {
    const resolved = resolve(cwd, explicitPath.trim());
    if (isExecutableFile(resolved, platform)) {
      return resolved;
    }
    throw new ServerBinaryNotFoundError(
      `Explicit rspreadsheet-server binary path does not exist or is not executable: ${resolved}\n` +
        `Check the binaryPath argument or rebuild with:\n` +
        `  cargo build --release --manifest-path crates/rspreadsheet-server/Cargo.toml`,
      [resolved],
    );
  }

  // 2. RSPREADSHEET_SERVER_BIN environment variable override.
  const envBin = env[SERVER_ENV_VARS.BINARY];
  if (envBin !== undefined && envBin.trim().length > 0) {
    const resolved = resolve(cwd, envBin.trim());
    if (isExecutableFile(resolved, platform)) {
      return resolved;
    }
    throw new ServerBinaryNotFoundError(
      `Environment variable ${SERVER_ENV_VARS.BINARY} points to a missing or non-executable binary: ${resolved}\n` +
        `Update ${SERVER_ENV_VARS.BINARY} or unset it to use automatic discovery.`,
      [resolved],
    );
  }

  const searched: string[] = [];
  const seen = new Set<string>();
  const tryCandidate = (candidate: string): string | null => {
    const normalized = resolve(candidate);
    if (seen.has(normalized)) {
      return null;
    }
    seen.add(normalized);
    searched.push(normalized);
    return isExecutableFile(normalized, platform) ? normalized : null;
  };

  // 3. Bundled package binary: packages/server/bin/<platform>-<arch>/rspreadsheet-server[.exe]
  const bundledCandidate = join(packageRoot, 'bin', `${platform}-${arch}`, binaryName);
  const bundledFound = tryCandidate(bundledCandidate);
  if (bundledFound !== null) {
    return bundledFound;
  }

  // 4. Local monorepo build outputs: target/release/ then target/w2b-server/release/
  const candidateRoots = new Set<string>([
    ...collectAncestorRoots(packageRoot, 4),
    ...collectAncestorRoots(cwd, 4),
  ]);

  for (const root of candidateRoots) {
    const releaseHit = tryCandidate(join(root, 'target', 'release', binaryName));
    if (releaseHit !== null) {
      return releaseHit;
    }
  }
  for (const root of candidateRoots) {
    const w2bHit = tryCandidate(join(root, 'target', 'w2b-server', 'release', binaryName));
    if (w2bHit !== null) {
      return w2bHit;
    }
  }

  // 5. System PATH.
  const pathValue = getPathEnvValue(env);
  if (pathValue.length > 0) {
    for (const rawEntry of pathValue.split(pathDelim)) {
      const cleaned = rawEntry.trim().replace(/^"(.*)"$/, '$1');
      if (cleaned.length === 0) {
        continue;
      }
      const hit = tryCandidate(join(cleaned, binaryName));
      if (hit !== null) {
        return hit;
      }
    }
  }

  throw new ServerBinaryNotFoundError(formatInstallInstructions(binaryName, searched), searched);
}
