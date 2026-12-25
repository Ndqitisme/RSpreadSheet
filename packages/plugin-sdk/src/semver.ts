/**
 * @rspreadsheet/plugin-sdk — SemVer parser and compatibility checker (zero dependencies)
 * Licensed under MIT OR Apache-2.0.
 */

export const PLUGIN_SDK_API_VERSION = '1.0.0';

export interface SemVer {
  readonly major: number;
  readonly minor: number;
  readonly patch: number;
  readonly prerelease?: string;
  readonly build?: string;
}

const SEMVER_RE =
  /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-((?:0|[1-9]\d*|\d*[A-Za-z-][0-9A-Za-z-]*)(?:\.(?:0|[1-9]\d*|\d*[A-Za-z-][0-9A-Za-z-]*))*))?(?:\+([0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*))?$/;

/** Parses a strict Semantic Version 2.0.0 string, returning `null` if invalid. */
export function parseSemVer(input: string): SemVer | null {
  const trimmed = input.trim();
  const m = SEMVER_RE.exec(trimmed);
  if (!m) {
    return null;
  }
  const major = Number(m[1]);
  const minor = Number(m[2]);
  const patch = Number(m[3]);
  const prerelease = m[4];
  const build = m[5];
  return {
    major,
    minor,
    patch,
    ...(prerelease !== undefined ? { prerelease } : {}),
    ...(build !== undefined ? { build } : {}),
  };
}

/** Compares two parsed SemVer values (-1 if a < b, 0 if equal, 1 if a > b). */
export function compareSemVer(a: SemVer, b: SemVer): -1 | 0 | 1 {
  if (a.major !== b.major) return a.major < b.major ? -1 : 1;
  if (a.minor !== b.minor) return a.minor < b.minor ? -1 : 1;
  if (a.patch !== b.patch) return a.patch < b.patch ? -1 : 1;

  if (a.prerelease === b.prerelease) return 0;
  if (a.prerelease === undefined) return 1;
  if (b.prerelease === undefined) return -1;

  const aParts = a.prerelease.split('.');
  const bParts = b.prerelease.split('.');
  const len = Math.max(aParts.length, bParts.length);

  for (let i = 0; i < len; i++) {
    const ap = aParts[i];
    const bp = bParts[i];
    if (ap === undefined) return -1;
    if (bp === undefined) return 1;
    if (ap === bp) continue;

    const aNum = /^\d+$/.test(ap);
    const bNum = /^\d+$/.test(bp);
    if (aNum && bNum) {
      const diff = Number(ap) - Number(bp);
      if (diff !== 0) return diff < 0 ? -1 : 1;
    } else if (aNum) {
      return -1;
    } else if (bNum) {
      return 1;
    } else {
      return ap < bp ? -1 : 1;
    }
  }
  return 0;
}

/**
 * Checks if `hostVersion` satisfies a plugin's `requiredRange`
 * (supports exact `1.0.0`, caret `^1.0.0`, tilde `~1.0.0`, `>=`, `>`, `<=`, `<`, `*`,
 * and space-separated comparator conjunctions like `>=1.0.0 <2.0.0`).
 *
 * Follows SemVer 2.0.0 / npm-semver prerelease semantics:
 * - Upper bounds of `^` and `~` exclude breaking prereleases (e.g. `2.0.0-alpha.1` does NOT match `^1.0.0`).
 * - A prerelease `hostVersion` only satisfies a range if at least one comparator explicitly specifies
 *   a prerelease tag on the same `[major, minor, patch]` tuple.
 */
export function satisfiesSemVerRange(hostVersion: string, requiredRange: string): boolean {
  const host = parseSemVer(hostVersion);
  if (!host) {
    return false;
  }
  const trimmed = requiredRange.trim();
  if (trimmed === '') {
    return false;
  }
  if (trimmed === '*') {
    return host.prerelease === undefined;
  }

  const parts = trimmed.split(/\s+/);
  let hasMatchingPrereleaseTuple = false;

  for (const part of parts) {
    const parsed = parseComparator(part);
    if (!parsed) {
      return false;
    }
    if (!matchesComparator(host, parsed)) {
      return false;
    }
    if (
      parsed.target !== null &&
      parsed.target.prerelease !== undefined &&
      parsed.target.major === host.major &&
      parsed.target.minor === host.minor &&
      parsed.target.patch === host.patch
    ) {
      hasMatchingPrereleaseTuple = true;
    }
  }

  if (host.prerelease !== undefined && !hasMatchingPrereleaseTuple) {
    return false;
  }
  return true;
}

type ComparatorOp = '*' | '^' | '~' | '>=' | '<=' | '>' | '<' | '=';

interface ParsedComparator {
  readonly op: ComparatorOp;
  readonly target: SemVer | null;
}

function parseComparator(expr: string): ParsedComparator | null {
  if (expr === '*') {
    return { op: '*', target: null };
  }
  const prefixes: readonly ComparatorOp[] = ['>=', '<=', '^', '~', '>', '<', '='];
  for (const op of prefixes) {
    if (expr.startsWith(op)) {
      const target = parseSemVer(expr.slice(op.length));
      return target ? { op, target } : null;
    }
  }
  const exact = parseSemVer(expr);
  return exact ? { op: '=', target: exact } : null;
}

function matchesComparator(host: SemVer, comparator: ParsedComparator): boolean {
  const req = comparator.target;
  switch (comparator.op) {
    case '*':
      return true;
    case '^': {
      if (!req || compareSemVer(host, req) < 0) return false;
      const upper: SemVer =
        req.major > 0
          ? { major: req.major + 1, minor: 0, patch: 0, prerelease: '0' }
          : req.minor > 0
            ? { major: 0, minor: req.minor + 1, patch: 0, prerelease: '0' }
            : { major: 0, minor: 0, patch: req.patch + 1, prerelease: '0' };
      return compareSemVer(host, upper) < 0;
    }
    case '~': {
      if (!req || compareSemVer(host, req) < 0) return false;
      const upper: SemVer = { major: req.major, minor: req.minor + 1, patch: 0, prerelease: '0' };
      return compareSemVer(host, upper) < 0;
    }
    case '>=':
      return req !== null && compareSemVer(host, req) >= 0;
    case '<=':
      return req !== null && compareSemVer(host, req) <= 0;
    case '>':
      return req !== null && compareSemVer(host, req) > 0;
    case '<':
      return req !== null && compareSemVer(host, req) < 0;
    case '=':
      return req !== null && compareSemVer(host, req) === 0;
  }
}
