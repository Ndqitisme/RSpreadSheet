/**
 * @rspreadsheet/core — Lazy Locale Pack Registry & Dynamic Loader.
 *
 * Keeps `rspreadsheet-editor.iife.js` within its 2.2 MiB wire budget by loading the 29
 * additional language packs on demand while keeping `en-US`, `vi-VN`, and `zh-CN` built-in.
 * Licensed under MIT OR Apache-2.0.
 */

import type { ChromeMessages } from '../chrome.js';
import { normalizeSupportedLocale, type SupportedLocaleCode } from './registry.js';

export interface LocalePack {
  readonly code: SupportedLocaleCode;
  /** Full or partial overrides over `EN_US_MESSAGES` for all ribbon, menu, and dialog chrome. */
  readonly messages: Readonly<Partial<ChromeMessages>>;
  /** English-keyed translations for `host.say({ vi, en, zh })` feature dialogs and menus. */
  readonly features?: Readonly<Record<string, string>>;
  /** Structured `[WASM_*]` error code overrides (`WASM_EMPTY_INPUT`, etc.). */
  readonly errors?: Readonly<Record<string, string>>;
  /** Workbook template titles and descriptions keyed by template id. */
  readonly templates?: Readonly<Record<string, { readonly title: string; readonly summary: string }>>;
}

export type LocalePackLoader = (code: SupportedLocaleCode) => Promise<LocalePack | null>;

const BUILTIN_SYNC_LOCALES = new Set<SupportedLocaleCode>(['en-US', 'vi-VN', 'zh-CN']);

const loadedPacks = new Map<SupportedLocaleCode, LocalePack>();
const inflightLoads = new Map<SupportedLocaleCode, Promise<LocalePack | null>>();

const defaultLocaleLoader: LocalePackLoader = async (code) => {
  if (BUILTIN_SYNC_LOCALES.has(code)) return null;
  const mod = (await import(`./packs/${code.toLowerCase()}.js`)) as {
    readonly default?: LocalePack;
    readonly LOCALE_PACK?: LocalePack;
  };
  return mod.default ?? mod.LOCALE_PACK ?? null;
};

let activeLoader: LocalePackLoader = defaultLocaleLoader;

/** Overrides how additional locale packs are fetched (used by `@rspreadsheet/embed` IIFE bundles). */
export function setLocaleLoader(loader: LocalePackLoader): void {
  activeLoader = loader;
  inflightLoads.clear();
}

/** Registers a pre-loaded locale pack synchronously (for custom hosts, tests, or SSR). */
export function registerLocalePack(pack: LocalePack): void {
  loadedPacks.set(pack.code, pack);
}

/** Returns the synchronously available pack for `locale`, or `undefined` if not loaded yet. */
export function getLoadedLocalePack(locale?: string | null): LocalePack | undefined {
  return loadedPacks.get(normalizeSupportedLocale(locale));
}

export function isLocalePackLoaded(locale?: string | null): boolean {
  const code = normalizeSupportedLocale(locale);
  return BUILTIN_SYNC_LOCALES.has(code) || loadedPacks.has(code);
}

/** Loads and caches the translation pack for `locale` when not built-in. */
export async function loadLocalePack(locale?: string | null): Promise<LocalePack | null> {
  const code = normalizeSupportedLocale(locale);
  if (BUILTIN_SYNC_LOCALES.has(code)) return null;
  const existing = loadedPacks.get(code);
  if (existing) return existing;

  const inflight = inflightLoads.get(code);
  if (inflight) return inflight;

  const pending = Promise.resolve()
    .then(() => activeLoader(code))
    .then((pack) => {
      inflightLoads.delete(code);
      if (pack) loadedPacks.set(code, pack);
      return pack ?? null;
    })
    .catch(() => {
      inflightLoads.delete(code);
      return null;
    });

  inflightLoads.set(code, pending);
  return pending;
}
