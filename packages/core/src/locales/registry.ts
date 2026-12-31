/**
 * @rspreadsheet/core — Single Source of Truth for the 32 Supported Global Locales
 * and Initial Locale Detection (Explicit -> Browser/Chrome -> English fallback).
 *
 * Licensed under MIT OR Apache-2.0.
 */

export type SupportedLocaleCode =
  | 'en-US'
  | 'zh-CN'
  | 'hi-IN'
  | 'es-ES'
  | 'fr-FR'
  | 'ar-SA'
  | 'bn-BD'
  | 'pt-BR'
  | 'ru-RU'
  | 'ur-PK'
  | 'id-ID'
  | 'de-DE'
  | 'ja-JP'
  | 'vi-VN'
  | 'tr-TR'
  | 'ko-KR'
  | 'zh-TW'
  | 'it-IT'
  | 'th-TH'
  | 'fa-IR'
  | 'pl-PL'
  | 'uk-UA'
  | 'nl-NL'
  | 'ms-MY'
  | 'fil-PH'
  | 'ro-RO'
  | 'cs-CZ'
  | 'el-GR'
  | 'sv-SE'
  | 'hu-HU'
  | 'he-IL'
  | 'da-DK';

export type SupportedLocaleId = SupportedLocaleCode | (string & {});

export interface LocaleMetadata {
  readonly code: SupportedLocaleCode;
  /** Language name written in its own script (displayed next to the globe icon). */
  readonly nativeName: string;
  /** English name used for search matching alongside `nativeName` and `code`. */
  readonly englishName: string;
  readonly rtl: boolean;
  readonly decimalSep: '.' | ',';
  readonly groupSep: ',' | '.' | ' ';
  readonly listSep: ',' | ';';
  readonly currencySymbol: string;
}

export const DEFAULT_FALLBACK_LOCALE: SupportedLocaleCode = 'en-US';

export const SUPPORTED_LOCALES: readonly LocaleMetadata[] = Object.freeze([
  Object.freeze({ code: 'en-US', nativeName: 'English', englishName: 'English', rtl: false, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '$' }),
  Object.freeze({ code: 'zh-CN', nativeName: '中文 (简体)', englishName: 'Chinese (Simplified)', rtl: false, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '¥' }),
  Object.freeze({ code: 'hi-IN', nativeName: 'हिन्दी', englishName: 'Hindi', rtl: false, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '₹' }),
  Object.freeze({ code: 'es-ES', nativeName: 'Español', englishName: 'Spanish', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: '€' }),
  Object.freeze({ code: 'fr-FR', nativeName: 'Français', englishName: 'French', rtl: false, decimalSep: ',', groupSep: ' ', listSep: ';', currencySymbol: '€' }),
  Object.freeze({ code: 'ar-SA', nativeName: 'العربية', englishName: 'Arabic', rtl: true, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '﷼' }),
  Object.freeze({ code: 'bn-BD', nativeName: 'বাংলা', englishName: 'Bengali', rtl: false, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '৳' }),
  Object.freeze({ code: 'pt-BR', nativeName: 'Português', englishName: 'Portuguese', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: 'R$' }),
  Object.freeze({ code: 'ru-RU', nativeName: 'Русский', englishName: 'Russian', rtl: false, decimalSep: ',', groupSep: ' ', listSep: ';', currencySymbol: '₽' }),
  Object.freeze({ code: 'ur-PK', nativeName: 'اردو', englishName: 'Urdu', rtl: true, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: 'Rs' }),
  Object.freeze({ code: 'id-ID', nativeName: 'Bahasa Indonesia', englishName: 'Indonesian', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: 'Rp' }),
  Object.freeze({ code: 'de-DE', nativeName: 'Deutsch', englishName: 'German', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: '€' }),
  Object.freeze({ code: 'ja-JP', nativeName: '日本語', englishName: 'Japanese', rtl: false, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '¥' }),
  Object.freeze({ code: 'vi-VN', nativeName: 'Tiếng Việt', englishName: 'Vietnamese', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: '₫' }),
  Object.freeze({ code: 'tr-TR', nativeName: 'Türkçe', englishName: 'Turkish', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: '₺' }),
  Object.freeze({ code: 'ko-KR', nativeName: '한국어', englishName: 'Korean', rtl: false, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '₩' }),
  Object.freeze({ code: 'zh-TW', nativeName: '中文 (繁體)', englishName: 'Chinese (Traditional)', rtl: false, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: 'NT$' }),
  Object.freeze({ code: 'it-IT', nativeName: 'Italiano', englishName: 'Italian', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: '€' }),
  Object.freeze({ code: 'th-TH', nativeName: 'ไทย', englishName: 'Thai', rtl: false, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '฿' }),
  Object.freeze({ code: 'fa-IR', nativeName: 'فارسی', englishName: 'Persian', rtl: true, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '﷼' }),
  Object.freeze({ code: 'pl-PL', nativeName: 'Polski', englishName: 'Polish', rtl: false, decimalSep: ',', groupSep: ' ', listSep: ';', currencySymbol: 'zł' }),
  Object.freeze({ code: 'uk-UA', nativeName: 'Українська', englishName: 'Ukrainian', rtl: false, decimalSep: ',', groupSep: ' ', listSep: ';', currencySymbol: '₴' }),
  Object.freeze({ code: 'nl-NL', nativeName: 'Nederlands', englishName: 'Dutch', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: '€' }),
  Object.freeze({ code: 'ms-MY', nativeName: 'Bahasa Melayu', englishName: 'Malay', rtl: false, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: 'RM' }),
  Object.freeze({ code: 'fil-PH', nativeName: 'Filipino', englishName: 'Filipino', rtl: false, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '₱' }),
  Object.freeze({ code: 'ro-RO', nativeName: 'Română', englishName: 'Romanian', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: 'lei' }),
  Object.freeze({ code: 'cs-CZ', nativeName: 'Čeština', englishName: 'Czech', rtl: false, decimalSep: ',', groupSep: ' ', listSep: ';', currencySymbol: 'Kč' }),
  Object.freeze({ code: 'el-GR', nativeName: 'Ελληνικά', englishName: 'Greek', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: '€' }),
  Object.freeze({ code: 'sv-SE', nativeName: 'Svenska', englishName: 'Swedish', rtl: false, decimalSep: ',', groupSep: ' ', listSep: ';', currencySymbol: 'kr' }),
  Object.freeze({ code: 'hu-HU', nativeName: 'Magyar', englishName: 'Hungarian', rtl: false, decimalSep: ',', groupSep: ' ', listSep: ';', currencySymbol: 'Ft' }),
  Object.freeze({ code: 'he-IL', nativeName: 'עברית', englishName: 'Hebrew', rtl: true, decimalSep: '.', groupSep: ',', listSep: ',', currencySymbol: '₪' }),
  Object.freeze({ code: 'da-DK', nativeName: 'Dansk', englishName: 'Danish', rtl: false, decimalSep: ',', groupSep: '.', listSep: ';', currencySymbol: 'kr' }),
]);

const LOCALE_BY_CODE = new Map<SupportedLocaleCode, LocaleMetadata>(
  SUPPORTED_LOCALES.map((entry) => [entry.code, entry]),
);

const PRIMARY_LANGUAGE_TO_CODE: Readonly<Record<string, SupportedLocaleCode>> = Object.freeze({
  en: 'en-US',
  vi: 'vi-VN',
  hi: 'hi-IN',
  es: 'es-ES',
  fr: 'fr-FR',
  ar: 'ar-SA',
  bn: 'bn-BD',
  pt: 'pt-BR',
  ru: 'ru-RU',
  ur: 'ur-PK',
  id: 'id-ID',
  in: 'id-ID',
  de: 'de-DE',
  ja: 'ja-JP',
  tr: 'tr-TR',
  ko: 'ko-KR',
  it: 'it-IT',
  th: 'th-TH',
  fa: 'fa-IR',
  pl: 'pl-PL',
  uk: 'uk-UA',
  nl: 'nl-NL',
  ms: 'ms-MY',
  fil: 'fil-PH',
  tl: 'fil-PH',
  ro: 'ro-RO',
  cs: 'cs-CZ',
  el: 'el-GR',
  sv: 'sv-SE',
  hu: 'hu-HU',
  he: 'he-IL',
  iw: 'he-IL',
  da: 'da-DK',
});

/**
 * Matches a BCP-47 locale tag (e.g. `"vi-VN"`, `"zh-Hant-TW"`, `"ja"`, `"tl_PH"`) to one of the
 * 32 canonical supported locales, or returns `null` if the tag is unrecognized.
 */
export function matchSupportedLocale(raw?: string | null): SupportedLocaleCode | null {
  if (!raw || typeof raw !== 'string') return null;
  const trimmed = raw.trim();
  if (trimmed.length < 2) return null;
  const normalized = trimmed.toLowerCase().replace(/_/g, '-');
  const parts = normalized.split('-');
  const primary = parts[0] ?? '';
  if (primary === 'zh') {
    const second = parts[1] ?? '';
    const third = parts[2] ?? '';
    if (
      second === 'tw' ||
      second === 'hk' ||
      second === 'mo' ||
      second === 'hant' ||
      third === 'tw' ||
      third === 'hk' ||
      third === 'mo'
    ) {
      return 'zh-TW';
    }
    return 'zh-CN';
  }
  return PRIMARY_LANGUAGE_TO_CODE[primary] ?? null;
}

/**
 * Detects the best matching supported locale from the browser (`navigator.languages`,
 * `navigator.language`). Falls back to `en-US` when running headless or when no browser
 * language matches the 32 supported locales.
 */
export function detectBrowserLocale(
  nav: { readonly languages?: readonly string[]; readonly language?: string } | undefined =
    typeof navigator !== 'undefined' ? navigator : undefined,
): SupportedLocaleCode {
  if (nav) {
    if (Array.isArray(nav.languages)) {
      for (const candidate of nav.languages) {
        const matched = matchSupportedLocale(candidate);
        if (matched) return matched;
      }
    }
    if (typeof nav.language === 'string') {
      const matched = matchSupportedLocale(nav.language);
      if (matched) return matched;
    }
  }
  return DEFAULT_FALLBACK_LOCALE;
}

/**
 * Resolves the active initial locale:
 * 1. If `explicit` is provided and non-empty, normalize it to the 32 supported locales (unknown -> `en-US`).
 * 2. Otherwise detect from the browser (`navigator.languages` / `navigator.language`), falling back to `en-US`.
 */
export function resolveInitialLocale(
  explicit?: string | null,
  nav?: { readonly languages?: readonly string[]; readonly language?: string },
): SupportedLocaleCode {
  if (typeof explicit === 'string' && explicit.trim().length > 0) {
    return matchSupportedLocale(explicit) ?? DEFAULT_FALLBACK_LOCALE;
  }
  return detectBrowserLocale(nav);
}

/** Normalizes any locale tag to one of the 32 supported locales, falling back to `en-US`. */
export function normalizeSupportedLocale(raw?: string | null): SupportedLocaleCode {
  return matchSupportedLocale(raw) ?? DEFAULT_FALLBACK_LOCALE;
}

export function getLocaleMetadata(locale?: string | null): LocaleMetadata {
  const code = normalizeSupportedLocale(locale);
  return LOCALE_BY_CODE.get(code) ?? SUPPORTED_LOCALES[0]!;
}

export function getLocaleNativeName(locale?: string | null): string {
  return getLocaleMetadata(locale).nativeName;
}

export function isRtlLocale(locale?: string | null): boolean {
  return getLocaleMetadata(locale).rtl;
}
