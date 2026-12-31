/**
 * @rspreadsheet/core — Searchable 32-Language Picker Popover.
 * Licensed under MIT OR Apache-2.0.
 */

import { renderIconSvg } from '@rspreadsheet/theme';
import type { ChromeMessages } from '../chrome.js';
import {
  SUPPORTED_LOCALES,
  type LocaleMetadata,
  type SupportedLocaleCode,
} from './registry.js';

export interface LocalePickerOptions {
  readonly activeCode: SupportedLocaleCode;
  readonly messages: ChromeMessages;
  readonly getActiveElement: () => Element | null;
  readonly onSelect: (code: SupportedLocaleCode) => void;
  readonly onClose: () => void;
}

function normalizeSearchText(text: string): string {
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();
}

function buildLocaleOptionItem(
  entry: LocaleMetadata,
  selected: boolean,
  onSelect: (code: SupportedLocaleCode) => void,
): HTMLButtonElement {
  const item = document.createElement('button');
  item.type = 'button';
  item.className = 'rs-locale-item';
  item.setAttribute('role', 'menuitemradio');
  item.setAttribute('aria-checked', selected ? 'true' : 'false');
  item.dataset['localeOption'] = entry.code;

  const names = document.createElement('span');
  names.className = 'rs-locale-item-names';
  const nativeSpan = document.createElement('span');
  nativeSpan.className = 'rs-locale-native';
  nativeSpan.textContent = entry.nativeName;
  names.appendChild(nativeSpan);
  if (entry.englishName !== entry.nativeName) {
    const enSpan = document.createElement('span');
    enSpan.className = 'rs-locale-en';
    enSpan.textContent = entry.englishName;
    names.appendChild(enSpan);
  }

  const checkSpan = document.createElement('span');
  checkSpan.className = 'rs-locale-check';
  checkSpan.setAttribute('aria-hidden', 'true');
  if (selected) {
    checkSpan.innerHTML = renderIconSvg('check', { size: 14, strokeWidth: 2 });
  }

  item.append(names, checkSpan);
  item.addEventListener('click', () => onSelect(entry.code));
  return item;
}

export function createLocalePickerPopover(opts: LocalePickerOptions): {
  readonly menu: HTMLDivElement;
  readonly searchInput: HTMLInputElement;
} {
  const menu = document.createElement('div');
  menu.className = 'rs-context-menu rs-menu-popup rs-locale-popover';
  menu.setAttribute('role', 'dialog');
  menu.tabIndex = -1;
  menu.setAttribute('aria-label', opts.messages.language);

  const searchInput = document.createElement('input');
  searchInput.type = 'search';
  searchInput.className = 'rs-input rs-locale-search';
  searchInput.placeholder = opts.messages.languageSearchPlaceholder;
  searchInput.setAttribute('aria-label', opts.messages.languageSearchPlaceholder);
  searchInput.autocomplete = 'off';

  const listEl = document.createElement('div');
  listEl.className = 'rs-locale-list';
  listEl.setAttribute('role', 'menu');
  listEl.setAttribute('aria-label', opts.messages.language);

  const renderList = (query: string): void => {
    listEl.innerHTML = '';
    const q = normalizeSearchText(query.trim());
    const matches = q
      ? SUPPORTED_LOCALES.filter(
          (entry) =>
            normalizeSearchText(entry.nativeName).includes(q) ||
            normalizeSearchText(entry.englishName).includes(q) ||
            entry.code.toLowerCase().includes(q),
        )
      : SUPPORTED_LOCALES;
    if (matches.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'rs-locale-empty';
      empty.textContent = opts.messages.noLanguageMatch;
      listEl.appendChild(empty);
      return;
    }
    for (const entry of matches) {
      listEl.appendChild(buildLocaleOptionItem(entry, entry.code === opts.activeCode, opts.onSelect));
    }
  };

  renderList('');
  searchInput.addEventListener('input', () => renderList(searchInput.value));
  menu.addEventListener('keydown', (ev) => {
    if (ev.key === 'Escape') {
      ev.preventDefault();
      opts.onClose();
      return;
    }
    if (ev.key !== 'ArrowDown' && ev.key !== 'ArrowUp') return;
    const items = Array.from(listEl.querySelectorAll<HTMLButtonElement>('.rs-locale-item'));
    if (items.length === 0) return;
    ev.preventDefault();
    const active = opts.getActiveElement() as HTMLButtonElement | null;
    const idx = active ? items.indexOf(active) : -1;
    const nextIdx =
      ev.key === 'ArrowDown' ? (idx + 1) % items.length : idx <= 0 ? items.length - 1 : idx - 1;
    items[nextIdx]?.focus({ preventScroll: true });
    items[nextIdx]?.scrollIntoView?.({ block: 'nearest' });
  });

  menu.append(searchInput, listEl);
  return { menu, searchInput };
}
