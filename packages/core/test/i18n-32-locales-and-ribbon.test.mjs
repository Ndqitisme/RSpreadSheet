import assert from 'node:assert/strict';
import test from 'node:test';
import {
  BUILTIN_FORMULA_CATALOG,
  DEFAULT_FALLBACK_LOCALE,
  EN_US_MESSAGES,
  RSpreadsheetController,
  SUPPORTED_LOCALES,
  detectBrowserLocale,
  getChromeMessages,
  getFormulaParameterHint,
  getLoadedLocalePack,
  getLocaleNativeName,
  loadLocalePack,
  matchSupportedLocale,
  queryFormulaAutocomplete,
  registerLocalePack,
  resolveInitialLocale,
} from '../dist/index.js';
import { describeFormulaParam } from '../dist/extras.js';
import { localize } from '../dist/locales/loader.js';
import { installMiniDom } from './_mini-dom.mjs';

test('SUPPORTED_LOCALES exposes exactly 32 distinct world languages including vi-VN and en-US', () => {
  assert.equal(SUPPORTED_LOCALES.length, 32);
  const codes = new Set(SUPPORTED_LOCALES.map((l) => l.code));
  assert.equal(codes.size, 32);
  assert.ok(codes.has('vi-VN'), 'must include Vietnamese');
  assert.ok(codes.has('en-US'), 'must include English');
  assert.ok(codes.has('zh-CN'), 'must include Simplified Chinese');
  assert.ok(codes.has('zh-TW'), 'must include Traditional Chinese');
  assert.ok(codes.has('ja-JP'), 'must include Japanese');
  assert.ok(codes.has('ko-KR'), 'must include Korean');
  assert.ok(codes.has('ar-SA'), 'must include Arabic');
  assert.ok(codes.has('hi-IN'), 'must include Hindi');
  assert.equal(DEFAULT_FALLBACK_LOCALE, 'en-US');
});

test('Initial locale resolution follows explicit -> browser/Chrome -> English fallback', () => {
  // 1. Explicit locale wins over browser languages
  assert.equal(resolveInitialLocale('vi-VN', { languages: ['ja-JP', 'en-US'] }), 'vi-VN');
  assert.equal(resolveInitialLocale('zh-Hant-TW', { languages: ['vi-VN'] }), 'zh-TW');
  assert.equal(resolveInitialLocale('tl-PH', { languages: ['vi-VN'] }), 'fil-PH');
  assert.equal(resolveInitialLocale('unknown-XX', { languages: ['vi-VN'] }), 'en-US');

  // 2. No explicit locale -> detect from browser languages in priority order
  assert.equal(resolveInitialLocale(undefined, { languages: ['xx-YY', 'vi-VN', 'en-US'] }), 'vi-VN');
  assert.equal(resolveInitialLocale('', { languages: ['ja-JP'] }), 'ja-JP');
  assert.equal(resolveInitialLocale(null, { language: 'fr-CA' }), 'fr-FR');
  assert.equal(detectBrowserLocale({ languages: ['de-AT'] }), 'de-DE');

  // 3. No explicit locale & no matching browser language -> English fallback
  assert.equal(resolveInitialLocale(undefined, { languages: ['xx-YY'] }), 'en-US');
  assert.equal(detectBrowserLocale(undefined), 'en-US');
  assert.equal(matchSupportedLocale('zz-ZZ'), null);

  // 4. Controller without explicit locale in headless Node defaults to en-US
  const ctrl = new RSpreadsheetController();
  assert.equal(ctrl.locale, 'en-US');
});

test('All 29 extra locale packs load dynamically with complete ChromeMessages and distinct copy', async () => {
  const enKeys = Object.keys(EN_US_MESSAGES).sort();
  const extraLocales = SUPPORTED_LOCALES.filter(
    (l) => l.code !== 'en-US' && l.code !== 'vi-VN' && l.code !== 'zh-CN',
  );
  assert.equal(extraLocales.length, 29);

  for (const entry of extraLocales) {
    const pack = await loadLocalePack(entry.code);
    assert.ok(pack, `Failed to load locale pack for ${entry.code}`);
    assert.equal(pack.code, entry.code);
    const packKeys = Object.keys(pack.messages).sort();
    assert.deepEqual(packKeys, enKeys, `ChromeMessages key mismatch in ${entry.code}`);
    const resolved = getChromeMessages(entry.code);
    assert.ok(resolved.fileMenu.length > 0, `${entry.code} fileMenu must not be empty`);
    assert.ok(resolved.language.length > 0, `${entry.code} language must not be empty`);
    assert.ok(pack.errors && Object.keys(pack.errors).length === 18, `${entry.code} must provide all 18 WASM errors`);
    assert.ok(pack.features && Object.keys(pack.features).length >= 400, `${entry.code} must provide feature translations`);
  }
});

test('Ribbon right cluster places [Globe + Language] left of [Share] and [Collapse ^] on the far right, with interactive 32-language picker', async () => {
  const dom = installMiniDom();
  const prevNav = Object.getOwnPropertyDescriptor(globalThis, 'navigator');
  try {
    Object.defineProperty(globalThis, 'navigator', {
      configurable: true,
      writable: true,
      value: { languages: ['vi-VN', 'en-US'], language: 'vi-VN' },
    });

    const el = dom.makeEl();
    el.setAttribute('is-share-lan', '');
    // Do NOT set locale attribute -> must auto-detect vi-VN from Chrome/navigator
    el.connectedCallback();
    assert.equal(el.controller.locale, 'vi-VN');

    const right = el.shadowRoot.querySelector('.rs-ribbon-right');
    assert.ok(right, 'Ribbon right cluster must exist');
    const cmds = right.children.map((c) => c.dataset?.cmd).filter(Boolean);
    const localeIdx = cmds.indexOf('change-locale');
    const shareIdx = cmds.indexOf('share-lan');
    const collapseIdx = cmds.indexOf('toggle-ribbon-collapse');

    assert.ok(localeIdx >= 0, 'Locale switcher button must exist in Ribbon right cluster');
    assert.ok(shareIdx >= 0, 'Share button must exist in Ribbon right cluster');
    assert.ok(collapseIdx >= 0, 'Collapse button must exist in Ribbon right cluster');
    assert.ok(localeIdx < shareIdx, `Locale button (${localeIdx}) must be to the left of Share (${shareIdx})`);
    assert.ok(shareIdx < collapseIdx, `Share button (${shareIdx}) must be to the left of Collapse (${collapseIdx})`);

    const localeBtn = right.querySelector('[data-cmd="change-locale"]');
    assert.ok(
      localeBtn.querySelector('.rs-ribbon-locale-icon')?.innerHTML.includes('<svg '),
      'Locale button must render globe SVG icon',
    );
    assert.equal(localeBtn.querySelector('.rs-ribbon-locale-label')?.textContent, 'Tiếng Việt');

    // Open 32-language popover, filter, and switch to Japanese
    const receivedLocaleEvents = [];
    el.addEventListener('rs-locale-change', (ev) => {
      receivedLocaleEvents.push(ev.detail.locale);
    });
    localeBtn.click();
    const popover = el.shadowRoot.querySelector('.rs-locale-popover');
    assert.ok(popover, 'Clicking locale button must open 32-language popover');
    const allOptions = popover.querySelectorAll('.rs-locale-item');
    assert.equal(allOptions.length, 32, 'Popover must list all 32 languages');

    const jaItem = allOptions.find((item) => item.dataset?.localeOption === 'ja-JP');
    assert.ok(jaItem, 'Popover must include ja-JP option');
    jaItem.click();

    await loadLocalePack('ja-JP');
    assert.equal(el.controller.locale, 'ja-JP');
    assert.deepEqual(receivedLocaleEvents, ['ja-JP']);
    assert.equal(
      el.shadowRoot.querySelector('[data-cmd="change-locale"]')?.querySelector('.rs-ribbon-locale-label')?.textContent,
      getLocaleNativeName('ja-JP'),
    );
  } finally {
    if (prevNav) Object.defineProperty(globalThis, 'navigator', prevNav);
    else delete globalThis.navigator;
    dom.restore();
  }
});

test('every language pack explains all functions and their arguments', async () => {
  const keys = new Set();
  const seen = new Proxy({}, { get: (_, key) => void keys.add(key) });
  for (const fn of BUILTIN_FORMULA_CATALOG) {
    for (const param of getFormulaParameterHint(`=${fn.name}(`, fn.name.length + 2, 'de-DE').params) describeFormulaParam(fn.name, param, 'de-DE', seen);
  }
  assert.ok(keys.size > 300);
  const categories = new Set(BUILTIN_FORMULA_CATALOG.map((fn) => fn.category));
  for (const { code } of SUPPORTED_LOCALES) {
    const pack = await loadLocalePack(code);
    if (!pack) continue;
    const { functions } = pack;
    const missing = [
      ...[...categories].filter((name) => !functions.categories[name]),
      ...BUILTIN_FORMULA_CATALOG.filter((fn) => !functions.summaries[fn.name]).map((fn) => fn.name),
      ...[...keys].filter((key) => !functions.params[key]),
    ];
    assert.deepEqual(missing, [], code);
  }
});

test('the hint of a formula speaks the language of the spreadsheet', async () => {
  await loadLocalePack('de-DE');
  await loadLocalePack('zh-TW');
  const summary = (locale) => queryFormulaAutocomplete('SUM', locale).find((entry) => entry.name === 'SUM');
  for (const locale of ['de-DE', 'zh-TW']) {
    const pack = getLoadedLocalePack(locale).functions;
    assert.equal(summary(locale).summary, pack.summaries.SUM);
    assert.equal(summary(locale).category, pack.categories.Math);
    assert.notEqual(pack.summaries.SUM, summary('en-US').summary);
  }
  assert.notEqual(summary('zh-TW').summary, summary('zh-CN').summary);
});

test('texts with values are put together in the order of the language', () => {
  const text = { vi: 'Đã đổi {0} thành {1}.', en: '{0} was changed to {1}.', zh: '已将 {0} 更改为 {1}。', values: ['A1', 0] };
  assert.equal(localize(text, 'vi-VN'), 'Đã đổi A1 thành 0.');
  assert.equal(localize(text, 'en-US'), 'A1 was changed to 0.');
  registerLocalePack({ code: 'ja-JP', messages: {}, features: { [text.en]: '{1} ← {0}' } });
  assert.equal(localize(text, 'ja-JP'), '0 ← A1');
});
