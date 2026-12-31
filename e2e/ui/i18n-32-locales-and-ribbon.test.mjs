/** Live Chromium E2E for 32-language auto-detection, fallback to English, and Ribbon button layout. */
import assert from 'node:assert/strict';
import test from 'node:test';
import { open } from './harness.mjs';

test('Explicit locale overrides Chrome, browser language auto-detects, and unknown language falls back to en-US', async (t) => {
  // 1. Explicit locale wins over browser locale (Chrome = vi-VN, explicit = fr-FR)
  const explicit = await open(t, { grid: { locale: 'fr-FR', 'is-share-lan': '' }, context: { locale: 'vi-VN' } });
  await explicit.page.waitForFunction(() => {
    const el = document.querySelector('r-spreadsheet');
    return el?.shadowRoot?.querySelector('[data-cmd="change-locale"] .rs-ribbon-locale-label')?.textContent?.trim() === 'Français';
  });
  const explicitShare = await explicit.page.evaluate(() =>
    document.querySelector('r-spreadsheet')?.shadowRoot?.querySelector('.rs-ribbon-share')?.textContent?.trim(),
  );
  assert.equal(explicitShare, 'Partager');

  // 2. No explicit locale -> detects Chrome locale (ja-JP)
  const autoJa = await open(t, { grid: { 'is-share-lan': '' }, context: { locale: 'ja-JP' } });
  await autoJa.page.waitForFunction(() => {
    const el = document.querySelector('r-spreadsheet');
    return el?.shadowRoot?.querySelector('.rs-ribbon-share')?.textContent?.trim() === '共有';
  });
  const jaLabel = await autoJa.page.evaluate(() =>
    document.querySelector('r-spreadsheet')?.shadowRoot?.querySelector('[data-cmd="change-locale"] .rs-ribbon-locale-label')?.textContent?.trim(),
  );
  assert.equal(jaLabel, '日本語');

  // 3. Unknown browser locale -> defaults to English (en-US)
  const fallbackEn = await open(t, { grid: { 'is-share-lan': '' }, context: { locale: 'eo-001' } });
  const enInfo = await fallbackEn.page.evaluate(() => {
    const el = document.querySelector('r-spreadsheet');
    return {
      locale: el?.controller?.locale,
      label: el?.shadowRoot?.querySelector('[data-cmd="change-locale"] .rs-ribbon-locale-label')?.textContent?.trim(),
      share: el?.shadowRoot?.querySelector('.rs-ribbon-share')?.textContent?.trim(),
    };
  });
  assert.equal(enInfo.locale, 'en-US');
  assert.equal(enInfo.label, 'English');
  assert.equal(enInfo.share, 'Share');
});

test('Ribbon right cluster places [Globe + Language] left of [Share] and [Collapse ^] on the far right, with working 32-language search', async (t) => {
  const s = await open(t, { grid: { 'is-share-lan': '' }, context: { locale: 'vi-VN' } });
  const layout = await s.page.evaluate(() => {
    const root = document.querySelector('r-spreadsheet').shadowRoot;
    const loc = root.querySelector('[data-cmd="change-locale"]').getBoundingClientRect();
    const share = root.querySelector('[data-cmd="share-lan"]').getBoundingClientRect();
    const collapse = root.querySelector('[data-cmd="toggle-ribbon-collapse"]').getBoundingClientRect();
    const hasGlobeSvg = Boolean(root.querySelector('[data-cmd="change-locale"] svg'));
    const label = root.querySelector('[data-cmd="change-locale"] .rs-ribbon-locale-label')?.textContent?.trim();
    return { loc, share, collapse, hasGlobeSvg, label };
  });

  assert.equal(layout.hasGlobeSvg, true, 'Locale switcher must contain globe SVG icon');
  assert.equal(layout.label, 'Tiếng Việt');
  assert.ok(layout.loc.right <= layout.share.left + 1, 'Locale switcher must be to the left of Share');
  assert.ok(layout.share.right <= layout.collapse.left + 1, 'Share must be to the left of Collapse');

  // Click locale switcher -> verify 32 options -> search Korean -> switch live
  await s.host.locator('[data-cmd="change-locale"]').click();
  await s.host.locator('.rs-locale-popover').waitFor({ state: 'visible' });
  assert.equal(await s.host.locator('.rs-locale-item').count(), 32);

  await s.host.locator('.rs-locale-search').fill('Korean');
  assert.equal(await s.host.locator('.rs-locale-item').count(), 1);
  await s.host.locator('[data-locale-option="ko-KR"]').click();

  await s.page.waitForFunction(() => {
    const el = document.querySelector('r-spreadsheet');
    return el?.shadowRoot?.querySelector('.rs-ribbon-share')?.textContent?.trim() === '공유';
  });
  const koLabel = await s.host.locator('[data-cmd="change-locale"] .rs-ribbon-locale-label').textContent();
  assert.equal(koLabel?.trim(), '한국어');
});
