import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import { lintI18n } from './lint-i18n.mjs';

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

async function createFixtureRepo(chromeSrc, featureSrc) {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'rspreadsheet-i18n-test-'));
  await fs.mkdir(path.join(root, 'packages', 'core', 'src', 'features'), { recursive: true });
  await fs.writeFile(path.join(root, 'packages', 'core', 'src', 'chrome.ts'), chromeSrc, 'utf8');
  if (featureSrc !== undefined) {
    await fs.writeFile(
      path.join(root, 'packages', 'core', 'src', 'features', 'sample.ts'),
      featureSrc,
      'utf8',
    );
  }
  return root;
}

test('1. Real repository scan verifies vi-VN / en-US / zh-CN symmetry', () => {
  const report = lintI18n({ rootDir: REPO_ROOT });
  assert.equal(report.stats.tablesChecked, 2);
  assert.ok(report.stats.keysChecked >= 170);
  assert.ok(report.stats.inlineBlocksChecked >= 50);
  assert.equal(report.errors.length, 0, JSON.stringify(report.errors, null, 2));
});

test('2. Detects missing keys, extra keys, and unused keys on synthetic fixtures', async () => {
  const chrome = `
export interface ChromeMessages { readonly ok: string; readonly unusedKey: string; }
export const VI_VN_MESSAGES: ChromeMessages = Object.freeze({ ok: 'Lưu', unusedKey: 'Thừa' });
export const EN_US_MESSAGES: ChromeMessages = Object.freeze({ ok: 'Save', unusedKey: 'Unused', extraEn: 'Extra' });
export const ZH_CN_MESSAGES: ChromeMessages = Object.freeze({ ok: '保存' });
export function useOk(m: ChromeMessages) { return m.ok; }
`;
  const feature = `
export function demo(host) {
  return host.say({ vi: 'Đóng', en: 'Close' });
}
`;
  const root = await createFixtureRepo(chrome, feature);
  try {
    const report = lintI18n({ rootDir: root, failOnUnused: true });
    assert.equal(report.ok, false);
    assert.ok(report.errors.some((e) => e.rule === 'I18N-KEY-ASYMMETRY' && e.message.includes('extraEn')));
    assert.ok(report.errors.some((e) => e.rule === 'I18N-KEY-ASYMMETRY' && e.message.includes('unusedKey')));
    assert.ok(report.errors.some((e) => e.rule === 'I18N-INLINE-MISSING' && e.message.includes('zh')));
    assert.ok(report.warnings.some((w) => w.rule === 'I18N-UNUSED-KEY' && w.message.includes('unusedKey')));
  } finally {
    await fs.rm(root, { recursive: true, force: true });
  }
});

test('3. Catches forbidden "Xoá" and spreadsheet-row "hàng" while allowing business nouns', async () => {
  const chrome = `
export interface ChromeMessages {
  readonly badTone: string;
  readonly badRow: string;
  readonly goodBusiness: string;
  readonly goodMultiBusiness: string;
}
export const VI_VN_MESSAGES: ChromeMessages = Object.freeze({
  badTone: 'Xoá dữ liệu',
  badRow: 'Chèn hàng phía trên',
  goodBusiness: 'Báo cáo kho hàng và đơn hàng của khách hàng',
  goodMultiBusiness: 'Nhập kho hàng và tổng số hàng hóa',
});
export const EN_US_MESSAGES: ChromeMessages = Object.freeze({
  badTone: 'Delete data',
  badRow: 'Insert row above',
  goodBusiness: 'Warehouse and customer order report',
  goodMultiBusiness: 'Warehouse intake and total goods',
});
export const ZH_CN_MESSAGES: ChromeMessages = Object.freeze({
  badTone: '删除数据',
  badRow: '在上方插入行',
  goodBusiness: '仓库与客户订单报表',
  goodMultiBusiness: '仓库入库与商品总数',
});
export function refAll(m: ChromeMessages) {
  return m.badTone + m.badRow + m.goodBusiness + m.goodMultiBusiness;
}
`;
  const root = await createFixtureRepo(chrome);
  try {
    const report = lintI18n({ rootDir: root });
    assert.equal(report.ok, false);
    assert.equal(report.errors.filter((e) => e.rule === 'VI-TONE-XOA').length, 1);
    assert.equal(report.errors.filter((e) => e.rule === 'VI-TERM-HANG').length, 1);
    assert.ok(report.errors.every((e) => !e.message.includes('goodBusiness')));
    assert.ok(report.errors.every((e) => !e.message.includes('goodMultiBusiness')));
  } finally {
    await fs.rm(root, { recursive: true, force: true });
  }
});

test('4. Finds texts that a language pack lacks or that are put together at run time', async () => {
  const root = await createFixtureRepo(
    '',
    `
export const SAME = { vi: 'Đóng', en: 'Close', zh: '关闭' };
export const LACKING = { vi: 'Mở', en: "Open 'it'", zh: '打开' };
export const count = (n) => ({ vi: \`\${n} ô\`, en: \`\${n} cells\`, zh: \`\${n}\` });
`,
  );
  try {
    const packs = path.join(root, 'packages', 'core', 'src', 'locales', 'packs');
    await fs.mkdir(packs, { recursive: true });
    await fs.writeFile(
      path.join(packs, 'de-de.ts'),
      "export const LOCALE_PACK: LocalePack = Object.freeze({ features: Object.freeze({ Close: 'Schließen' }) });",
      'utf8',
    );
    const found = lintI18n({ rootDir: root }).errors.filter((e) => !e.rule.startsWith('I18N-TABLE'));
    assert.deepEqual(found.map((e) => e.rule), ['I18N-INTERPOLATED', 'I18N-PACK-MISSING']);
    assert.match(found[1].message, /de-de does not translate "Open 'it'"/);
  } finally {
    await fs.rm(root, { recursive: true, force: true });
  }
});
