/** Commands that load on demand: the first use, later uses, and a load that fails. */

import test from 'node:test';
import assert from 'node:assert/strict';
import * as extras from '../dist/extras.js';
import { setExtrasLoader, withExtras } from '../dist/lazy-extras.js';

const settle = () => new Promise((resolve) => setImmediate(resolve));
const host = () => {
  const told = [];
  return { told, say: (text) => text.en, notify: (text) => told.push(text) };
};

test('a command waits for the extras once, then runs at once', async () => {
  let loads = 0;
  setExtrasLoader(async () => {
    loads += 1;
    return extras;
  });
  const got = [];
  withExtras(host(), (x) => got.push(x));
  assert.equal(got.length, 0);
  await settle();
  assert.deepEqual(got, [extras]);
  withExtras(host(), (x) => got.push(x));
  assert.equal(got.length, 2);
  assert.equal(loads, 1);
});

test('a failed load is told to the user and tried again', async () => {
  let online = false;
  setExtrasLoader(async () => {
    if (!online) throw new TypeError('Failed to fetch');
    return extras;
  });
  const h = host();
  let ran = 0;
  withExtras(h, () => (ran += 1));
  await settle();
  assert.equal(ran, 0);
  assert.match(h.told[0], /could not be loaded/);
  online = true;
  withExtras(h, () => (ran += 1));
  await settle();
  assert.equal(ran, 1);
  assert.equal(h.told.length, 1);
});

test('Escape calls off a command that is still loading, and nothing else', async () => {
  setExtrasLoader(async () => extras);
  const page = new EventTarget();
  globalThis.document = page;
  try {
    const ran = [];
    withExtras(host(), () => ran.push('command'));
    withExtras(host(), () => ran.push('kept'), true);
    page.dispatchEvent(Object.assign(new Event('keydown'), { key: 'Escape' }));
    await settle();
    assert.deepEqual(ran, ['kept']);
  } finally {
    delete globalThis.document;
  }
});
