/** The WinForms control in a running application. Licensed under MIT OR Apache-2.0. */
import assert from 'node:assert/strict';
import { execSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { dataDir, startApp } from './app.mjs';

const host = fileURLToPath(new URL('./host/', import.meta.url));

test('the control from C# and from the keyboard', async (t) => {
  execSync('dotnet build -c Release --nologo -v q', { cwd: host });
  const data = dataDir('winforms');
  const s = await startApp(t, `"${host}bin/Release/net10.0-windows/host.exe" "${data}"`, data);
  const log = () => {
    try {
      return readFileSync(`${data}/log.jsonl`, 'utf8').trim().split('\n').map((line) => JSON.parse(line));
    } catch {
      return [];
    }
  };
  for (let i = 0; i < 100 && !log().some((e) => e.name === 'ready' || e.name === 'exception'); i++) {
    await s.page.waitForTimeout(200);
  }
  const entries = log();
  const value = (name) => entries.find((e) => e.name === name)?.value;
  assert.equal(value('exception'), undefined);
  assert.equal(value('error'), undefined);
  assert.equal(value('formula'), '42');
  assert.equal(value('reopened'), '=SUM(A1:A1)*2');
  assert.deepEqual([value('undo'), value('undone'), value('pdf'), value('ready')], [true, '', true, true]);
  assert.equal(readFileSync(`${data}/out.pdf`).subarray(0, 5).toString(), '%PDF-');
  assert.deepEqual(
    entries.filter((e) => e.name === 'changed').map((e) => e.value),
    ['cell-input', 'cell-input', 'load', 'cell-input', 'undo'],
    'every change is reported once',
  );

  await s.click(0, 0);
  await s.type('50');
  assert.equal(await s.show(1, 0), '100');
  await s.select(0, 0, 1, 0);
  await s.keys.press('Control+c');
  await s.click(0, 2);
  assert.equal(log().filter((e) => e.name === 'changed').length, 6);
  await s.select(1, 2, 2, 3);
  await s.settle();
  assert.deepEqual(
    log().filter((e) => e.name === 'selected').slice(-3).map((e) => e.value),
    ['C1', 'C2', 'C2:D3'],
  );

  await s.call('setHyperlink', 0, 0, 2, { target: 'https://example.com/' });
  await s.keys.down('Control');
  await s.click(0, 2);
  await s.keys.up('Control');
  await s.page.waitForTimeout(300);
  assert.deepEqual(log().filter((e) => e.name === 'link').map((e) => e.value), ['https://example.com/']);
  assert.equal(log().find((e) => e.name === 'error'), undefined);
});
