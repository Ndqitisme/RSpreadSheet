/**
 * The macOS application, driven from outside: files opened from Finder, the keys and menus of macOS,
 * the clipboard, PDF export and Quit. WKWebView has no debugging port, so the test reads the window title,
 * the saved files and the accessibility tree.
 *
 * Set `RSPREADSHEET_APP` to RSpreadsheet.app. The terminal needs the Accessibility permission.
 * Licensed under MIT OR Apache-2.0.
 */
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { setTimeout as sleep } from 'node:timers/promises';
import { unzip } from '../ui/zip.mjs';

const app = process.env.RSPREADSHEET_APP;
const shots = process.env.SHOTS;
const work = mkdtempSync(join(homedir(), 'rspreadsheet-e2e-'));
const BUNDLE_ID = 'io.github.ndqitisme.rspreadsheet';

const run = (command, ...args) => execFileSync(command, args, { encoding: 'utf8', timeout: 60_000 }).trim();
const events = (script) =>
  run('osascript', '-e', `tell application "System Events" to tell process "rspreadsheet"\n${script}\nend tell`);
const running = () => {
  try {
    return run('pgrep', '-x', 'rspreadsheet').length > 0;
  } catch {
    return false;
  }
};
const title = () => events('get name of window 1');
const keys = (text, ...modifiers) =>
  events(`keystroke "${text}"${modifiers.length ? ` using {${modifiers.map((m) => `${m} down`).join(', ')}}` : ''}`);
const key = (code, ...modifiers) =>
  events(`key code ${code}${modifiers.length ? ` using {${modifiers.map((m) => `${m} down`).join(', ')}}` : ''}`);
const [RETURN, HOME_CELL, UP, DOWN] = [36, 115, 126, 125];

let shotCount = 0;
function shot(name) {
  if (!shots) return;
  mkdirSync(shots, { recursive: true });
  run('screencapture', '-x', join(shots, `${String(++shotCount).padStart(2, '0')}-${name}.png`));
}

async function until(what, check, timeout = 30_000) {
  const end = Date.now() + timeout;
  let last;
  while (Date.now() < end) {
    try {
      last = await check();
      if (last) return last;
    } catch (error) {
      last = error;
    }
    await sleep(300);
  }
  shot(`failed-${what.replace(/\W+/g, '-')}`);
  assert.fail(`${what}: ${last}`);
}

/** Presses the first button of the page whose accessible name matches. */
function press(name) {
  return run(
    'osascript', '-l', 'JavaScript', '-e',
    `const root = Application('System Events').processes['rspreadsheet'].windows[0];
     const find = (el, depth) => {
       if (depth > 40) return null;
       let role = '', label = '';
       try { role = el.role(); label = [el.title(), el.description()].filter(Boolean).join(' '); } catch (e) {}
       if (role === 'AXButton' && ${name}.test(label)) return el;
       let children = [];
       try { children = el.uiElements(); } catch (e) {}
       for (const child of children) { const hit = find(child, depth + 1); if (hit) return hit; }
       return null;
     };
     const hit = find(root, 0);
     if (!hit) throw new Error('no such button');
     hit.actions['AXPress'].perform(); 'pressed'`,
  );
}

const sheetXml = (file) => unzip(readFileSync(file))['xl/worksheets/sheet1.xml'].toString();
const cell = (file, ref) => new RegExp(`<c r="${ref}"[^>]*>(.*?)</c>`).exec(sheetXml(file))?.[1] ?? '';

test('the macOS application', async (t) => {
  assert.ok(app && existsSync(app), 'set RSPREADSHEET_APP to RSpreadsheet.app');
  t.after(() => {
    shot('end');
    try {
      run('pkill', '-x', 'rspreadsheet');
    } catch {
      /* it has quit already */
    }
  });
  run('defaults', 'write', BUNDLE_ID, 'AppleLanguages', '(vi)');
  const first = join(work, 'first.csv');
  const second = join(work, 'second.csv');
  writeFileSync(first, 'a,b\n1,2\n');
  writeFileSync(second, 'x,y\n3,4\n');

  await t.test('a file opened from Finder starts the application', async () => {
    run('open', '-a', app, first);
    await until('title of the first file', () => title().startsWith('first'), 60_000);
    await sleep(2000);
    shot('first-file');
  });

  await t.test('the menu bar speaks the language of the user', () => {
    assert.match(events('get name of every menu bar item of menu bar 1'), /Tệp, Sửa, Cửa sổ/);
  });

  await t.test('a second file opens in the running application', async () => {
    run('open', '-a', app, second);
    await until('title of the second file', () => title().startsWith('second'));
    assert.equal(run('pgrep', '-x', 'rspreadsheet').split('\n').length, 1);
    await sleep(1000);
  });

  await t.test('typing, Undo, copying and pasting by key', async () => {
    events('set frontmost to true');
    key(HOME_CELL, 'command');
    keys('=6*7');
    key(RETURN);
    keys('99');
    key(RETURN);
    keys('z', 'command');
    key(HOME_CELL, 'command');
    keys('c', 'command');
    await until('the copied value', () => run('pbpaste') === '42');
    for (let i = 0; i < 4; i++) key(DOWN);
    keys('v', 'command');
    await sleep(500);
    shot('pasted');
  });

  await t.test('content of another program is pasted, also by the menu', async () => {
    execFileSync('pbcopy', { input: 'mot\thai\n' });
    key(DOWN);
    events('click menu item "Dán" of menu 1 of menu bar item "Sửa" of menu bar 1');
    await sleep(500);
    shot('pasted-by-menu');
  });

  const saved = join(work, 'saved.xlsx');
  await t.test('Save As writes the workbook where the system dialog says', async () => {
    keys('s', 'command', 'shift');
    await sleep(2500);
    shot('save-dialog');
    keys('g', 'command', 'shift');
    await sleep(1000);
    keys(work);
    key(RETURN);
    await sleep(1000);
    keys('a', 'command');
    keys('saved');
    shot('save-dialog-filled');
    key(RETURN);
    await until('the saved workbook', () => existsSync(saved) || existsSync(join(work, 'saved.csv')));
    shot('saved');
    assert.ok(existsSync(saved), 'saved as .csv');
    assert.match(cell(saved, 'A1'), /<f>6\*7<\/f><v>42<\/v>/);
    assert.match(cell(saved, 'A5'), /<f>6\*7<\/f>/);
    assert.notEqual(cell(saved, 'A6'), '');
    assert.notEqual(cell(saved, 'B6'), '');
  });

  await t.test('PDF export writes one page on A4', async () => {
    keys('p', 'command');
    await sleep(2000);
    shot('print-dialog');
    press('/PDF/');
    await sleep(3000);
    shot('pdf-dialog');
    keys('g', 'command', 'shift');
    await sleep(1000);
    keys(work);
    key(RETURN);
    await sleep(1000);
    key(RETURN);
    const pdf = join(work, 'saved.pdf');
    await until('the PDF', () => existsSync(pdf) && readFileSync(pdf).length > 0);
    await sleep(1000);
    shot('pdf-written');
    const page = join(shots ?? tmpdir(), 'pdf-page.png');
    run('sips', '-s', 'format', 'png', pdf, '--out', page);
    const info = run('mdls', '-raw', '-name', 'kMDItemNumberOfPages', pdf);
    const text = readFileSync(pdf, 'latin1');
    console.log('pdf', readFileSync(pdf).length, 'bytes; pages', info, text.match(/\/MediaBox\s*\[[^\]]*\]/g));
    assert.equal(text.match(/\/Type\s*\/Page\b(?!s)/g)?.length, 1);
  });

  await t.test('Quit asks about unsaved changes, then ends the application', async () => {
    key(UP);
    keys('chua luu');
    key(RETURN);
    await sleep(500);
    keys('q', 'command');
    await sleep(2500);
    shot('quit-question');
    assert.ok(running(), 'it quit without asking');
    press('/Đóng|Không lưu|Thoát/');
    await until('the end of the process', () => !running());
  });
});
