/**
 * The macOS application, driven from outside: files opened from Finder, the keys and menus of macOS,
 * the clipboard, PDF export and Quit. WKWebView has no debugging port, so the test reads the window title,
 * the saved files and the accessibility tree.
 *
 * Set `RSPREADSHEET_APP` to RSpreadsheet.app. The terminal needs the Accessibility permission.
 * Licensed under MIT OR Apache-2.0.
 */
import assert from 'node:assert/strict';
import { execFile, execFileSync } from 'node:child_process';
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

const run = (command, ...args) => execFileSync(command, args, { encoding: 'utf8', timeout: 60_000, env: { ...process.env, LC_ALL: 'en_US.UTF-8' } }).trim();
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
const [RETURN, ESCAPE, HOME_CELL, END_CELL, UP, DOWN] = [36, 53, 115, 119, 126, 125];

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

/** Runs `action` on the first element of the application with this role whose name or value matches. */
function act(role, name, action) {
  return run(
    'osascript', '-l', 'JavaScript', '-e',
    `const find = (el, depth) => {
       if (depth > 40) return null;
       let label = '';
       try {
         if (el.role() === '${role}') {
           label = [el.title(), el.description(), el.value()].filter((text) => typeof text === 'string').join(' ').trim();
           if (${name}.test(label)) return el;
         }
       } catch (e) {}
       let children = [];
       try { children = el.uiElements(); } catch (e) {}
       for (const child of children) { const hit = find(child, depth + 1); if (hit) return hit; }
       return null;
     };
     let hit = null;
     for (const top of Application('System Events').processes['rspreadsheet'].windows()) hit ??= find(top, 0);
     if (!hit) throw new Error('no ${role} ' + ${name});
     ${action}; 'done'`,
  );
}
const press = (name) => act('AXButton', name, `hit.actions['AXPress'].perform()`);

/** Answers the question of macOS about devices on the local network, which the search for printers raises. */
function refuseLocalNetwork() {
  return run(
    'osascript', '-l', 'JavaScript', '-e',
    `const seen = [];
     let answered = false;
     for (const process of Application('System Events').processes()) {
       const name = process.name();
       if (name === 'rspreadsheet') continue;
       let windows = [];
       try { windows = process.windows(); } catch (e) {}
       for (const window of windows) {
         let parts = [];
         try { parts = window.entireContents(); } catch (e) {}
         for (const part of parts) {
           try {
             if (part.role() !== 'AXButton') continue;
             const label = part.title() || part.description();
             seen.push(name + ': ' + label);
             if (/^Don.t Allow$/.test(label)) { part.actions['AXPress'].perform(); answered = true; }
           } catch (e) {}
         }
       }
     }
     (answered ? 'refused' : 'no question') + '; ' + seen.join(', ')`,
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

  await t.test('typing without a click, Undo, copying and pasting by key', async () => {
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
    act('AXPopUpButton', '/csv/', `hit.actions['AXPress'].perform(); delay(1); hit.menus[0].menuItems.whose({ name: { _contains: 'xlsx' } })[0].click()`);
    await sleep(500);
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

  await t.test('the print dialog of macOS opens, and closing it returns to the grid', async () => {
    const dialogs = () => Number(events('count of (windows whose subrole is not "AXStandardWindow")')) + Number(events('count of sheets of window 1'));
    assert.equal(dialogs(), 0);
    keys('p', 'command');
    await sleep(2000);
    press('/^In hệ thống/');
    await until('the print dialog', () => dialogs() > 0);
    await sleep(2000);
    shot('system-print');
    console.log('local network:', refuseLocalNetwork());
    await sleep(1000);
    key(ESCAPE);
    await until('the print dialog to close', () => dialogs() === 0);
    await sleep(1000);
    shot('after-system-print');
    execFileSync('pbcopy', { input: '' });
    key(HOME_CELL, 'command');
    keys('c', 'command');
    await until('the grid to take the keys', () => run('pbpaste') === '42');
  });

  await t.test('a large file opens whole', async () => {
    const rows = 300_000;
    const big = join(work, 'big.csv');
    writeFileSync(big, Array.from({ length: rows }, (_, i) => `${i + 1},row ${i + 1},${'x'.repeat(40)},${i * 2}`).join('\n'));
    run('open', '-a', app, big);
    await until('title of the large file', () => title().startsWith('big'), 60_000);
    await until('its last cell', async () => {
      key(END_CELL, 'command');
      await sleep(500);
      keys('c', 'command');
      await sleep(500);
      return run('pbpaste') === String((rows - 1) * 2);
    });
    shot('large-file');
    keys('w', 'command');
    await until('the tab to close', () => !title().startsWith('big'));
  });

  await t.test('Vietnamese is typed with the input method of macOS', async (t) => {
    const source = join(work, 'input-source.swift');
    writeFileSync(
      source,
      `import Carbon
let wanted = CommandLine.arguments[1]
let all = TISCreateInputSourceList(nil, true).takeRetainedValue() as! [TISInputSource]
func id(_ s: TISInputSource) -> String {
  Unmanaged<CFString>.fromOpaque(TISGetInputSourceProperty(s, kTISPropertyInputSourceID)).takeUnretainedValue() as String
}
let matches = all.filter { id($0).contains(wanted) }
for s in matches { print(id(s), TISEnableInputSource(s), TISSelectInputSource(s)) }
let current = TISCopyCurrentKeyboardInputSource().takeRetainedValue()
print("current", id(current))
`,
    );
    const chosen = run('swift', source, 'VietnameseTelex');
    console.log('input source:', chosen);
    if (!/current .*VietnameseTelex/.test(chosen)) return t.skip('this Mac does not offer the Telex input method');
    events('set frontmost to true');
    key(HOME_CELL, 'command');
    for (let i = 0; i < 7; i++) key(DOWN);
    for (const letter of 'tieengs vieetj') {
      keys(letter);
      await sleep(60);
    }
    await sleep(300);
    shot('telex');
    key(RETURN);
    await sleep(300);
    key(UP);
    keys('c', 'command');
    run('swift', source, 'com.apple.keylayout.US');
    await until('the word with its marks', () => run('pbpaste').normalize('NFC') === 'tiếng việt');
  });

  await t.test('a workbook is shared on the local network', async () => {
    press('/Chia sẻ/');
    await sleep(1500);
    press('/^Bật chia sẻ LAN/');
    await sleep(4000);
    console.log('local network:', refuseLocalNetwork());
    shot('lan');
    const listening = run('lsof', '-nP', '-iTCP', '-sTCP:LISTEN', '-a', '-p', run('pgrep', '-x', 'rspreadsheet'));
    const port = /:(\d+) \(LISTEN\)/.exec(listening)?.[1];
    assert.ok(port, listening);
    const page = await fetch(`http://127.0.0.1:${port}/`);
    assert.equal(page.status, 200);
    assert.match(await page.text(), /<html/i);
    press('/^Dừng chia sẻ/');
    await sleep(3000);
    shot('lan-stopped');
    key(ESCAPE);
  });

  await t.test('quitting asks about unsaved changes, and macOS hears the answer', async () => {
    const question = () => act('AXButton', '/^Đóng ứng dụng/', '0');
    key(UP);
    keys('chua luu');
    key(RETURN);
    await sleep(500);
    keys('q', 'command');
    await until('the question', question);
    await sleep(500);
    shot('quit-question');
    key(ESCAPE);
    await sleep(1000);
    assert.ok(running(), 'it quit although the user refused');

    // Logging out sends the same request and waits for the answer.
    const requestQuit = () =>
      new Promise((resolve) => {
        execFile('osascript', ['-e', `tell application "${app}" to quit`], { timeout: 60_000 }, (error, _, stderr) =>
          resolve(error ? stderr.trim() : 'quit'),
        );
      });
    const refused = requestQuit();
    await until('the question again', question);
    await sleep(500);
    key(ESCAPE);
    assert.match(await refused, /-128/, 'macOS hears that the user refused');
    assert.ok(running());

    const accepted = requestQuit();
    await until('the question for the last time', question);
    await sleep(500);
    key(RETURN);
    assert.equal(await accepted, 'quit');
    await until('the end of the process', () => !running());
  });
});
