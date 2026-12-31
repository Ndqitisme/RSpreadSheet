// TEMPORARY: pictures of the logo in the real app. Removed before review.
import { execFileSync } from 'node:child_process';
import { readFileSync, existsSync } from 'node:fs';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { dataDir, startApp } from './app.mjs';
const exe = fileURLToPath(new URL('../../target/debug/rspreadsheet.exe', import.meta.url));
const dump = (name, buf) => {
  console.log(`SHOT-BEGIN ${name}`);
  for (const line of buf.toString('base64').match(/.{1,4000}/g)) console.log(`SHOT ${line}`);
  console.log(`SHOT-END ${name}`);
};
const screen = (name) => {
  const out = `${process.cwd()}\\${name}.png`;
  execFileSync('powershell', ['-NoProfile', '-Command', `Add-Type -AssemblyName System.Windows.Forms,System.Drawing; $b=[System.Windows.Forms.Screen]::PrimaryScreen.Bounds; $m=New-Object System.Drawing.Bitmap $b.Width,$b.Height; $g=[System.Drawing.Graphics]::FromImage($m); $g.CopyFromScreen(0,0,0,0,$m.Size); $m.Save('${out}')`]);
  if (existsSync(out)) dump(name, readFileSync(out));
};
test('logo pictures', async (t) => {
  const s = await startApp(t, `"${exe}"`, dataDir('tmp-logo'), { stayOnStartScreen: true });
  await s.page.waitForTimeout(1500);
  for (const mode of ['light', 'dark']) {
    if (mode === 'dark') await s.page.locator('#btn-toggle-theme').click();
    await s.page.waitForTimeout(700);
    dump(`app-${mode}`, await s.page.screenshot({ type: 'jpeg', quality: 88 }));
    await s.page.evaluate(() => { const l = document.querySelector('.rs-brand-mark svg'); document.documentElement.style.zoom = ''; return l.getBoundingClientRect().width; });
    dump(`bar-${mode}`, await s.page.screenshot({ clip: { x: 0, y: 0, width: 420, height: 60 } }));
    screen(`screen-${mode}`);
  }
  await s.page.evaluate(() => document.getElementById('rs-donate-dialog').showModal());
  dump('about-title', await s.page.locator('#rs-donate-dialog .rs-donate-title-wrap').screenshot());
  const ico = `${process.cwd()}\\exe-icon.png`;
  execFileSync('powershell', ['-NoProfile', '-Command', `Add-Type -AssemblyName System.Drawing; [System.Drawing.Icon]::ExtractAssociatedIcon('${exe}').ToBitmap().Save('${ico}')`]);
  dump('exe-icon', readFileSync(ico));
});
