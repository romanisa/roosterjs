// Can navigator.clipboard.write + real Ctrl+V deliver Word CF_HTML intact (meta/style) to the paste handler?
import { chromium } from 'playwright';
import fixtures from '../fixtures/corpus.mjs';
const f = fixtures.find(x => x.id == 'WD-08');
const b = await chromium.launch();
const ctx = await b.newContext({ bypassCSP: true, permissions: ['clipboard-read', 'clipboard-write'] });
await ctx.route(u => !u.href.startsWith('http://localhost'), r => r.abort());
const p = await ctx.newPage(); await p.goto('http://localhost:8765/index.html', { waitUntil: 'load' });
await p.click('#RoosterJsContentDiv'); await p.keyboard.press('Control+A'); await p.keyboard.press('Delete');
await p.evaluate(() => document.addEventListener('paste', e => { window.__got = { types: [...e.clipboardData.types], html: e.clipboardData.getData('text/html') }; }, true));
for (const mode of ['default', 'unsanitized']) {
  const res = await p.evaluate(async ([html, mode]) => {
    try {
      const item = new ClipboardItem({ 'text/html': new Blob([html], { type: 'text/html' }), 'text/plain': new Blob(['x'], { type: 'text/plain' }) });
      await navigator.clipboard.write([item]);
      return 'ok';
    } catch (e) { return 'ERR ' + e.message; }
  }, [f.html, mode]);
  await p.click('#RoosterJsContentDiv'); await p.keyboard.press('Control+V'); await p.waitForTimeout(600);
  const got = await p.evaluate(() => window.__got);
  console.log(mode, res, got && { types: got.types, len: got.html.length, srcLen: 0, hasXmlnsW: /xmlns:w=/.test(got.html), hasStyle: /<style/i.test(got.html), hasMsoList: /mso-list:l/.test(got.html), hasStartFragment: /StartFragment/.test(got.html) });
  break;
}
console.log('source len', f.html.length);
await b.close();
