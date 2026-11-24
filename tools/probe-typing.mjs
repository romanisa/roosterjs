import { chromium } from 'playwright';
import fs from 'fs';
import fixtures, { SAMPLE_PNG_B64 } from '../fixtures/corpus.mjs';
const harness = fs.readFileSync(new URL('../harness/harness.js', import.meta.url), 'utf8');
const b = await chromium.launch();
const ctx = await b.newContext({ bypassCSP: true });
await ctx.route(u => !u.href.startsWith('http://localhost'), r => r.abort());
async function paste(id) {
  const p = await ctx.newPage();
  await p.goto('http://localhost:8765/index.html', { waitUntil: 'load' });
  await p.click('#RoosterJsContentDiv'); await p.keyboard.press('Control+A'); await p.keyboard.press('Delete');
  await p.addScriptTag({ content: harness });
  const f = fixtures.find(x => x.id == id);
  await p.evaluate(fx => window.__wph.run(fx), { id, html: f.html.replace(/__PNG__/g, SAMPLE_PNG_B64), text: f.text });
  return p;
}
async function caretAfter(p, str) {
  await p.evaluate(str => {
    const w = document.createTreeWalker(document.querySelector('#RoosterJsContentDiv'), NodeFilter.SHOW_TEXT);
    while (w.nextNode()) if (w.currentNode.nodeValue.includes(str)) { const r = document.createRange(); const i = w.currentNode.nodeValue.indexOf(str) + str.length; r.setStart(w.currentNode, i); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); return; }
  }, str);
}
const fontOf = (p, str) => p.evaluate(str => { const w = document.createTreeWalker(document.querySelector('#RoosterJsContentDiv'), NodeFilter.SHOW_TEXT); while (w.nextNode()) if (w.currentNode.nodeValue.includes(str)) { const e = w.currentNode.parentElement; return { font: getComputedStyle(e).fontFamily, size: getComputedStyle(e).fontSize, html: e.closest('li,p,div').outerHTML.slice(0, 400) }; } return null; }, str);
for (const [id, anchor] of [['WD-04', 'Bullet three'], ['WD-09', 'CheckBullet item'], ['WD-04', 'Before list']]) {
  const p = await paste(id);
  await caretAfter(p, anchor);
  await p.keyboard.press('End');
  await p.keyboard.press('Enter');
  await p.keyboard.type('Typedzz');
  console.log(id, 'after', JSON.stringify(anchor), '->', JSON.stringify(await fontOf(p, 'Typedzz')));
  await p.close();
}
await b.close();
