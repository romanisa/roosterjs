// Runs fixtures against the RoosterJS demo (paste via synthetic ClipboardEvent) and writes results.json + gallery.html.
// Usage: node run-demo.mjs [--url http://localhost:8765/index.html] [--only WD-01,WO-03] [--fixtures captures.json] [--out results]
import { chromium } from 'playwright';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { loadFixtures, logResult, writeOutputs, screenshotSource } from './lib/gallery.mjs';

const dir = path.dirname(fileURLToPath(import.meta.url));
const arg = (n, d) => {
    const i = process.argv.indexOf('--' + n);
    return i > 0 ? process.argv[i + 1] : d;
};
const URL_ = arg('url', 'http://localhost:8765/index.html');
const only = arg('only', '');
const outDir = path.resolve(arg('out', path.join(dir, 'results')));
const shotDir = path.join(outDir, 'shots');
fs.mkdirSync(shotDir, { recursive: true });
const harness = fs.readFileSync(path.join(dir, 'harness/harness.js'), 'utf8');
const EDITOR = '#RoosterJsContentDiv';
const WIDTH = 760;

const list = (await loadFixtures(arg('fixtures'))).filter(f => !only || only.split(',').includes(f.id));
const browser = await chromium.launch();
// bypassCSP: the demo enforces Trusted Types; the harness needs DOMParser for source analysis.
const ctx = await browser.newContext({ viewport: { width: 1400, height: 1000 }, bypassCSP: true });
await ctx.route(u => !u.href.startsWith('http://localhost') && !u.href.startsWith('data:') && !u.href.startsWith('blob:'), r => r.abort());

const results = [];
for (const f of list) {
    const fx = { id: f.id, html: f.html, text: f.text, rtf: f.rtf, imageB64: f.imageB64, checks: f.checks };
    const page = await ctx.newPage();
    const consoleErrors = [];
    page.on('pageerror', e => consoleErrors.push(e.message));
    page.on('console', m => m.type() == 'error' && !/Failed to load resource|ERR_FAILED/.test(m.text()) && consoleErrors.push(m.text()));
    let r;
    try {
        await page.goto(URL_, { waitUntil: 'load' });
        await page.waitForSelector(EDITOR, { timeout: 15000 });
        // Fixed editor width; let it grow so screenshots include everything.
        await page.addStyleTag({ content: `${EDITOR}{position:relative!important;inset:auto!important;width:${WIDTH}px!important;max-width:${WIDTH}px!important;height:auto!important;min-height:200px;overflow:visible!important;flex:none!important}` });
        await page.evaluate(sel => {
            const ed = document.querySelector(sel);
            for (let e = ed.parentElement; e && e != document.body; e = e.parentElement) {
                e.style.overflow = 'visible';
                e.style.height = 'auto';
                e.style.maxHeight = 'none';
            }
        }, EDITOR);
        // Clear the demo's sample content through the editor so its content model stays in sync.
        await page.click(EDITOR);
        await page.keyboard.press('Control+A');
        await page.keyboard.press('Delete');
        await page.addScriptTag({ content: harness });
        r = await page.evaluate(([fx, sel]) => window.__wph.run(fx, document.querySelector(sel)), [fx, EDITOR]);
        await page.addStyleTag({ content: '.ms-Layer{display:none!important}' }); // paste-options callout
        await (await page.$(EDITOR)).screenshot({ path: path.join(shotDir, `${f.id}-out.png`) }).catch(e => (r.shotError = e.message));
    } catch (e) {
        r = { id: f.id, fatal: e.message.split('\n')[0], checks: [] };
    }
    r.consoleErrors = consoleErrors;
    await page.close();
    await screenshotSource(ctx, fx, path.join(shotDir, `${f.id}-src.png`), WIDTH).catch(e => (r.refError = e.message));

    Object.assign(r, { source: f.source, category: f.category, title: f.title, origin: f.origin });
    r.summary = { total: r.checks.length, failed: r.checks.filter(c => !c.pass).length };
    results.push(r);
    logResult(r);
}
await browser.close();
writeOutputs(outDir, results, { title: 'Word → RoosterJS demo paste gallery', target: `RoosterJS demo ${URL_}` });
