// Runs the corpus inside a real Outlook compose body (OWA in Edge/Chrome, or Monarch/new Outlook via WebView2 CDP).
// It injects outlook/wph-outlook.js (no eval, CSP/Trusted-Types safe), runs each fixture, screenshots the body and
// writes results.json + gallery.html in the same format as run-demo.mjs (so tools/compare.mjs can diff them).
//
//   OWA:     msedge --remote-debugging-port=9222 --user-data-dir=%TEMP%\owa-prof   -> sign in, click "New mail"
//   Monarch: set WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS=--remote-debugging-port=9222, start olk.exe, open a new mail
//            (pop the compose out into its own window if it is not found in the main page)
//   node outlook/run-outlook.mjs --cdp http://localhost:9222 [--page outlook] [--only WD-01,WD-08] [--out results-owa]
//        [--modes keep,merge,text,shift] (default all) [--option-label-text "Keep text only"] [--option-label-merge "Merge formatting"]
//   Self-test against the RoosterJS demo with CSP enforced: node outlook/run-outlook.mjs --launch http://localhost:8765/index.html
import { chromium } from 'playwright';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { execFileSync } from 'child_process';
import { logResult, writeOutputs, screenshotSource, loadFixtures, resultKey } from '../lib/gallery.mjs';

const dir = path.dirname(fileURLToPath(import.meta.url));
const arg = (n, d) => {
    const i = process.argv.indexOf('--' + n);
    return i > 0 ? process.argv[i + 1] : d;
};
const has = n => process.argv.includes('--' + n);
const cdp = arg('cdp');
const launchUrl = arg('launch');
const pageMatch = new RegExp(arg('page', 'outlook|office|live\\.com|localhost'), 'i');
const selector = arg('selector', '');
const only = arg('only', '');
const MODES = arg('modes', 'keep,merge,text,shift').split(',');
const optionLabels = { text: arg('option-label-text'), merge: arg('option-label-merge') };
const outDir = path.resolve(arg('out', path.join(dir, '..', 'results-outlook')));
const label = arg('label', cdp ? 'Outlook (CDP)' : `launched ${launchUrl}`);
if (!cdp && !launchUrl) throw new Error('Pass --cdp http://localhost:9222 or --launch <url>');

const bundlePath = path.join(dir, 'wph-outlook.js');
execFileSync(process.execPath, [path.join(dir, 'build-bundle.mjs'), ...(arg('fixtures') ? ['--fixtures', arg('fixtures')] : [])], { stdio: 'inherit' });
const bundle = fs.readFileSync(bundlePath, 'utf8');
const shotDir = path.join(outDir, 'shots');
fs.mkdirSync(shotDir, { recursive: true });

let browser, page;
if (cdp) {
    browser = await chromium.connectOverCDP(cdp);
    const pages = browser.contexts().flatMap(c => c.pages());
    console.log('Pages:\n  ' + pages.map(p => p.url()).join('\n  '));
    // Prefer a page that actually has a compose body.
    for (const p of pages.filter(p => pageMatch.test(p.url()))) {
        if (await p.$(selector || 'div[contenteditable="true"]').catch(() => null)) {
            page = p;
            break;
        }
    }
    if (!page) throw new Error('No page with a contenteditable compose body found. Open "New mail" first (or pass --page/--selector).');
} else {
    browser = await chromium.launch();
    page = await (await browser.newContext({ viewport: { width: 1400, height: 1000 } })).newPage(); // CSP NOT bypassed on purpose
    await page.goto(launchUrl, { waitUntil: 'load' });
}
console.log('Using page: ' + page.url());
await page.evaluate(bundle);
const envInfo = await page.evaluate(() => window.__wpo.env());
console.log(envInfo);

const fixtures = (await loadFixtures(arg('fixtures'))).filter(f => !only || only.split(',').includes(f.id));
const results = [];
const refBrowser = has('no-source-shots') ? null : await chromium.launch().catch(() => null);
const refCtx = refBrowser && (await refBrowser.newContext());
for (const mode of MODES) {
  for (const f of fixtures) {
    const errors = [];
    const onErr = e => errors.push(e.message);
    page.on('pageerror', onErr);
    let r;
    try {
        r = await page.evaluate(([id, sel, mode, optionLabel]) => window.__wpo.runOne(id, { selector: sel || undefined, mode, optionLabel }), [f.id, selector, mode, optionLabels[mode] || undefined]);
        await page.evaluate(() => document.querySelectorAll('.ms-Layer').forEach(e => (e.style.display = 'none'))); // paste-options callout
        const ed = await page.evaluateHandle(sel => (sel ? document.querySelector(sel) : window.__wph.findEditor()), selector);
        await ed.asElement().screenshot({ path: path.join(shotDir, `${resultKey({ id: f.id, mode })}-out.png`) }).catch(e => (r.shotError = e.message));
    } catch (e) {
        r = { id: f.id, mode, fatal: e.message.split('\n')[0], checks: [] };
    }
    page.off('pageerror', onErr);
    r.consoleErrors = errors;
    r.summary ??= { total: r.checks.length, failed: r.checks.filter(c => !c.pass).length };
    Object.assign(r, { source: f.source, category: f.category, title: f.title, origin: f.origin });
    if (refCtx && mode == MODES[0]) await screenshotSource(refCtx, f, path.join(shotDir, `${f.id}-src.png`), 760).catch(e => (r.refError = e.message));
    results.push(r);
    logResult(r);
  }
}
if (!has('keep-last')) await page.evaluate(() => window.__wpo.clear()).catch(() => {});
await refBrowser?.close();
if (!cdp) await browser.close();
else await browser.close().catch(() => {}); // disconnects; does not close the user's Edge/Outlook
fs.writeFileSync(path.join(outDir, 'env.json'), JSON.stringify(envInfo, null, 2));
writeOutputs(outDir, results, { title: `Word → ${label} paste gallery`, target: label });
