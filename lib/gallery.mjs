// Shared output writer for run-demo.mjs and outlook/run-outlook.mjs.
import fs from 'fs';
import path from 'path';

const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

export function logResult(r) {
    const fails = r.checks.filter(c => !c.pass);
    console.log(
        `${r.id.padEnd(6)} ${r.fatal ? 'FATAL ' + r.fatal : `${r.checks.length - fails.length}/${r.checks.length} pass  ${r.pasteMs}ms  [${r.detectedSource}]`}` +
            (fails.length ? '\n   x ' + fails.map(c => c.name + (c.detail ? ` (${c.detail})` : '')).join('\n   x ') : '')
    );
}

export function writeOutputs(outDir, results, { title, target }) {
    fs.writeFileSync(path.join(outDir, 'results.json'), JSON.stringify(results, null, 2));
    const rows = results
        .map(
            r => `
<section id="${r.id}">
<h2>${r.id} — ${esc(r.title)} <small>[${esc(r.source)} / ${esc(r.category)} / ${esc(r.origin)}]</small></h2>
<p>${r.fatal ? `<b class=x>FATAL: ${esc(r.fatal)}</b>` : `${r.summary.total - r.summary.failed}/${r.summary.total} checks pass · detected as <b>${esc(r.detectedSource)}</b> · paste ${r.pasteMs} ms · ${r.inputBytes}→${r.outputBytes} bytes`}</p>
<ul>${r.checks.map(c => `<li class="${c.pass ? 'ok' : 'x'}">${c.pass ? '✅' : '❌'} ${esc(c.name)} ${c.detail ? `<i>${esc(c.detail)}</i>` : ''}</li>`).join('')}</ul>
<div class=pair><figure><figcaption>Source (Word HTML rendered by Chromium)</figcaption><img src="shots/${r.id}-src.png"></figure>
<figure><figcaption>After paste (${esc(target)})</figcaption><img src="shots/${r.id}-out.png"></figure></div>
<details><summary>Output HTML</summary><pre>${esc(r.outputHtml)}</pre></details>
</section>`
        )
        .join('\n');
    fs.writeFileSync(
        path.join(outDir, 'gallery.html'),
        `<!doctype html><meta charset=utf-8><title>${esc(title)}</title>
<style>body{font:14px Segoe UI,Arial;margin:20px}section{border-top:2px solid #ccc;padding:8px 0}.pair{display:flex;gap:16px;align-items:flex-start}
figure{margin:0;border:1px solid #ddd;max-width:50%}figure img{max-width:100%}.ok{color:#176b2c}.x{color:#b00020}pre{white-space:pre-wrap;font-size:11px;max-height:400px;overflow:auto;background:#f6f6f6}</style>
<h1>${esc(title)}</h1><p>${new Date().toISOString()} · ${esc(target)}</p>
<nav>${results.map(r => `<a href="#${r.id}">${r.id}</a>${r.fatal ? '(FATAL)' : r.summary.failed ? `(${r.summary.failed}❌)` : '✅'}`).join(' ')}</nav>${rows}`
    );
    const tot = results.reduce((a, r) => a + r.checks.length, 0);
    const failed = results.reduce((a, r) => a + r.summary.failed, 0);
    console.log(`\n${results.length} fixtures, ${tot - failed}/${tot} checks pass. Output: ${outDir}`);
}

/** Loads fixtures: the built-in corpus, or a JSON file of captures (array or {captures:[...]}) from clipboard-capture.html / recorder. */
export async function loadFixtures(file) {
    if (!file) {
        const m = await import('../fixtures/corpus.mjs');
        return m.default.map(f => ({
            ...f,
            html: (f.html || '').replace(/__PNG__/g, m.SAMPLE_PNG_B64),
            imageB64: f.withImage ? m.SAMPLE_PNG_B64 : undefined,
        }));
    }
    const d = JSON.parse(fs.readFileSync(file, 'utf8'));
    const arr = Array.isArray(d) ? d : d.captures;
    return arr.map((c, i) => ({
        id: c.id || `CAP-${String(i + 1).padStart(2, '0')}`,
        source: c.source || 'captured',
        category: c.category || 'captured',
        title: c.title || c.note || 'Captured clipboard payload',
        origin: c.origin || 'real (user capture)',
        html: c.html ?? c.rawHtml ?? '',
        text: c.text,
        rtf: c.rtf,
        imageB64: c.imageB64 || (c.images && c.images[0] && c.images[0].b64),
        checks: c.checks || [],
    }));
}

/** Screenshot the Word source HTML rendered on its own, for side-by-side comparison. */
export async function screenshotSource(ctx, fx, file, width) {
    const ref = await ctx.newPage();
    try {
        await ref.setViewportSize({ width: width + 40, height: 600 });
        await ref.setContent(fx.html || `<pre>${esc(fx.text || '')}</pre>`, { waitUntil: 'load', timeout: 10000 });
        await ref.screenshot({ path: file, fullPage: true });
    } finally {
        await ref.close();
    }
}
