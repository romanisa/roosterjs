// Shared output writer for run-demo.mjs and outlook/run-outlook.mjs.
import fs from 'fs';
import path from 'path';

const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

export const MODE_NAMES = { keep: 'Keep Source Formatting (Ctrl+V)', merge: 'Merge Formatting (paste option)', text: 'Text Only (paste option)', shift: 'Ctrl+Shift+V (text/plain only)' };
export const resultKey = r => (r.mode && r.mode != 'keep' ? `${r.id}__${r.mode}` : r.id);

export function logResult(r) {
    const fails = r.checks.filter(c => !c.pass);
    console.log(
        `${resultKey(r).padEnd(13)} ${r.fatal ? 'FATAL ' + r.fatal : `${r.checks.length - fails.length}/${r.checks.length} pass  ${r.pasteMs}ms  [${r.detectedSource}]`}` +
            (fails.length ? '\n   x ' + fails.map(c => c.name + (c.detail ? ` (${c.detail})` : '')).join('\n   x ') : '')
    );
}

export function writeOutputs(outDir, results, { title, target }) {
    fs.writeFileSync(path.join(outDir, 'results.json'), JSON.stringify(results, null, 2));
    const rows = results
        .map(
            r => `
<section id="${resultKey(r)}">
<h2>${r.id} · ${esc(MODE_NAMES[r.mode || 'keep'] || r.mode)} — ${esc(r.title)} <small>[${esc(r.source)} / ${esc(r.category)} / ${esc(r.origin)}]</small></h2>
${r.modeVia ? `<p>Mode applied via: ${esc(r.modeVia)}</p>` : ''}
<p>${r.fatal ? `<b class=x>FATAL: ${esc(r.fatal)}</b>` : `${r.summary.total - r.summary.failed}/${r.summary.total} checks pass · detected as <b>${esc(r.detectedSource)}</b> · paste ${r.pasteMs} ms · ${r.inputBytes}→${r.outputBytes} bytes`}</p>
<ul>${r.checks.map(c => `<li class="${c.pass ? 'ok' : 'x'}">${c.pass ? '✅' : '❌'} ${esc(c.name)} ${c.detail ? `<i>${esc(c.detail)}</i>` : ''}</li>`).join('')}</ul>
<div class=pair><figure><figcaption>Source (Word HTML rendered by Chromium)</figcaption><img src="shots/${r.id}-src.png"></figure>
<figure><figcaption>After paste (${esc(target)})</figcaption><img src="shots/${resultKey(r)}-out.png"></figure></div>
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
${modeTable(results)}
<nav>${results.map(r => `<a href="#${resultKey(r)}">${resultKey(r)}</a>${r.fatal ? '(FATAL)' : r.summary.failed ? `(${r.summary.failed}❌)` : '✅'}`).join(' ')}</nav>${rows}`
    );
    const tot = results.reduce((a, r) => a + r.checks.length, 0);
    const failed = results.reduce((a, r) => a + r.summary.failed, 0);
    console.log('\n' + modeTable(results, true));
    console.log(`\n${results.length} runs, ${tot - failed}/${tot} checks pass. Output: ${outDir}`);
}

/** Per paste mode: runs, runs with no failures, checks passed. */
export function modeTable(results, text) {
    const modes = [...new Set(results.map(r => r.mode || 'keep'))];
    const rows = modes.map(m => {
        const rs = results.filter(r => (r.mode || 'keep') == m);
        const tot = rs.reduce((a, r) => a + r.checks.length, 0);
        const failed = rs.reduce((a, r) => a + (r.summary?.failed ?? r.checks.filter(c => !c.pass).length), 0);
        return [MODE_NAMES[m] || m, rs.length, rs.filter(r => !r.fatal && !(r.summary?.failed)).length, `${tot - failed}/${tot}`];
    });
    if (text) return rows.map(r => `${r[0].padEnd(36)} runs ${r[1]}  clean ${r[2]}  checks ${r[3]}`).join('\n');
    return `<table border=1 cellpadding=4 style="border-collapse:collapse"><tr><th>Paste mode</th><th>Runs</th><th>Runs with no failures</th><th>Checks passed</th></tr>${rows.map(r => `<tr>${r.map(c => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</table>`;
}

/** Loads fixtures: the built-in corpus, or a JSON file of captures (array or {captures:[...]}) from clipboard-capture.html / recorder. */
export async function loadFixtures(file) {
    return addPlainText(await loadRaw(file));
}

// Word always puts text/plain (CF_UNICODETEXT) next to the HTML: one line per paragraph, CRLF, tab-separated table cells,
// list markers as text. Synthetic fixtures don't have it, so approximate it with Chromium's innerText of the Word HTML.
// Only Text-only / Ctrl+Shift+V pastes read it (and RoosterJS' Markdown auto-conversion); Keep Source / Merge use the HTML.
// Also records what the source visibly contains (srcFeatures), used by the paste-mode checks.
async function addPlainText(list) {
    const need = list.filter(f => f.html && (f.text == null || !f.srcFeatures));
    if (!need.length) return list;
    const { chromium } = await import('playwright');
    const browser = await chromium.launch();
    try {
        const page = await browser.newPage();
        await page.route(u => !u.href.startsWith('data:'), r => r.abort());
        for (const f of need) {
            await page.setContent(f.html, { waitUntil: 'domcontentloaded', timeout: 20000 });
            const info = await page.evaluate(() => {
                const b = document.body;
                const emph = { bold: false, italic: false, underline: false, strike: false };
                const w = document.createTreeWalker(b, NodeFilter.SHOW_TEXT);
                while (w.nextNode()) {
                    const el = w.currentNode.parentElement;
                    if (!w.currentNode.nodeValue.replace(/[\s\u00a0]/g, '') || !el.getClientRects().length) continue;
                    const s = getComputedStyle(el);
                    let deco = '';
                    for (let e = el; e && e != b.parentElement; e = e.parentElement) deco += ' ' + getComputedStyle(e).textDecorationLine;
                    if (parseInt(s.fontWeight) >= 600 && !el.closest('h1,h2,h3,h4,h5,h6')) emph.bold = true;
                    if (s.fontStyle == 'italic') emph.italic = true;
                    if (/underline/.test(deco) && !el.closest('a')) emph.underline = true;
                    if (/line-through/.test(deco)) emph.strike = true;
                }
                return {
                    text: b.innerText,
                    features: { ...emph, table: !!b.querySelector('table'), list: !!b.querySelector('li,[style*="mso-list:l"],[style*="mso-list: l"]'), image: !!b.querySelector('img') },
                };
            });
            if (f.text == null) {
                f.text = info.text.replace(/\r?\n/g, '\r\n');
                f.textOrigin = 'innerText approximation';
            }
            f.srcFeatures = info.features;
        }
    } finally {
        await browser.close();
    }
    return list;
}

async function loadRaw(file) {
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
        mode: c.mode || (c.types && !c.types.includes('text/html') ? 'shift' : undefined),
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
