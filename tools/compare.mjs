// Attribution diff: RoosterJS demo vs Outlook.
//   node tools/compare.mjs results/results.json results-owa/results.json [--out compare-owa]
//     -> per-check matrix per paste mode (keep / merge / text / shift):
//        fails in both = RoosterJS (library); fails only in Outlook = Outlook integration;
//        fails only in demo = Outlook already mitigates (or environment difference).
//   node tools/compare.mjs results-replay/results.json outlook-recordings.json [--out compare-rec]
//     -> for real-paste recordings: renders the Outlook body next to the demo replay of the same clipboard payload
//        and diffs structural counts (lists, tables, images, formatting).
import fs from 'fs';
import path from 'path';

const [demoFile, olFile] = process.argv.slice(2).filter(a => !a.startsWith('--'));
const oi = process.argv.indexOf('--out');
const outDir = path.resolve(oi > 0 ? process.argv[oi + 1] : 'compare');
fs.mkdirSync(outDir, { recursive: true });
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const demo = JSON.parse(fs.readFileSync(demoFile, 'utf8'));
const olRaw = JSON.parse(fs.readFileSync(olFile, 'utf8'));
const ol = Array.isArray(olRaw) ? olRaw : olRaw.captures;

const STRUCT = { li: /<li\b/gi, 'ol/ul': /<(ol|ul)\b/gi, table: /<table\b/gi, td: /<t[dh]\b/gi, img: /<img\b/gi, 'img file:///': /<img[^>]+src="file:/gi, 'b/strong': /<(b|strong)\b|font-weight:\s*(bold|[6-9]00)/gi, 'i/em': /<(i|em)\b|font-style:\s*italic/gi, underline: /<u\b|underline/gi, 'a href': /<a\b[^>]*href/gi, 'h1-h6': /<h[1-6]\b/gi, 'mso-': /mso-[a-z-]+\s*:/gi };
const counts = h => Object.fromEntries(Object.entries(STRUCT).map(([k, re]) => [k, ((h || '').match(re) || []).length]));
const modeOf = r => r.mode || 'keep';
const same = (a, b) => a.id == b.id && modeOf(a) == modeOf(b);
const keyOf = r => (modeOf(r) == 'keep' ? r.id : `${r.id} [${modeOf(r)}]`);
const md = [];
let rows = '';

if (ol[0] && 'outlookOutputHtml' in ol[0]) {
    md.push(`| Recording | note | detected | struct differences (Outlook vs demo replay) |`, `|---|---|---|---|`);
    for (const rec of ol) {
        const d = demo.find(x => x.id == rec.id && modeOf(x) == (rec.mode || 'keep')) || demo.find(x => x.id == rec.id);
        const a = counts(rec.outlookOutputHtml), b = counts(d?.outputHtml);
        const diffs = Object.keys(a).filter(k => a[k] != b[k]).map(k => `${k}: OL ${a[k]} / demo ${b[k]}`);
        md.push(`| ${rec.id} [${rec.mode || 'keep'}] | ${rec.note || ''} | ${rec.detectedSource} | ${diffs.join('; ') || 'none'} |`);
        rows += `<section><h2>${rec.id} ${esc(rec.note)}</h2><p>types: ${esc(rec.types.join(', '))} · html ${rec.html.length} B · rtf ${rec.rtf.length} B · images ${rec.images.length} · ${esc(rec.env?.ua)}</p>
<p>${diffs.length ? '<b>Differences:</b> ' + esc(diffs.join('; ')) : 'No structural differences'}</p>
<div class=pair><figure><figcaption>Outlook result (recorded)</figcaption><iframe sandbox srcdoc="${esc(rec.outlookOutputHtml)}"></iframe></figure>
<figure><figcaption>RoosterJS demo replay of the same clipboard</figcaption><iframe sandbox srcdoc="${esc(d?.outputHtml || 'not replayed')}"></iframe></figure></div></section>`;
    }
} else {
    md.push(`| Fixture [mode] | Check | Demo | Outlook | Attribution |`, `|---|---|---|---|---|`);
    const tally = { RoosterJS: 0, Outlook: 0, 'Outlook mitigates / env': 0 };
    const byMode = {};
    for (const o of ol) {
        const d = demo.find(x => same(x, o));
        if (!d) continue;
        for (const c of o.checks) {
            const dc = d.checks.find(x => x.name == c.name);
            if (!dc || (c.pass && dc.pass)) continue;
            const who = !c.pass && !dc.pass ? 'RoosterJS' : !c.pass ? 'Outlook' : 'Outlook mitigates / env';
            tally[who]++;
            (byMode[modeOf(o)] ??= { RoosterJS: 0, Outlook: 0, 'Outlook mitigates / env': 0 })[who]++;
            md.push(`| ${keyOf(o)} | ${c.name} | ${dc.pass ? '✅' : '❌'} | ${c.pass ? '✅' : '❌'} ${c.detail || ''} | ${who} |`);
        }
        if (o.fatal) md.push(`| ${keyOf(o)} | FATAL | | ${o.fatal} | Outlook |`);
    }
    md.unshift(
        `Totals: ${Object.entries(tally).map(([k, v]) => `${k}: ${v}`).join(' · ')}`,
        ...Object.entries(byMode).map(([m, t]) => `  ${m}: ${Object.entries(t).map(([k, v]) => `${k}: ${v}`).join(' · ')}`),
        ''
    );
    rows = ol
        .filter(o => demo.find(x => same(x, o)))
        .map(o => {
            const d = demo.find(x => same(x, o));
            return `<section><h2>${esc(keyOf(o))} ${esc(o.title)}</h2><div class=pair>
<figure><figcaption>RoosterJS demo (${d.summary.total - d.summary.failed}/${d.summary.total})</figcaption><iframe sandbox srcdoc="${esc(d.outputHtml)}"></iframe></figure>
<figure><figcaption>Outlook (${o.summary.total - o.summary.failed}/${o.summary.total})</figcaption><iframe sandbox srcdoc="${esc(o.outputHtml)}"></iframe></figure></div></section>`;
        })
        .join('\n');
}
fs.writeFileSync(path.join(outDir, 'compare.md'), md.join('\n') + '\n');
fs.writeFileSync(
    path.join(outDir, 'compare.html'),
    `<!doctype html><meta charset=utf-8><title>Demo vs Outlook</title><style>body{font:14px Segoe UI,Arial;margin:20px}.pair{display:flex;gap:12px}figure{flex:1;margin:0}iframe{width:100%;height:420px;border:1px solid #ccc}</style>
<h1>RoosterJS demo vs Outlook</h1><pre>${esc(md.join('\n'))}</pre>${rows}`
);
console.log(md.slice(0, 60).join('\n'));
console.log(`\nWrote ${outDir}/compare.md and compare.html`);
