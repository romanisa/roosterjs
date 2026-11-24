// Builds outlook/wph-outlook.js: one self-contained script (harness + corpus + runner + recorder) that can be pasted
// into the DevTools console / saved as a DevTools Snippet in OWA or Monarch, or injected by run-outlook.mjs.
// Checks are emitted as real functions (no eval/new Function), so the bundle also works under a strict CSP.
// Usage: node outlook/build-bundle.mjs [--fixtures captures.json] [--only WD-01,WO-02] [--out outlook/wph-outlook.js]
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { loadFixtures } from '../lib/gallery.mjs';

const dir = path.dirname(fileURLToPath(import.meta.url));
const arg = (n, d) => {
    const i = process.argv.indexOf('--' + n);
    return i > 0 ? process.argv[i + 1] : d;
};
const only = arg('only', '');
const out = path.resolve(arg('out', path.join(dir, 'wph-outlook.js')));
const harness = fs.readFileSync(path.join(dir, '../harness/harness.js'), 'utf8');
const HELPERS = 'root, cs, $$, txt, findText, blockOf, rgb, decorations, bgOf, contentLeft, leftOf, lineGap, listDepth, listType, renderedNumber, markerText, blankBlocks, __pasteMs';

const list = (await loadFixtures(arg('fixtures'))).filter(f => !only || only.split(',').includes(f.id));
const fixtureSrc = list
    .map(f => {
        const meta = { id: f.id, source: f.source, category: f.category, title: f.title, origin: f.origin, html: f.html, text: f.text, rtf: f.rtf, imageB64: f.imageB64 };
        const checks = (f.checks || [])
            .map(([name, expr]) => {
                new Function(`return (${expr});`); // fail the build on syntax errors
                return `[${JSON.stringify(name)}, function (__h) { const { ${HELPERS} } = __h; return (${expr}); }]`;
            })
            .join(',\n    ');
        return `Object.assign(${JSON.stringify(meta)}, { checks: [\n    ${checks}\n] })`;
    })
    .join(',\n');

const runner = String.raw`
(function () {
    const W = window.__wph;
    const FIXTURES = window.__wpoFixtures;
    const results = [];
    const recordings = [];
    const sleep = ms => new Promise(r => setTimeout(r, ms));

    function editor(sel) {
        return sel ? document.querySelector(sel) : W.findEditor();
    }

    // Empties the compose body through the browser editing pipeline (keeps RoosterJS' model in sync).
    async function clear(ed) {
        ed = ed || editor();
        ed.focus();
        const r = document.createRange();
        r.selectNodeContents(ed);
        const s = getSelection();
        s.removeAllRanges();
        s.addRange(r);
        document.execCommand('delete');
        await sleep(150);
        if (ed.innerText.trim()) throw new Error('Could not clear the editor; clear it manually and use runOne(id, {noClear:true})');
    }

    function env() {
        return {
            url: location.href.split('?')[0],
            ua: navigator.userAgent,
            time: new Date().toISOString(),
            roosterEditorsExposed: !!window.__ROOSTERJS_DEVTOOLS_EDITORS__, // RoosterJS version itself: see CHECKLIST.md §1
            trustedTypesEnforced: (() => {
                try {
                    const d = document.createElement('div');
                    d.innerHTML = '<b></b>';
                    return false;
                } catch (e) {
                    return true;
                }
            })(),
        };
    }

    function log(r) {
        const f = r.checks.filter(c => !c.pass);
        console.log('%c' + r.id + '  ' + (r.checks.length - f.length) + '/' + r.checks.length + ' pass  [' + r.detectedSource + ']  ' + r.pasteMs + 'ms', 'font-weight:bold;color:' + (f.length ? '#b00020' : '#176b2c'));
        f.forEach(c => console.log('   ✗ ' + c.name + (c.detail ? ' (' + c.detail + ')' : '')));
    }

    async function runOne(id, opts = {}) {
        const fx = FIXTURES.find(f => f.id == id);
        if (!fx) throw new Error('Unknown fixture ' + id);
        const ed = editor(opts.selector);
        if (!opts.noClear) await clear(ed);
        let r;
        try {
            r = await W.run(fx, ed);
        } catch (e) {
            r = { id, fatal: String(e && e.message || e), checks: [] };
        }
        Object.assign(r, { source: fx.source, category: fx.category, title: fx.title, origin: fx.origin, env: env() });
        r.summary = { total: r.checks.length, failed: r.checks.filter(c => !c.pass).length };
        const i = results.findIndex(x => x.id == id);
        i >= 0 ? results.splice(i, 1, r) : results.push(r);
        log(r);
        return r;
    }

    async function runAll(opts = {}) {
        const ids = FIXTURES.map(f => f.id).filter(id => !opts.filter || new RegExp(opts.filter).test(id));
        for (const id of ids) {
            await runOne(id, opts);
            await sleep(opts.pauseMs ?? 300);
        }
        const tot = results.reduce((a, r) => a + r.checks.length, 0);
        const failed = results.reduce((a, r) => a + r.summary.failed, 0);
        console.log(results.length + ' fixtures, ' + (tot - failed) + '/' + tot + ' checks pass. Call __wpo.download() to save results.');
        return results;
    }

    function download(name, data) {
        const blob = new Blob([JSON.stringify(data || (recordings.length && !results.length ? { captures: recordings } : results), null, 2)], { type: 'application/json' });
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = name || (results.length ? 'outlook-results.json' : 'outlook-recordings.json');
        document.body.appendChild(a);
        a.click();
        a.remove();
    }

    // Recorder: paste from Word normally (Ctrl+V); records the REAL clipboard payload plus what Outlook produced.
    // Recordings can be replayed in the RoosterJS demo (node run-demo.mjs --fixtures outlook-recordings.json).
    let recListener = null;
    function startRecording(opts = {}) {
        if (recListener) return console.log('Already recording');
        recListener = e => {
            if (!e.isTrusted) return; // ignore harness-generated events
            const ed = editor(opts.selector);
            if (!ed.contains(e.target) && e.target !== ed) return;
            const cd = e.clipboardData;
            const rec = {
                id: 'REC-' + String(recordings.length + 1).padStart(2, '0'),
                note: opts.note || '',
                types: Array.from(cd.types),
                html: cd.getData('text/html'),
                text: cd.getData('text/plain'),
                rtf: cd.getData('text/rtf'),
                images: [],
                env: env(),
            };
            const files = Array.from(cd.files || []);
            const before = ed.innerHTML;
            (async () => {
                for (const f of files) {
                    const buf = new Uint8Array(await f.arrayBuffer());
                    let bin = '';
                    for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
                    rec.images.push({ type: f.type, name: f.name, size: f.size, b64: btoa(bin) });
                }
                const st = await W.waitForStable(ed, before);
                await W.waitImages(ed);
                rec.pasteMs = Math.round(st.changedMs);
                rec.detectedSource = W.detectSource(rec.html);
                rec.outlookOutputHtml = ed.innerHTML;
                rec.genericChecks = W.genericChecks(ed, rec.html, []).map(([name, pass, detail]) => ({ name, pass, detail }));
                recordings.push(rec);
                console.log('%cRecorded ' + rec.id + ': types=' + rec.types.join(',') + ' html=' + rec.html.length + 'B rtf=' + rec.rtf.length + 'B images=' + rec.images.length + ' detected=' + rec.detectedSource, 'color:#0b5cad;font-weight:bold');
                rec.genericChecks.filter(c => !c.pass).forEach(c => console.log('   ✗ ' + c.name + ' (' + c.detail + ')'));
            })();
        };
        document.addEventListener('paste', recListener, true);
        console.log('Recording. Paste from Word into the compose body (Ctrl+V). Then __wpo.stopRecording(); __wpo.download()');
    }
    function stopRecording() {
        document.removeEventListener('paste', recListener, true);
        recListener = null;
        console.log(recordings.length + ' recordings');
        return recordings;
    }

    window.__wpo = {
        fixtures: FIXTURES.map(f => f.id),
        runOne, runAll, clear, download, startRecording, stopRecording, results, recordings, env,
        help() {
            console.log([
                '__wpo.runAll()                     run every fixture (open an empty compose first)',
                '__wpo.runAll({filter:"^WD-0"})     run a subset (regex on id)',
                '__wpo.runOne("WD-08")              run one fixture; result HTML stays in the body for inspection',
                '__wpo.startRecording({note:"..."}) record real Ctrl+V pastes from Word',
                '__wpo.stopRecording()',
                '__wpo.download()                   save results (or recordings) as JSON',
            ].join('\n'));
        },
    };
    console.log('Word paste harness loaded: ' + FIXTURES.length + ' fixtures. __wpo.help() for usage.');
})();
`;

const bundle = `// GENERATED by outlook/build-bundle.mjs — Word→Outlook paste harness (${list.length} fixtures). Paste into DevTools console.
${harness}
window.__wpoFixtures = [
${fixtureSrc}
];
${runner}`;
fs.writeFileSync(out, bundle);
console.log(`Wrote ${out} (${(bundle.length / 1024).toFixed(0)} KB, ${list.length} fixtures)`);
