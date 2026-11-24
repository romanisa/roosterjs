// Browser-side Word paste harness. Self-contained; works on the RoosterJS demo, OWA and Monarch (WebView2).
// Usage (in page): await window.__wph.run(fixture, editorElement?) -> result
// A fixture is { id, html, text?, rtf?, imageB64?, checks?: [[name, expr]] }.
(function () {
    const DEFAULT_EDITOR_SELECTORS = [
        '#RoosterJsContentDiv', // RoosterJS demo
        'div[contenteditable="true"][aria-label="Message body"]', // OWA / Monarch (en-US)
        'div[contenteditable="true"][role="textbox"][aria-multiline="true"]',
        'div[contenteditable="true"]',
    ];

    function findEditor() {
        for (const s of DEFAULT_EDITOR_SELECTORS) {
            const el = document.querySelector(s);
            if (el) return el;
        }
        throw new Error('Editor element not found');
    }

    function b64ToFile(b64, name = 'image.png', type = 'image/png') {
        const bin = atob(b64);
        const bytes = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
        return new File([bytes], name, { type });
    }

    function placeCaretAtEnd(el) {
        el.focus();
        const sel = window.getSelection();
        const range = document.createRange();
        let target = el;
        while (target.lastElementChild && !/^(BR|IMG|TABLE)$/.test(target.lastElementChild.tagName)) target = target.lastElementChild;
        range.selectNodeContents(target);
        range.collapse(false);
        sel.removeAllRanges();
        sel.addRange(range);
    }

    const sleep = ms => new Promise(r => setTimeout(r, ms));

    async function waitForStable(el, before, timeout = 15000) {
        const start = performance.now();
        while (el.innerHTML === before && performance.now() - start < timeout) await sleep(10);
        const changedAt = performance.now();
        let last = el.innerHTML;
        let stableSince = performance.now();
        while (performance.now() - stableSince < 400 && performance.now() - start < timeout) {
            await sleep(50);
            if (el.innerHTML !== last) {
                last = el.innerHTML;
                stableSince = performance.now();
            }
        }
        return { changedMs: changedAt - start, changed: el.innerHTML !== before };
    }

    async function waitImages(root, timeout = 3000) {
        const imgs = Array.from(root.querySelectorAll('img'));
        await Promise.race([
            Promise.all(imgs.map(i => (i.complete ? 0 : new Promise(r => ((i.onload = r), (i.onerror = r)))))),
            sleep(timeout),
        ]);
    }

    // ---------- helpers exposed to checks ----------
    function makeHelpers(root) {
        const cs = el => {
            if (!el) throw new Error('element not found');
            return getComputedStyle(el);
        };
        const $$ = sel => Array.from(root.querySelectorAll(sel));
        const txt = el => (el ? el.innerText : '');
        const textNodes = () => {
            const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
            const out = [];
            while (w.nextNode()) out.push(w.currentNode);
            return out;
        };
        const findTextNode = (str, tag) => {
            for (const t of textNodes()) {
                if (t.nodeValue.includes(str)) {
                    if (!tag) return t;
                    const c = t.parentElement.closest(tag);
                    if (c && root.contains(c)) return t;
                }
            }
            return null;
        };
        const findText = (str, tag) => {
            const t = findTextNode(str, tag);
            if (tag) return t ? t.parentElement.closest(tag) : null;
            if (t) return t.parentElement;
            // text split across nodes: deepest element whose innerText contains str
            let best = null;
            for (const e of root.querySelectorAll('*')) if ((e.innerText || '').includes(str)) best = e;
            if (!best) throw new Error(`text "${str}" not found`);
            return best;
        };
        const BLOCK = 'p,div,li,h1,h2,h3,h4,h5,h6,td,th,blockquote,pre';
        const blockOf = str => {
            const t = findText(str);
            const e = t.closest(BLOCK);
            return e && root.contains(e) && e != root ? e : t;
        };
        const rgb = s => (s || '').replace(/\s+/g, '').replace(/^rgba\((\d+),(\d+),(\d+),1\)$/, 'rgb($1,$2,$3)');
        const decorations = el => {
            let s = '';
            for (let e = el; e && e != root.parentElement; e = e.parentElement) s += ' ' + cs(e).textDecorationLine;
            return s;
        };
        const bgOf = el => {
            for (let e = el; e && e != root; e = e.parentElement) {
                const c = rgb(cs(e).backgroundColor);
                if (c && c != 'rgba(0,0,0,0)' && c != 'transparent') return c;
            }
            return '';
        };
        const contentLeft = () => root.getBoundingClientRect().left + parseFloat(cs(root).paddingLeft);
        const leftOf = str => {
            const t = findTextNode(str);
            if (!t) return findText(str).getBoundingClientRect().left - contentLeft();
            const r = document.createRange();
            const i = t.nodeValue.indexOf(str);
            r.setStart(t, i);
            r.setEnd(t, i + 1);
            return r.getClientRects()[0].left - contentLeft();
        };
        const lineGap = str => {
            const t = findTextNode(str);
            if (!t) throw new Error(`text "${str}" not found`);
            const r = document.createRange();
            r.selectNodeContents(t);
            const tops = [...new Set(Array.from(r.getClientRects()).map(x => Math.round(x.top)))].sort((a, b) => a - b);
            return tops.length > 1 ? tops[1] - tops[0] : parseFloat(cs(t.parentElement).lineHeight) || 0;
        };
        const listDepth = el => {
            let d = 0;
            for (let e = el; e && e != root; e = e.parentElement) if (/^(OL|UL)$/.test(e.tagName)) d++;
            return d;
        };
        const listType = el => {
            const li = el.closest('li');
            if (!li) return '';
            const t = cs(li).listStyleType;
            return t && t != 'none' ? t : cs(li.parentElement).listStyleType;
        };
        const renderedNumber = el => {
            const li = el.closest('li');
            if (!li) return NaN;
            if (li.hasAttribute('value')) return parseInt(li.getAttribute('value'));
            const list = li.parentElement;
            const items = Array.from(list.children).filter(c => c.tagName == 'LI');
            const start = list.tagName == 'OL' && list.hasAttribute('start') ? parseInt(list.getAttribute('start')) : 1;
            return start + items.indexOf(li);
        };
        const alpha = n => String.fromCharCode(96 + n);
        const roman = n => {
            const m = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
            let s = '';
            for (const [v, r] of m) while (n >= v) (s += r), (n -= v);
            return s;
        };
        const markerText = el => {
            const li = el.closest('li');
            if (!li) return '';
            const t = listType(el);
            const n = renderedNumber(el);
            if (/^".*"$/.test(t)) return t.slice(1, -1);
            switch (t) {
                case 'decimal': return n + '.';
                case 'lower-alpha': case 'lower-latin': return alpha(n) + '.';
                case 'upper-alpha': case 'upper-latin': return alpha(n).toUpperCase() + '.';
                case 'lower-roman': return roman(n) + '.';
                case 'upper-roman': return roman(n).toUpperCase() + '.';
                case 'disc': return '•';
                case 'circle': return '◦';
                case 'square': return '▪';
                default: return t;
            }
        };
        const isLeafBlock = e => !e.querySelector('p,div,li,h1,h2,h3,h4,h5,h6,table,ul,ol');
        const blankBlocks = () => {
            const blocks = $$('p,div,h1,h2,h3,h4,h5,h6').filter(e => isLeafBlock(e) && !e.closest('li,td,th'));
            const blank = blocks.filter(e => (e.innerText || '').replace(/[\s\u00a0]/g, '') == '' && !e.querySelector('img'));
            const last = root.lastElementChild;
            return blank.filter(e => e != last && !(last && last.contains(e))).length;
        };
        return { root, cs, $$, txt, findText, blockOf, rgb, decorations, bgOf, contentLeft, leftOf, lineGap, listDepth, listType, renderedNumber, markerText, blankBlocks };
    }

    // ---------- source analysis ----------
    let ttPolicy = null;
    try {
        if (window.trustedTypes) ttPolicy = trustedTypes.createPolicy('wph-harness', { createHTML: s => s });
    } catch (e) {
        // CSP forbids our policy name; parsing will fail and text coverage will be skipped.
    }
    function sourceText(html) {
        let doc;
        try {
            doc = new DOMParser().parseFromString(ttPolicy ? ttPolicy.createHTML(html) : html, 'text/html');
        } catch (e) {
            return null;
        }
        doc.querySelectorAll('style,script,title,xml,a.msocomanchor,a.msocomoff').forEach(e => e.remove());
        doc.querySelectorAll('[style]').forEach(e => {
            const s = (e.getAttribute('style') || '').toLowerCase().replace(/\s/g, '');
            if (/mso-list:ignore|display:none|mso-element:comment-list|mso-hide:all/.test(s)) e.remove();
        });
        doc.body && doc.body.querySelectorAll('p,div,li,td,th,tr,h1,h2,h3,h4,h5,h6,br,table').forEach(e => e.after(doc.createTextNode(' ')));
        return doc.body ? doc.body.textContent : '';
    }
    // Re-implementation of RoosterJS getDocumentSource() for the Word-relevant branches (PastePlugin, Nov 2026).
    const WAC_IDENTIFY_SELECTOR =
        'ul[class^="BulletListStyle"]>.OutlineElement,ol[class^="NumberListStyle"]>.OutlineElement,span.WACImageContainer,span.WACImageBorder,.CommentHighlightRest,.CommentHighlightClicked,table div[class^="TableInsertRowGapBlank"],table div[class^="TableColumnResizeHandle"],table div[class^="TableCellTopBorderHandle"],table div[class^="TableCellLeftBorderHandle"],table div[class^="TableHoverColumnHandle"],table div[class^="TableHoverRowHandle"]';
    function detectSource(html) {
        if (!html) return 'none';
        let doc;
        try {
            doc = new DOMParser().parseFromString(ttPolicy ? ttPolicy.createHTML(html) : html, 'text/html');
        } catch (e) {
            // Trusted Types blocks string parsing (e.g. OWA): approximate the same rules on the raw string.
            const htmlTag = (html.match(/<html\b[^>]*>/i) || [''])[0];
            if (/xmlns:w=["']?urn:schemas-microsoft-com:office:word/i.test(htmlTag) || /<meta[^>]+name=["']?ProgId["']?[^>]+content=["']?Word\.Document/i.test(html)) return 'wordDesktop (regex)';
            if (/xmlns:x=/i.test(htmlTag) || /<meta[^>]+name=["']?ProgId["']?[^>]+content=["']?(Excel|PowerPoint)/i.test(html)) return 'office-other (regex)';
            if (/class=["']?(BulletListStyle|NumberListStyle|WACImageContainer|WACImageBorder|CommentHighlightRest|CommentHighlightClicked|TableInsertRowGapBlank|TableColumnResizeHandle|TableCellTopBorderHandle|TableCellLeftBorderHandle|TableHoverColumnHandle|TableHoverRowHandle)/.test(html)) return 'wacComponents (regex, approx.)';
            return 'default (regex)';
        }
        const attrs = {};
        Array.from(doc.documentElement.attributes).forEach(a => (attrs[a.name] = a.value));
        doc.querySelectorAll('meta').forEach(m => (attrs[m.name] = m.content));
        if (attrs['xmlns:w'] == 'urn:schemas-microsoft-com:office:word' || attrs['ProgId'] == 'Word.Document') return 'wordDesktop';
        if (attrs['xmlns:x'] || /Excel|PowerPoint/.test(attrs['ProgId'] || '')) return 'office-other';
        if (doc.querySelector(WAC_IDENTIFY_SELECTOR)) return 'wacComponents';
        return 'default';
    }
    const tokens = s => (s.normalize('NFC').match(/[\p{L}\p{N}]{2,}/gu) || []).map(t => t.toLowerCase());

    function genericChecks(root, html, pageErrors) {
        const st = sourceText(html);
        const src = tokens(st || '');
        const out = tokens(root.innerText);
        const bag = new Map();
        out.forEach(t => bag.set(t, (bag.get(t) || 0) + 1));
        let found = 0;
        const missing = [];
        src.forEach(t => {
            const c = bag.get(t) || 0;
            if (c > 0) {
                found++;
                bag.set(t, c - 1);
            } else if (missing.length < 15) missing.push(t);
        });
        const coverage = src.length ? found / src.length : 1;
        const imgs = Array.from(root.querySelectorAll('img'));
        const outHtml = root.innerHTML;
        const msoCount = (outHtml.match(/mso-[a-z-]+\s*:/gi) || []).length;
        const leakedGlyph = Array.from(root.querySelectorAll('li')).filter(li => /^[\s\u00a0]*(·|§|Ø|ü|o\u00a0|\d+\.\s*\u00a0)/.test(li.innerText));
        const fileImgs = imgs.filter(i => /^file:/i.test(i.getAttribute('src') || ''));
        const broken = imgs.filter(i => !(i.naturalWidth > 0));
        return [
            ['[G] no script errors', pageErrors.length == 0, pageErrors.join(' | ').slice(0, 300)],
            ['[G] text coverage >= 98%', st == null ? true : coverage >= 0.98, st == null ? 'skipped (Trusted Types)' :  `${(coverage * 100).toFixed(1)}%${missing.length ? ' missing: ' + missing.join(', ') : ''}`],
            ['[G] no file:/// images', fileImgs.length == 0, fileImgs.length + ' file:/// images'],
            ['[G] all images load', broken.length == 0, `${broken.length}/${imgs.length} broken`],
            ['[G] no leaked Word list glyphs', leakedGlyph.length == 0, leakedGlyph.map(l => l.innerText.slice(0, 20)).join(' | ')],
            ['[G] no mso-* styles in output', msoCount == 0, `${msoCount} mso- declarations`],
        ];
    }

    async function run(fixture, editor) {
        const root = editor || findEditor();
        const pageErrors = [];
        const onErr = e => pageErrors.push(String((e && (e.message || e.reason)) || e));
        window.addEventListener('error', onErr);
        window.addEventListener('unhandledrejection', onErr);

        placeCaretAtEnd(root);
        const before = root.innerHTML;
        const dt = new DataTransfer();
        dt.setData('text/plain', fixture.text != null ? fixture.text : (sourceText(fixture.html || '') || '').replace(/\s+/g, ' ').trim());
        if (fixture.html) dt.setData('text/html', fixture.html);
        if (fixture.rtf) dt.setData('text/rtf', fixture.rtf);
        if (fixture.imageB64) dt.items.add(b64ToFile(fixture.imageB64));

        const t0 = performance.now();
        const ev = new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true });
        root.dispatchEvent(ev);
        const syncMs = performance.now() - t0;
        const { changedMs, changed } = await waitForStable(root, before);
        await waitImages(root);
        window.__pasteMs = changedMs;

        const h = makeHelpers(root);
        const results = [];
        for (const [name, expr] of fixture.checks || []) {
            try {
                // Checks may be pre-compiled functions (bundle builds; avoids eval under strict CSP) or expression strings.
                const fn = typeof expr == 'function' ? expr : new Function('__h', `const {${Object.keys(h).join(',')},__pasteMs} = __h; return (${expr});`);
                results.push([name, !!fn({ ...h, __pasteMs: changedMs }), '']);
            } catch (e) {
                results.push([name, false, 'error: ' + e.message]);
            }
        }
        genericChecks(root, fixture.html || '', pageErrors).forEach(r => results.push(r));
        window.removeEventListener('error', onErr);
        window.removeEventListener('unhandledrejection', onErr);

        return {
            id: fixture.id,
            detectedSource: detectSource(fixture.html),
            defaultPrevented: ev.defaultPrevented,
            changed,
            pasteMs: Math.round(changedMs),
            syncMs: Math.round(syncMs),
            inputBytes: (fixture.html || '').length,
            outputBytes: root.innerHTML.length,
            outputHtml: root.innerHTML,
            checks: results.map(([name, pass, detail]) => ({ name, pass, detail })),
        };
    }

    window.__wph = { run, findEditor, sourceText, waitForStable, waitImages, genericChecks, detectSource, makeHelpers, b64ToFile };
})();
