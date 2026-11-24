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

    // ---------- paste modes ----------
    // keep  = Ctrl+V (Keep Source Formatting, RoosterJS pasteType 'normal')
    // merge = Ctrl+V, then paste-options callout "Merge formatting" (RoosterJS 'mergeFormat')
    // text  = Ctrl+V, then paste-options callout "Text only"        (RoosterJS 'asPlainText')
    // shift = Ctrl+Shift+V: the browser delivers text/plain only (verified in Chromium), no callout involved
    const MODES = ['keep', 'merge', 'text', 'shift'];
    const OPTION_LABELS = {
        // RoosterJS demo (roosterjs-react PasteOptions): "Paste text (T)", "Paste text and merge format (M)".
        // Outlook / Word wording: "Keep text only", "Merge formatting", "Paste as plain text".
        text: /^(paste text(?! and)|keep text only|text only|paste as (plain )?text|plain text)/i,
        merge: /merge format/i,
    };
    const labelOf = e => ((e.getAttribute('aria-label') || e.getAttribute('title') || e.textContent || '') + '').trim();
    const optionButtons = root =>
        Array.from(document.querySelectorAll('button,[role="button"],[role="menuitem"],[role="menuitemradio"],[role="option"]')).filter(
            e => !root.contains(e) && labelOf(e)
        );

    async function selectPasteOption(root, mode, opts = {}) {
        const re = opts.optionLabel ? new RegExp(opts.optionLabel, 'i') : OPTION_LABELS[mode];
        const find = () => optionButtons(root).filter(e => re.test(labelOf(e)) && e.getClientRects().length).pop();
        const tried = [];
        const deadline = performance.now() + (opts.optionTimeout || 2500);
        let btn = null;
        let step = 0;
        while (!btn && performance.now() < deadline) {
            btn = find();
            if (btn) break;
            // Open the callout's button list: first the Ctrl key (RoosterJS/Word convention), then click the "(Ctrl)" pill.
            if (step == 0) {
                root.dispatchEvent(new KeyboardEvent('keydown', { key: 'Control', code: 'ControlLeft', ctrlKey: true, bubbles: true, cancelable: true }));
                root.dispatchEvent(new KeyboardEvent('keyup', { key: 'Control', code: 'ControlLeft', bubbles: true, cancelable: true }));
                tried.push('Ctrl key');
            } else if (step == 1) {
                const pill = Array.from(document.querySelectorAll('.ms-Layer *,[role="dialog"] *,[aria-label*="aste option" i]')).find(
                    e => !root.contains(e) && (/\(Ctrl\)/.test(e.textContent) || /paste option/i.test(e.getAttribute('aria-label') || '')) && e.children.length <= 2
                );
                if (pill) pill.click(), tried.push('clicked "' + labelOf(pill).slice(0, 30) + '"');
            }
            step++;
            await sleep(250);
        }
        if (!btn) {
            const seen = optionButtons(root).map(labelOf).filter(l => /paste|text|format|merge|keep/i.test(l)).slice(0, 8);
            return { applied: false, via: `no "${mode}" paste option found (tried: ${tried.join(', ') || '-'}; candidates: ${seen.join(' | ') || 'none'})` };
        }
        const before = root.innerHTML;
        btn.click();
        await waitForStable(root, before, 5000);
        return { applied: true, via: 'paste option: ' + labelOf(btn) };
    }

    function textStyleCombos(root) {
        const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
        const combos = new Map();
        const emph = { bold: 0, italic: 0, underline: 0, strike: 0 };
        while (w.nextNode()) {
            const t = w.currentNode;
            if (!t.nodeValue.replace(/[\s\u00a0\u200b]/g, '')) continue;
            const el = t.parentElement;
            const s = getComputedStyle(el);
            const inLink = !!el.closest('a');
            let deco = '';
            for (let e = el; e && e != root.parentElement; e = e.parentElement) deco += ' ' + getComputedStyle(e).textDecorationLine;
            if (parseInt(s.fontWeight) >= 600) emph.bold++;
            if (s.fontStyle == 'italic') emph.italic++;
            if (/underline/.test(deco) && !inLink) emph.underline++;
            if (/line-through/.test(deco)) emph.strike++;
            const key = [s.fontFamily.split(',')[0].replace(/["']/g, '').trim(), s.fontSize, inLink ? '(link colour)' : s.color, s.backgroundColor == 'rgba(0, 0, 0, 0)' ? '' : 'bg ' + s.backgroundColor].filter(Boolean).join(' / ');
            combos.set(key, (combos.get(key) || 0) + t.nodeValue.length);
        }
        return { combos: [...combos.entries()].sort((a, b) => b[1] - a[1]), emph };
    }

    function sourceFeatures(html) {
        const body = (html || '').replace(/^[\s\S]*?<body\b[^>]*>/i, '').replace(/<!--[\s\S]*?-->/g, '');
        return {
            bold: /<(b|strong)\b|font-weight:\s*(bold|[6-9]00)/i.test(body),
            italic: /<(i|em)\b|font-style:\s*italic/i.test(body),
            underline: /<u\b|text-decoration:[^;"']*underline/i.test(body),
            strike: /<(s|strike|del)\b|line-through/i.test(body),
            table: /<table\b/i.test(body),
            list: /<li\b|mso-list:\s*l\d/i.test(body),
            image: /<(img|v:imagedata)\b/i.test(body),
        };
    }

    function modeChecks(root, mode, fixture, clipText, sel) {
        const out = [];
        if (mode == 'merge' || mode == 'text') {
            // RoosterJS only offers paste options when the clipboard has text AND html (e.g. not for an image-only copy).
            const na = !sel.applied && !(clipText || '').trim();
            out.push(['[M] paste option applied', sel.applied || na, na ? 'n/a: no text on clipboard, editor offers no paste options' : sel.via]);
            if (!sel.applied) return out;
        }
        const { combos, emph } = textStyleCombos(root);
        const comboDetail = combos.slice(0, 4).map(([k, n]) => `${k} (${n} ch)`).join('; ');
        const nonLink = combos.filter(([k]) => !/link colour/.test(k));
        const fams = new Set(nonLink.map(([k]) => k.split(' / ')[0]));
        const sizes = new Set(nonLink.map(([k]) => k.split(' / ')[1]));
        if (mode == 'text' || mode == 'shift') {
            const tags = Array.from(root.querySelectorAll('b,strong,i,em,u,s,strike,del,ins,sub,sup,table,img,ol,ul,li,h1,h2,h3,h4,h5,h6,a[href],hr')).map(e => e.tagName.toLowerCase());
            const emphasised = Object.entries(emph).filter(([, n]) => n).map(([k]) => k);
            out.push(['[M] no rich structure (tables/lists/images/links/headings/emphasis)', tags.length == 0 && emphasised.length == 0, [...new Set(tags)].join(',') + (emphasised.length ? ' emphasis: ' + emphasised.join(',') : '')]);
            out.push(['[M] uniform destination font/size/colour', combos.length <= 1, `${combos.length} style combos: ${comboDetail}`]);
            const lines = s => (s || '').split(/\r?\n/).map(l => l.replace(/[\s\u00a0]+/g, ' ').trim()).filter(Boolean).length;
            const srcLines = lines(clipText);
            const outLines = lines(root.innerText);
            out.push(['[M] line breaks kept (>= 90% of text/plain lines)', srcLines < 2 || outLines >= 0.9 * srcLines, `${outLines}/${srcLines} lines`]);
        } else if (mode == 'merge') {
            const f = fixture.srcFeatures || sourceFeatures(fixture.html);
            const lost = ['bold', 'italic', 'underline', 'strike'].filter(k => f[k] && !emph[k]);
            out.push(['[M] emphasis kept (bold/italic/underline/strike)', lost.length == 0, lost.length ? 'lost: ' + lost.join(',') : Object.entries(emph).filter(([, n]) => n).map(([k]) => k).join(',') || 'none in source']);
            const lostStruct = [f.table && !root.querySelector('table') && 'table', f.list && !root.querySelector('li') && 'list', f.image && !root.querySelector('img') && 'image'].filter(Boolean);
            out.push(['[M] structure kept (tables/lists/images)', lostStruct.length == 0, lostStruct.length ? 'lost: ' + lostStruct.join(',') : '']);
            out.push(['[M] destination font family applied (1 family)', fams.size <= 1, [...fams].join(' | ')]);
            out.push(['[M] destination font size applied (1 size)', sizes.size <= 1, [...sizes].join(' | ') + (root.querySelector('h1,h2,h3,h4,h5,h6') ? ' (headings present)' : '')]);
        }
        return out;
    }

    async function run(fixture, editor, opts = {}) {
        const mode = opts.mode || fixture.mode || 'keep';
        if (!MODES.includes(mode)) throw new Error('Unknown paste mode ' + mode + ' (use ' + MODES.join('|') + ')');
        const root = editor || findEditor();
        const pageErrors = [];
        const onErr = e => pageErrors.push(String((e && (e.message || e.reason)) || e));
        window.addEventListener('error', onErr);
        window.addEventListener('unhandledrejection', onErr);

        placeCaretAtEnd(root);
        const before = root.innerHTML;
        const dt = new DataTransfer();
        const clipText = fixture.text != null ? fixture.text : (sourceText(fixture.html || '') || '').replace(/\s+/g, ' ').trim();
        dt.setData('text/plain', clipText);
        if (mode != 'shift') {
            if (fixture.html) dt.setData('text/html', fixture.html);
            if (fixture.rtf) dt.setData('text/rtf', fixture.rtf);
            if (fixture.imageB64) dt.items.add(b64ToFile(fixture.imageB64));
        }

        const t0 = performance.now();
        // Key events a real Ctrl(+Shift)+V produces; they also dismiss a paste-options callout left over from an earlier paste.
        const kb = (type, key, code) =>
            root.dispatchEvent(new KeyboardEvent(type, { key, code, ctrlKey: true, shiftKey: mode == 'shift', bubbles: true, cancelable: true }));
        kb('keydown', 'Control', 'ControlLeft');
        kb('keydown', 'v', 'KeyV');
        const ev = new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true });
        root.dispatchEvent(ev);
        kb('keyup', 'v', 'KeyV');
        kb('keyup', 'Control', 'ControlLeft');
        const syncMs = performance.now() - t0;
        const { changedMs, changed } = await waitForStable(root, before);
        await waitImages(root);
        window.__pasteMs = changedMs;
        const sel = mode == 'merge' || mode == 'text' ? await selectPasteOption(root, mode, opts) : { applied: true, via: mode == 'shift' ? 'text/plain only (Ctrl+Shift+V)' : 'Ctrl+V' };
        if (sel.applied && sel.via.startsWith('paste option')) await waitImages(root);

        const h = makeHelpers(root);
        const results = [];
        // Fixture checks encode Keep Source Formatting expectations; other modes get mode-specific checks instead.
        for (const [name, expr] of mode == 'keep' || opts.fixtureChecks ? fixture.checks || [] : []) {
            try {
                // Checks may be pre-compiled functions (bundle builds; avoids eval under strict CSP) or expression strings.
                const fn = typeof expr == 'function' ? expr : new Function('__h', `const {${Object.keys(h).join(',')},__pasteMs} = __h; return (${expr});`);
                results.push([name, !!fn({ ...h, __pasteMs: changedMs }), '']);
            } catch (e) {
                results.push([name, false, 'error: ' + e.message]);
            }
        }
        modeChecks(root, mode, fixture, clipText, sel).forEach(r => results.push(r));
        genericChecks(root, fixture.html || clipText, pageErrors).forEach(r => results.push(r));
        window.removeEventListener('error', onErr);
        window.removeEventListener('unhandledrejection', onErr);

        return {
            id: fixture.id,
            mode,
            modeVia: sel.via,
            detectedSource: mode == 'shift' ? 'none (text/plain only)' : detectSource(fixture.html),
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

    window.__wph = { run, findEditor, sourceText, waitForStable, waitImages, genericChecks, detectSource, makeHelpers, b64ToFile, selectPasteOption, modeChecks, MODES };
})();
