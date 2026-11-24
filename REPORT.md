# Word → Outlook compose paste: quality analysis

**Scope:** Content copied from Word Desktop (Windows) and Word for the web, pasted into the Outlook compose body (Outlook
on the Web and Monarch / new Outlook for Windows), with the RoosterJS editor library isolated through its demo site.<br>
**Library analysed:** RoosterJS `main` @ be9e310 (identical paste code to npm **9.62.0**, 2026‑11‑06).<br>
**Status of Outlook part:** `client-web` and Outlook tenants were not reachable from the analysis environment. Outlook
results therefore come from the provided kit (`outlook/`), which re-runs the exact same corpus in OWA/Monarch and
attributes each difference automatically. All findings below are **demonstrated in RoosterJS**; whether Outlook
inherits, mitigates or worsens them is the first thing the kit answers (≈15 min per client).<br>
**Paste modes:** every fixture is run in all four ways a user can paste — **Keep Source Formatting** (Ctrl+V,
RoosterJS `normal`), **Merge Formatting** and **Text Only** (chosen from the paste-options callout after Ctrl+V,
RoosterJS `mergeFormat` / `asPlainText`) and **Ctrl+Shift+V** (browser delivers `text/plain` only). Sections 1–4 and
the earlier 518/556 figure refer to Keep Source Formatting, which is what a plain Ctrl+V does (§3a).

---

## 1. Executive summary

- **Overall RoosterJS fidelity is good:** 54 fixtures (30 Word Desktop, 13 Word Online, 11 real clipboard captures),
  **518 / 556 checks pass (93 %)**. Body text is never lost (text coverage 100 % on every fixture), no script errors,
  no leaked `mso-` styles or Word list glyphs, tables (merged, shaded, nested, lists inside cells), headings, RTL/CJK,
  multi-level lists and Word Online lists all survive. Large documents (~40 pages) paste in 0.2–0.4 s.
- **Where it breaks, it is concentrated in four areas** (ordered by user impact):
  1. **Lists – numbering formats and indentation (Word Desktop).** `A.`, `I.`, `(a)` and legal `1.1.` all render as
     plain decimal; custom bullets (✔, ➢, ▪) become discs; list indentation is either doubled (+40 px) or nested
     levels end up *left* of their parent. Root causes are three small bugs in `processWordLists.ts` (§4, F‑03/F‑05).
  2. **Images from Word Desktop when text is copied with them** arrive as `file:///…/clip_image001.png` and are
     broken. RoosterJS never reads the `text/rtf` flavour where the picture bytes are. This is the most visible gap
     and must be solved by the host (Outlook) or a new RoosterJS hook (F‑07).
  3. **Word for the web content without lists/images is not recognised as Word Online** (detected as generic HTML),
     so Word‑Online‑specific clean-up is skipped: superscript/subscript lost, white background wrappers and negative
     margins kept, Office pseudo-fonts leak (F‑11/F‑12).
  4. **Paragraph/character details:** hanging indents removed, small caps / all caps dropped, wide tables overflow
     the compose width, TOC field codes become visible, bookmark/TOC links become dead anchors.
- **Paste mode (§3a):** Ctrl+V = Keep Source Formatting and carries all findings below. **Merge Formatting** does
  what it promises (582/590 mode checks; compose font applied, emphasis/lists/tables kept) but still has the list
  defects F‑02/03/04/05 and broken `file:///` pictures (F‑07), and by design flattens every heading and drops
  sub/superscript, highlight and shading (F‑16). **Text Only and Ctrl+Shift+V are clean** (1023/1023, line breaks kept).
  New **F‑15**: RoosterJS's optional Markdown auto-conversion (on in the demo, off by default in the library) turns
  Word Desktop numbered/bulleted lists into plain paragraphs with typed numbers, and turns Ctrl+Shift+V plain text
  *into* lists. Outlook is affected only if it enables `MarkdownPastePlugin({ autoConversion: true })`.
- **Outlook-specific risk areas to verify with the kit / code checklist:** RoosterJS version actually shipped (several
  Word fixes landed only in 9.46–9.62), Outlook `beforePaste` handlers and style sanitizers, image handling (data‑URI →
  inline attachment, `file:///` recovery, Word Online CDN URLs for recipients), and Monarch's native clipboard path.

## 2. Method

| Phase | What | Output |
|---|---|---|
| 1 Code study | RoosterJS paste pipeline: source detection → per-source pre-processing (Word Desktop / WAC) → sanitising DOM→Model → merge. Mapped Word-paste PRs to npm versions. | §4 code pointers, `outlook/CHECKLIST.md` §1 |
| 2 Corpus | 30 synthetic Word Desktop fixtures (faithful CF_HTML: `xmlns:w`, `<style>` with `@list` defs, `mso-list`, conditional comments, VML), 13 Word Online fixtures (WAC classes, `OutlineElement`, `EOP`, `TextRun`), 11 real captures from RoosterJS GitHub issues and e2e tests. Each fixture has 5–20 executable checks + 6 generic checks. | `fixtures/corpus.mjs`, `templates.mjs` |
| 3 Demo run | Playwright opens the RoosterJS demo, dispatches a `paste` event carrying the exact clipboard flavours (html, text, rtf, PNG file), waits for the editor, runs checks, screenshots source (Word HTML rendered by Chromium) vs. result. Every failure was triaged by hand (harness/fixture artifacts removed; root cause located in code). Validated that a real OS clipboard + Ctrl+V delivers the same HTML as the synthetic event. | `results/gallery.html`, `results/montage/*.png` |
| 3a Paste modes | Each fixture re-run as Merge Formatting and Text Only (synthetic Ctrl+V, then the harness opens the paste-options callout with Ctrl and clicks the option, as a user does) and as Ctrl+Shift+V (`text/plain` only, verified against a real Ctrl+Shift+V in Chromium). `text/plain` is an `innerText` approximation of Word's CF_UNICODETEXT. Mode-specific `[M]` checks: emphasis and structure kept (merge), destination font/size/colour applied, no rich structure and line breaks kept (text / shift). Baseline run with the demo's Markdown auto-conversion **off** (to isolate the core engine, matching the library default); a second run with demo defaults isolates F‑15. | `results/` (baseline, 216 runs), `results-demo-defaults/` |
| 4 Outlook kit | Same harness bundled CSP/Trusted‑Types‑safe (no eval) for OWA/Monarch; Playwright‑over‑CDP runner; real-paste recorder; clipboard capture page; Word source documents; demo-vs-Outlook attribution diff; code checklist. Self-tested against the demo with CSP **enforced**: identical results. | `outlook/` |

Attribution rule used throughout: fails in demo **and** Outlook → RoosterJS; fails **only** in Outlook → Outlook
integration; fails only in demo → Outlook mitigates (or environment). Real-paste recordings are replayed in the demo
with the identical clipboard payload to apply the same rule to real content.

## 3. Quality matrix (RoosterJS demo, "keep source formatting" paste)

| Category | Word Desktop | Word for the web |
|---|---|---|
| Text formatting (bold/italic/underline/strike/colours/highlight/fonts/sizes/sup/sub) | 🟡 20/23 – small caps, all caps, `vertical-align` raise lost (F‑01) | 🟡 33/38 – sup/sub lost on plain content (F‑11); pseudo-fonts & `pre-wrap` leak (F‑12) |
| Paragraph (alignment, indents, spacing, line height) | 🟡 14/15 – hanging indent lost (F‑02) | 🟢 |
| Styles / headings / title / quote | 🟢 15/15 | 🟢 10/10 |
| Bullet & numbered lists, multi-level, restart/continue | 🔴 113/124 – number formats (F‑03), custom bullets (F‑04), indentation (F‑05) | 🟢 33/33 |
| Tables (grid, shading, merged, nested, list in cell) | 🟡 53/53 checks, but wide tables overflow (F‑06, WD‑15) | 🟡 23/24 – negative margin / white wrapper kept (F‑11); wide table overflow |
| Images | 🔴 20/26 – text + picture → broken `file:///` (F‑07); picture-only copy works | 🟡 9/11 – CDN image URL kept; recipient visibility unknown (F‑14) |
| Links, bookmarks, footnotes, TOC | 🟡 19/22 – dead `#_Toc` / bookmark anchors (F‑08), TOC field code visible (F‑09) | 🟢 |
| Comments / tracked changes | 🟢 18/18 (comments dropped; deletions shown struck through, F‑10 minor) | 🟢 9/9 |
| Text boxes, shapes, equations, charts, SmartArt | 🔴 5/9 – fallback images are `file:///` (F‑07) | n/a |
| RTL / CJK / emoji / symbols | 🟢 21/21 | 🟢 9/9 |
| Empty paragraphs, borders, shading | 🟢 | 🟡 stray `&nbsp;` at paragraph ends (F‑13, cosmetic) |
| Large documents (~40 pages) | 🟢 207 ms | 🟢 380 ms (2 MB → 0.4 MB) |
| Real captures (GitHub issues / e2e) | 🟢 except RD‑03 (capture lost Word `<head>` → generic path) and RD‑03W (F‑05) | 🟢 |

🟢 no issue · 🟡 visible but content preserved · 🔴 content meaning or visibility affected.
Outlook columns (OWA, Monarch): fill from `outlook/RESULTS-TEMPLATE.md` after running the kit.

## 3a. Paste-mode matrix (RoosterJS demo)

How each mode is triggered: **Keep Source** = Ctrl+V (RoosterJS default `normal`); **Merge** / **Text Only** = Ctrl+V,
then the paste-options callout ("Paste text and merge format (M)" / "Paste text (T)" in RoosterJS; Outlook's
wording may differ, e.g. "Merge formatting" / "Keep text only"); **Ctrl+Shift+V** = the browser hands the editor
`text/plain` only, so no paste option is shown. Fixtures whose clipboard has no text (WD‑17 picture-only) count as n/a
in Merge/Text Only.

| | Keep Source (Ctrl+V) | Merge Formatting | Text Only | Ctrl+Shift+V |
|---|---|---|---|---|
| Checks passed (baseline, Markdown auto-conversion off) | 518/556 (93 %) | 582/590 (99 %) | 537/537 | 486/486 |
| Clean fixtures (of 54) | 36 | 49 | 54 | 54 |
| With demo defaults (Markdown auto-conversion on, F‑15) | 500/556 | 577/590 | 537/537 | 485/486 |
| Lists / tables / images / links | kept (F‑03/04/05 list defects; F‑07 images) | kept, same counts as Keep (ol 40, ul 98, li 493, table 33, img 7, a 8) and **same list defects F‑03/04/05** | removed – text lines only | removed – text lines only |
| Headings / Title / Quote style | kept (49 headings) | **flattened** to body paragraphs (0 headings; WD‑03, WD‑30, RD‑03/03W/06) | removed | removed |
| Bold / italic / underline / strike | kept | kept | removed | removed |
| Font family / size / colour | source (73 / 81 / 74 distinct per-fixture combos) | destination (one font and size per fixture; link blue kept) | destination | destination |
| Highlight / shading / sub-, superscript | kept (F‑01/F‑11 exceptions) | **dropped** (8 and 2 fixtures) | dropped | dropped |
| `file:///` pictures (text + picture) | broken (F‑07) | broken (F‑07, WD‑16/18/24) | not inserted | not inserted |
| Line breaks / paragraphs | kept | kept | kept (≥ 90 % of lines) | kept |

Interpretation:
- **Merge Formatting inherits the structural findings.** Re-running the Keep-mode fixture checks on Merge output
  (`run-demo.mjs --modes merge --all-checks`) shows the same list/paragraph defects: number formats (F‑03, WD‑08 5/6),
  custom bullets (F‑04, WD‑09), list indentation (F‑05, WD‑04, RD‑03W), hanging indent (F‑02), `pre-wrap` leak
  (F‑12), and `file:///` pictures (F‑07). Only the character-level findings disappear, because Merge discards those
  formats anyway (F‑01, F‑11 sub/superscript; see F‑16). The `[M]` checks in the matrix test what Merge is *supposed*
  to do (keep emphasis + structure, apply compose font), hence its higher score.
- **Text Only and Ctrl+Shift+V behave correctly** in RoosterJS (no structure, compose font, line breaks kept) unless a
  host enables Markdown auto-conversion (F‑15).
- Merge Formatting is the mode most likely to match "make it look like the rest of my email": the gaps are headings
  (by design: `preserveParagraphDecorator` is off) and sub/superscript (not part of the semantic format kept by
  `mergeModel`'s `keepSourceEmphasisFormat`).

## 4. Findings

Evidence for every finding: `results/gallery.html#<fixture>` (checks, output HTML) and `results/montage/<fixture>.png`
(source vs. result). Code paths are relative to `roosterjs/packages/roosterjs-content-model-plugins/lib/paste/`
unless noted.

### F‑03 Word numbering formats collapse to decimal — RoosterJS · High
*Evidence:* WD‑08 (5 failing checks). `A.`, `I.`, `(a)` render as `1.`; legal `1.1.` renders as a nested `1.`.
WD‑06 (1./a./i.) passes only because it equals RoosterJS's per-depth default cycle.
*Root cause* `WordDesktop/processWordLists.ts › getBulletFromMetadata()`:
1. With `mso-level-text` (always present in real Word output), the template is turned into e.g. `"${UpperAlpha}. "`,
   but `OrderedListStyleMap` stores the dot styles as native CSS names (`upper-alpha`, `upper-roman`, `decimal`,
   `lower-alpha`) → `getListStyleTypeFromString` returns `undefined` → default numbering.
2. `.replace('\\', '')` is not global, so `\(%1\)` becomes `(${LowerAlpha}\)` and never matches.
3. The fallback switch (no `mso-level-text`) has no `alpha-upper` case.
4. Multi-placeholder templates (`%1.%2.`) are not representable.
*Fix:* normalise `%n.` templates to native names, use global replaces, add `alpha-upper`, and for unsupported
templates keep Word's rendered marker text as `list-style-type: "<text> "` (the code already does this for headings).

### F‑05 List indentation wrong (doubled, or children left of parent) — RoosterJS · High
*Evidence:* WD‑04 (level 1 at 88 px; Word 48 px), RD‑03W (real GitHub capture: level‑2 bullets render left of
level 1), A/B test: the same 0.75in indent renders 40 px deeper when Word writes it as `.75in` instead of `54pt`.
*Root cause* `WordDesktop/processWordLists.ts › wordListPaddingParser()`:
1. `parseInt(element.style.marginLeft) != 0` treats `0.5in`, `0.75in`, `0.25in` as zero, so the `<ul>/<ol>` keeps its
   40 px default padding on top of the `li`'s inline margin → indent doubled for sub‑1‑inch margins.
2. When padding *is* zeroed (pt values, ≥1in), level‑1 `li` keeps its absolute `margin-left` while for
   `wordLevel > 1` both the item margin and list padding are deleted → the nested list gets the default 40 px
   relative to a parent with no padding, i.e. left of the level‑1 text.
*Fix:* use `parseFloat`/`parseValueWithUnit`; compute nested margins relative to the parent level
(`margin(level n) − margin(level n−1)`) instead of deleting them.

### F‑07 Pictures copied together with text are broken (`file:///`) — Outlook (host) / RoosterJS gap · High
*Evidence:* WD‑16, WD‑18 (also when `image/png` is on the clipboard), WD‑24 (equation/chart fallback images).
WD‑17 (picture-only selection) works because the `image/png` clipboard item is used.
*Why:* Word Desktop's CF_HTML references temp files (`file:///C:/Users/…/clip_image002.png`) that browsers cannot
read. The bytes are only in the RTF flavour (`\pict` groups). RoosterJS ignores `text/rtf` (no code path reads it) and
`linkParser.ts` only removes `file:///` *links*, not images.
*Fix options:* (a) Outlook `beforePaste` handler: parse `\pict` from `clipboardData.rawHtml`/RTF and replace
`file:///` `src` in order (check first whether client-web already has such code – `CHECKLIST.md` §4); (b) Monarch can read
the files natively (they exist on disk at paste time); (c) upstream a RoosterJS option to provide an RTF image
extractor; at minimum remove broken images or show a placeholder.

### F‑11 Word for the web content without lists/images is treated as generic HTML — RoosterJS · Medium
*Evidence:* WO‑01/02/07/10/11 detected as `default`. WO‑13 (WO‑01 + one list item → detected as `wacComponents`)
passes superscript/subscript, proving the cause is detection. Visible effects: superscript/subscript lost (WO‑01),
white-background wrapper and `margin:-5px` kept on tables (WO‑07).
*Root cause:* `pasteSourceValidations/constants.ts › WAC_IDENTIFY_SELECTOR` only matches list containers, images,
comments and table *editing handles*; plain WAC markup (`div.OutlineElement`, `p.Paragraph[paraid]`,
`span.TextRun`, `span.EOP`) is not included. *Fix:* add those classes (or `[data-ccp-props]`) to detection.

### F‑04 Custom bullets become a disc — RoosterJS · Medium
*Evidence:* WD‑09 (Wingdings ✔, ➢, ▪ → •). The Symbol/Wingdings code point is known (`mso-level-text` +
`font-family` on the marker span) but only `UnorderedListStyleMap` shapes are supported. *Fix:* map common
Wingdings/Symbol code points to Unicode and emit `list-style-type: "✔ "`.

### F‑02 Hanging indents removed — RoosterJS (by design) · Medium
*Evidence:* WD‑02. `parsers/removeNegativeTextIndentParser.ts` deletes every negative `text-indent`, so the
first-line-out layout (bibliographies, definitions, numbered paragraphs not using lists) becomes a plain block
indent. *Fix:* keep negative indent when `margin-left` ≥ |indent| (a negative indent can only clip text when it
exceeds the left margin).

### F‑01 Small caps, all caps, raised text dropped — RoosterJS · Low/Medium
*Evidence:* WD‑01. No segment format handler exists for `font-variant`/`text-transform`; `vertical-align: super`
without a smaller font size is not treated as superscript (`roosterjs-content-model-dom/.../superOrSubScriptFormatHandler.ts`).
Real `<sup>/<sub>` from Word work. Impact: headings/titles whose style uses caps lose them.

### F‑06 Wide tables overflow the compose width — RoosterJS / Outlook · Medium
*Evidence:* WD‑15 (9in table), WO‑06. Fixed Word widths are kept; nothing fits the table to the container. Outlook
may already constrain this with compose CSS – check with the kit.

### F‑08 / F‑09 TOC and bookmarks — RoosterJS · Low
WD‑19, WD‑29: `#_Toc…`/bookmark links kept although targets are lost (dead links in the email); TOC field code text
(`PAGEREF _Toc1 \h`, normally `display:none`/`mso-hide:all`) becomes visible.

### F‑10 Tracked changes — RoosterJS · Low
WD‑21: deletions are kept as struck-through text and insertions wrap block content in `<ins>`. Arguably correct
("what you see"), but users usually expect the accepted view.

### F‑12 / F‑13 Word Online residue — RoosterJS · Cosmetic
`_MSFontService`, `_EmbeddedFont` pseudo-font names and `white-space: pre-wrap` survive on both WAC and default paths;
trailing EOP `&nbsp;` on paragraphs (WO‑10).

### F‑14 Word for the web image URLs — Inconclusive
WO‑08: `https://…officeapps.live.com/…` image URLs are kept as remote `src`. They were blocked in the sandbox; in
reality they may be auth/session-bound and expire, i.e. visible to the sender but broken for recipients. Verify with
a real recording + sending to an external mailbox, and check whether Outlook downloads and inlines them (CHECKLIST §4).

### F‑15 Markdown auto-conversion rewrites Word lists and Ctrl+Shift+V text — RoosterJS (optional plugin) · High if enabled
`MarkdownPastePlugin` (`roosterjs-content-model-markdown`, added Aug 2026; `autoConversion` defaults to **false**, the
demo turns it on) re-runs every native paste through `isPastedContentMarkdown`: if `text/plain` *looks* like Markdown
(`1. x`, `- x`, `* x`, `# x`, `> x`, `|a|b|`, `**b**`) and the HTML is a "thin wrapper" (only `div/p/br/span`
with class/style), the HTML paste is discarded and the **plain text is parsed as Markdown** instead.
- Word Desktop classic lists (`<p class=MsoListParagraph style='mso-list:l0 level1 lfo1'>` + spans) qualify as thin
  wrappers once `<o:p>` is removed by the HTML sanitiser (the demo's DOMPurify `trustedHTMLHandler` does), and Word's
  CF_UNICODETEXT for lists is `1.<TAB>Number one` / `-<TAB>Dash`. Result (WD‑05…09, Keep **and** Merge): the real
  `<ol>/<ul>` is replaced by plain `<div>`s containing typed `1.`/`•` text in the compose font, so list continuation,
  indentation and the Word font are lost (`results-demo-defaults/montage/WD-05.png`). Content with other tags (`<b>`,
  `<table>`, Word Online) or with `•<TAB>` bullets is not affected.
- Ctrl+Shift+V (user explicitly asked for plain text) is also converted: RD‑01's text became `<ol><li>…`.
- Not triggered by the Text Only / Merge callout options (no `pasteNativeEvent`).
- Fix options: skip auto-conversion when `clipboardData.rawHtml` shows an Office source
  (`ProgId=Word.Document`, `mso-list`), treat `mso-*` styles as formatting in `isThinWrapperOfPlainText`, and do not
  convert when `text/html` is absent (Ctrl+Shift+V). Code: `markdown/lib/plugins/MarkdownPastePlugin.ts:91–110`,
  `publicApi/isPastedContentMarkdown.ts`.
- Outlook: impact depends on whether compose registers the plugin with `autoConversion: true` and whether its
  sanitiser strips `<o:p>` (CHECKLIST §2, §5). The kit detects it either way (compare WD‑05…09 Keep/Merge and RD‑01
  Ctrl+Shift+V).

### F‑16 Merge Formatting flattens headings and drops sub/superscript, highlight, shading — RoosterJS (by design) · Low
`mergeFormat` → `mergeModel(..., { mergeFormat: 'keepSourceEmphasisFormat' })`: only bold/italic/underline/strike
survive; font, size, colour come from the insertion point; the paragraph decorator (`h1`–`h6`, Title, Quote) is removed
unless `preserveParagraphDecorator` is set; block background removed; `superOrSubScriptSequence` and highlight are not
in the kept semantic format. All 49 headings in the corpus become body text in Merge mode; WD‑01/WO‑13 lose sub- and
superscript (H₂O → H2O, E=mc² → E=mc2), which can change meaning. Consider keeping sub/superscript (semantic, not
visual) in `keepSourceEmphasisFormat`. Code: `roosterjs-content-model-dom/lib/modelApi/editing/mergeModel.ts`.

### Observations (not defects)
- Line-height 115 % → 1.38 (intentional ×1.2 scaling in `paste.ts`). Bullet `li` elements carry
  `font-family: Symbol/Wingdings` (by design); verified that typing after the list keeps the body font.
- Paste-options callout: while it is open, a new paste that is *not* preceded by a key press (e.g. a script, or a
  paste the host triggers itself) does not refresh its stored clipboard, so choosing an option re-pastes the
  previous clipboard (`roosterjs-react/lib/pasteOptions/plugin/createPasteOptionPlugin.ts:41`, contentChanged is only
  handled when no pane is open). Real Ctrl+V dismisses the pane first, so users are not affected; the harness now
  sends the same key events.
- A capture that lost Word's `<head>` (RD‑03, re-serialised by a browser/tool) falls back to generic HTML: list glyphs
  become Symbol-font text and no real list is built. Real Word clipboards include the head; any Outlook sanitizer that
  strips `<html>`/`<meta>`/`<style>` before RoosterJS would cause exactly this degradation (CHECKLIST §5).

## 5. Recommendations (prioritised)

| # | Action | Owner | Effort | Fixes |
|---|---|---|---|---|
| 1 | Run the Outlook kit in OWA and Monarch (scripted + 10–20 real recordings incl. Word Online and images); fill `RESULTS-TEMPLATE.md` | Outlook | S | turns this report into an OWA/Monarch matrix |
| 2 | Confirm RoosterJS version in client-web ≥ 9.62.0 (OWA and Monarch) | Outlook | S | Word Online formatting/heading fixes |
| 3 | Fix list numbering format mapping (`getBulletFromMetadata`) | RoosterJS | S | F‑03 |
| 4 | Fix list indentation (`wordListPaddingParser`, nested margins) | RoosterJS | S | F‑05 |
| 5 | Recover `file:///` images from RTF `\pict` (OWA) / disk (Monarch), or upstream an extractor hook | Outlook (+RoosterJS hook) | M | F‑07 |
| 6 | Extend Word Online detection selector | RoosterJS | S | F‑11 |
| 7 | Custom bullet mapping; keep valid hanging indents; small-caps/all-caps handlers | RoosterJS | S–M | F‑04, F‑02, F‑01 |
| 8 | Fit wide tables to compose width (option) | RoosterJS/Outlook | M | F‑06 |
| 9 | Drop dead `#` links and hidden TOC field text; strip WAC pseudo-fonts | RoosterJS | S | F‑08/09/12 |
| 10 | If Outlook enables Markdown paste: disable `autoConversion` for Office sources and Ctrl+Shift+V (or upstream the fix) | Outlook / RoosterJS | S | F‑15 |
| 11 | Keep sub/superscript in Merge Formatting; document that Merge flattens headings | RoosterJS | S | F‑16 |
| 12 | Add the corpus to RoosterJS e2e/unit tests (fixtures are self-contained HTML strings with executable checks) | RoosterJS | S | regression safety |

## 6. Draft upstream RoosterJS issues (not filed)

1. **Word Desktop paste: numbered list formats A./I./(a)/1.1 rendered as decimal.** Repro: WD‑08 HTML. Expected
   upper-alpha / upper-roman / `(a)` / `1.1.`. Cause and fix: F‑03 (4 points). Check duplicates first.
2. **Word Desktop paste: wrong list indentation (`parseInt('0.5in') == 0`, nested level shallower than parent).**
   Repro: WD‑04, RD‑03W (body from #3164 capture). Cause/fix: F‑05.
3. **Word Online detection misses content without lists/images/table handles.** Repro: WO‑01 vs WO‑13. Fix: F‑11.
4. **Word Desktop custom bullets (Wingdings/Symbol) collapse to disc.** Repro: WD‑09.
5. **Negative text-indent always removed (hanging indent lost).** Repro: WD‑02.
6. **No handling for `font-variant: small-caps` / `text-transform: uppercase`.** Repro: WD‑01.
7. **Hidden TOC field codes become visible; dead `#_Toc` links kept.** Repro: WD‑29, WD‑19.
8. **Feature request: hook to resolve `file:///` images (RTF `\pict` extractor) on Word Desktop paste.** Repro: WD‑16/18.
9. **Markdown auto-conversion replaces Word Desktop lists with typed numbers and converts Ctrl+Shift+V text into
   lists.** Repro: WD‑05 HTML + `1.\tNumber one` text with `autoConversion: true`; RD‑01 text-only paste. Fix: F‑15.
10. **Merge format paste drops sub/superscript.** Repro: WD‑01 Merge. Fix: F‑16.

## 7. Limitations

- **Outlook not executed here** (no tenant / client-web access). The kit is self-tested on the demo with CSP and
  Trusted Types enforced; selectors for the compose body (`div[contenteditable][aria-label="Message body"]`, role
  textbox fallback) may need `--selector` on localized UIs.
- **Synthetic clipboard:** the paste event carries byte-exact clipboard flavours; a real Ctrl+V test confirmed the
  browser delivers the same HTML. OS/Monarch-native clipboard transformations are only covered by the recorder.
- **Synthetic Word markup** reproduces Word 365's CF_HTML structure from real samples; real captures (11) behaved
  consistently with it. Word Online markup changes frequently – real recordings should be added via the kit.
- Paste modes: Keep Source, Merge, Text Only and Ctrl+Shift+V are covered; "Paste as image" is not. Merge/Text Only
  are applied through the RoosterJS paste-options callout; Outlook's own callout wording may differ (the kit matches
  several wordings and accepts `--option-label-*`). Synthetic `text/plain` approximates Word's CF_UNICODETEXT
  (`innerText`; Word uses `1.<TAB>` for list numbers where the approximation uses spaces) — real recordings remain the
  ground truth for Text Only / Ctrl+Shift+V and F‑15.
- Rendering was on Linux Chromium (fonts substitute Aptos/Segoe); geometric checks use relative positions.
- Receiving side (how the sent HTML renders in Outlook desktop/Word engine, Gmail) is not covered.

## 8. Deliverables (all under `files/analysis/`)

| Path | Content |
|---|---|
| `REPORT.md` | this report |
| `results/gallery.html`, `results/results.json`, `results/montage/` | demo baseline, 54 fixtures × 4 paste modes (Markdown auto-conversion off): per-run checks, output HTML, screenshots; montages for Keep Source |
| `results-demo-defaults/` | same with the demo's default options (Markdown auto-conversion on) – evidence for F‑15; `results.json`, `gallery.html` and F‑15 montages (per-run screenshots omitted from the package, regenerate with `node run-demo.mjs --out results-demo-defaults`) |
| `fixtures/corpus.mjs`, `fixtures/templates.mjs`, `fixtures/real/` | 54 fixtures with executable checks |
| `harness/harness.js` | in-page paste harness (portable) |
| `run-demo.mjs` | demo runner (`--only`, `--modes keep,merge,text,shift`, `--disable-demo-plugins markdownPaste`, `--fixtures <captures.json>` for replaying real captures) |
| `outlook/` | OWA/Monarch kit: `README.md` (how to run), `wph-outlook.js`, `run-outlook.mjs`, `clipboard-capture.html`, `CHECKLIST.md`, `RESULTS-TEMPLATE.md` |
| `word-docs/` | 30 Word Desktop fixtures as `.htm` documents + `INDEX.md` for real copy/paste |
| `tools/compare.mjs` | demo-vs-Outlook attribution diff (`compare.md` + side-by-side `compare.html`) |
| `tools/dump.mjs`, `tools/montage.py`, `tools/probe-*.mjs`, `tools/export-word-docs.mjs` | triage helpers |

Reproduce the demo run: use the prebuilt demo in `roosterjs/dist/deploy` (scripts vendored locally, charset meta added);
serve it (`python3 -m http.server 8765` in `dist/deploy`), then `node run-demo.mjs --disable-demo-plugins markdownPaste`
(baseline) and `node run-demo.mjs --out results-demo-defaults` (F‑15).
