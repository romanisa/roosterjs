# client-web code-inspection checklist (Word → compose paste)

The `client-web` repo (Azure DevOps) was not reachable from the analysis environment, so these are the questions the
demo results raise about the Outlook integration. Each item: **what to search**, **what to look for**, **why it
matters** (finding IDs refer to `../REPORT.md`). Record answers in `RESULTS-TEMPLATE.md`.

## 1. RoosterJS version actually shipped
- [ ] Search `package.json` / lock files for `roosterjs`, `roosterjs-content-model-plugins`, `roosterjs-content-model-core`
      (OWA and Monarch may differ if Monarch pins its own build or ships with a lag).
- [ ] Compare with **9.62.0** (analysed). Recent Word-paste fixes and the first version containing them:

| PR | Fix | First npm version |
|---|---|---|
| #3485 | Word Online formatting, empty paragraphs | 9.62.0 |
| #3484 | Word headings layout/font | 9.62.0 |
| #3449 | merge adjacent tables | 9.59.0 |
| #3304 | WAC list margins | 9.48.0 |
| #3283 | WAC EOP filtering | 9.46.0 |
| #3147 | list fixes (#3088/#3139) | 9.36.1 |
| #3062 | font formatting | 9.29.3 |
| #2677 | line-height | 9.4.1 |

   Anything older than 9.62.0 means some demo-passing fixtures may fail in Outlook for version reasons alone.
- [ ] Any patches / forks (`patch-package`, `patches/roosterjs*`, vendored copies)?

## 2. How PastePlugin is constructed
- [ ] Search `new PastePlugin(` — arguments `allowExcelNoBorderTable`, `domToModelForSanitizing`
      (`additionalAllowedTags`, `additionalDisallowedTags`, `styleSanitizers`, `attributeSanitizers`).
      Custom `styleSanitizers` replacing `DefaultSanitizers` can drop/keep CSS differently from the demo.
- [ ] Is OWA using its **own** paste plugin instead of / in addition to RoosterJS's? (search `paste` in the compose
      editor plugin list, `processPastedContentFromWordDesktop`, `getDocumentSource`, `PastePropertyNames`).
- [ ] `EditorOptions.defaultPasteType` / `PasteTypeOrGetter` — is the default `normal` (keep source) as in the demo,
      or `mergeFormat` / plain text under some condition (e.g. per-user setting "paste as plain text", reply/forward)?
- [ ] **Paste-options UI**: does compose show a paste-options callout after Ctrl+V (RoosterJS-react
      `createPasteOptionPlugin` or an Outlook component)? Exact button labels (needed for the kit's
      `--option-label-text` / `--option-label-merge`), which `PasteType` each calls (`asPlainText`, `mergeFormat`,
      `asImage`), and whether a context-menu "Paste as plain text" or Ctrl+Shift+V handler exists in OWA and Monarch.
- [ ] Merge Formatting options: does Outlook pass `preserveParagraphDecorator` or its own `mergeFormat` handling?
      (RoosterJS default flattens headings and drops sub/superscript — F-16.)
- [ ] **Markdown paste (F-15)**: search `MarkdownPastePlugin`, `roosterjs-content-model-markdown`, `autoConversion`,
      `isPastedContentMarkdown`. If registered with `autoConversion: true`, Word Desktop lists can be replaced by typed
      numbers and Ctrl+Shift+V text turned into lists. Record the options and whether it is flighted.
- [ ] `allowedCustomPasteType` — does Outlook read custom flavours (e.g. internal Outlook formats)?
- [ ] `experimentalFeatures` passed to the editor (e.g. `FilterInvisibleUnicode`, `HandleDropInternalContent`).

## 3. `beforePaste` handlers (the main place Outlook can alter results)
- [ ] Search `'beforePaste'` / `PluginEventType.BeforePaste` / `event.domToModelOption` / `event.fragment` /
      `addParser(` / `processorOverride` / `formatParserOverride` across compose plugins.
- [ ] For each handler, note: does it run before/after RoosterJS's Word processing (plugin order), what it strips
      (fonts? colours? sizes? `margin-*`? `list-style-type`?), and whether it forces a default font (Outlook's
      "compose font" setting) on pasted segments — that would mask WD-03/WO-02 heading fonts.
- [ ] Any handler that rewrites `<img>`? (see 4).

## 4. Images
- [ ] `file:///` images from Word Desktop (finding F-07). RoosterJS ignores `text/rtf` and does not recover them.
      Does Outlook? Search `file:///`, `text/rtf`, `\\pict`, `rtfToImages`, `clipboardData.files`, `image` +
      `paste`. If not, this is the single most visible Outlook-side gap (pasting "text + picture" from Word).
- [ ] Monarch: does the native host (C#/C++ WebView2 bridge) read `CF_HTML` / `RTF` / `PNG` from the Windows clipboard
      itself and inject content (search `ClipboardBridge`, `CF_HTML`, `WebView2` + `clipboard`, `HostObject` paste)?
      If so the browser `paste` event is not the whole story → use the recorder (path C) in Monarch.
- [ ] Data-URI / blob images → inline attachment (`cid:`) upload on send: size limits, failures, and what happens to
      Word Online `officeapps`/`sharepoint` image URLs (auth-bound; F-14) — are they downloaded and inlined, or left
      as remote URLs that recipients cannot load?

## 5. Sanitization and policies
- [ ] Trusted Types policy names (`trustedTypes.createPolicy`) and whether paste HTML is passed through DOMPurify or an
      Outlook sanitizer **before** RoosterJS sees it (would strip `<meta>`/`<html xmlns:w>` → Word detection fails →
      `default` branch; compare `detectedSource` in recordings vs demo replay).
- [ ] Does the HTML sanitiser (or `trustedHTMLHandler` / DOMCreator passed to the editor) remove unknown tags such as
      `<o:p>`? Removing them makes Word list paragraphs "thin wrappers" and enables F-15 if Markdown paste is on.
- [ ] Any `<style>` / `mso-` removal before RoosterJS (Word list detection needs `@list l0:level1` CSS for numbering
      formats).

## 6. Rendering in compose and on send
- [ ] Compose CSS that overrides list rendering (`ol`, `ul`, `li` margin/padding, `list-style-position`) – may change
      the nested-indent bug (F-05) outcome.
- [ ] Compose width / `overflow` for wide tables (F-06).
- [ ] Send pipeline: is the HTML further transformed (CSS inlining, `mso-` re-adding, `<p class=MsoNormal>`
      conversion) – check the received message in Outlook desktop (Word renderer) and Gmail.

## 7. Feature flags, telemetry, known bugs
- [ ] Flags touching paste (`paste`, `word`, `wac`, `roosterPaste*`): values in OWA vs Monarch, prod vs dogfood.
- [ ] Telemetry: paste source distribution (`wordDesktop`/`wacComponents`/`default`), paste failures, latency.
- [ ] ADO/ICM bugs tagged paste/Word over the last 6–12 months: map each to F-xx below or mark as new.

## Finding → where it is fixed

| Finding | Owner if confirmed in Outlook | Owner if only in Outlook |
|---|---|---|
| F-01 small caps / all caps / `vertical-align` lost | RoosterJS (Word parsers, sanitizer) | Outlook style sanitizer |
| F-02 hanging indent lost | RoosterJS `removeNegativeTextIndentParser` | – |
| F-03 number formats (A., I., (a), 1.1) → decimal | RoosterJS `getBulletFromMetadata` / `processWordLists` | Outlook `<style>` stripping |
| F-04 custom bullets → disc | RoosterJS | – |
| F-05 nested level less indented than level 1 | RoosterJS `wordListPaddingParser` + level>1 margin deletion | compose list CSS |
| F-06 wide table overflow | RoosterJS (no fit-to-width) / Outlook compose | Outlook |
| F-07 `file:///` images | Outlook (RTF/clipboard image recovery) — RoosterJS has no hook for it today | Outlook |
| F-11 Word Online plain content detected as `default` | RoosterJS detection | – |
| F-15 Markdown auto-conversion replaces Word lists / converts Ctrl+Shift+V text | RoosterJS `MarkdownPastePlugin` / `isPastedContentMarkdown` | Outlook plugin options / sanitiser stripping `<o:p>` |
| F-16 Merge Formatting flattens headings, drops sub/superscript | RoosterJS `mergeModel` (`keepSourceEmphasisFormat`) | Outlook merge options |
