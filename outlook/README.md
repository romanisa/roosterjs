# Outlook (OWA + Monarch) test kit

Everything here runs **on your machine** against a real Outlook compose form. It produces results in the same format as
the RoosterJS demo run (`../results/`), so `../tools/compare.mjs` can attribute every difference to either
**RoosterJS** (fails in demo and Outlook) or **Outlook integration** (fails only in Outlook).

| File | Purpose |
|---|---|
| `wph-outlook.js` | Self-contained bundle: harness + 54 fixtures + runner + recorder. CSP/Trusted-Types safe (no `eval`). Rebuild with `node outlook/build-bundle.mjs`. |
| `run-outlook.mjs` | Playwright driver: attaches to Edge (OWA) or Monarch (WebView2) over CDP, runs all fixtures, screenshots, writes `results.json` + `gallery.html`. |
| `clipboard-capture.html` | Standalone page: paste from Word, download the raw clipboard (`html`/`text`/`rtf`/images) as JSON for replay anywhere. |
| `../word-docs/*.htm` | The Word Desktop fixtures as documents: open in Word, copy, paste into Outlook (real clipboard). |
| `CHECKLIST.md` | Code-inspection checklist for `client-web` (things this environment cannot see). |
| `RESULTS-TEMPLATE.md` | Where to record environment details and outcomes. |

## Paste modes
Every fixture is pasted four ways (results are keyed `WD-08`, `WD-08__merge`, `WD-08__text`, `WD-08__shift`):

| Mode | How the kit does it | What a user does |
|---|---|---|
| `keep` | paste event with `text/html` + `text/plain` (+ rtf/files) | Ctrl+V (Keep Source Formatting = RoosterJS `normal`) |
| `merge` | same paste, then opens the paste-options callout (Ctrl key, or clicks the "(Ctrl)" pill) and clicks the Merge option | Ctrl+V, then paste options, Merge Formatting |
| `text` | same, clicks the Text Only option | Ctrl+V, then paste options, Keep Text Only |
| `shift` | paste event with `text/plain` only (verified to match a real Ctrl+Shift+V) | Ctrl+Shift+V |

Option buttons are matched by label (RoosterJS: "Paste text and merge format", "Paste text"; also "Merge formatting",
"Keep text only", "Paste as plain text"). If Outlook words them differently, the run reports
`no "merge" paste option found (... candidates: ...)`; pass the right label as a regex: `--option-label-merge "..."`,
`--option-label-text "..."` (console: `runAll({modes: ["text"], optionLabel: "..."})`). If Outlook has no
paste-options UI at all, run `--modes keep,shift` and note it in RESULTS-TEMPLATE. Fixture checks (Keep expectations)
run only in `keep`; other modes get `[M]` checks (emphasis/structure kept for merge; compose font, no rich structure,
line breaks kept for text/shift).

Prerequisites (only for the scripted paths): Node 18+, then in `analysis/`: `npm i` and `npx playwright install chromium`.

## A. Scripted run (synthetic paste of the whole corpus) — recommended first

**OWA (Edge):**
```bat
"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe" --remote-debugging-port=9222 --user-data-dir=%TEMP%\owa-wph
:: sign in to https://outlook.office.com, click "New mail" (leave the body empty, no signature if possible)
node outlook\run-outlook.mjs --cdp http://localhost:9222 --out results-owa --label "OWA (Edge)"
node tools\compare.mjs results\results.json results-owa\results.json --out compare-owa
```

**Monarch (new Outlook for Windows):** it hosts OWA in WebView2, which honours this env var:
```bat
:: quit Outlook completely first (also from the tray)
set WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS=--remote-debugging-port=9223
start "" olk.exe
:: open "New mail" – popping it out to a separate window is fine; the runner scans all targets
node outlook\run-outlook.mjs --cdp http://localhost:9223 --out results-monarch --label "Monarch"
node tools\compare.mjs results\results.json results-monarch\results.json --out compare-monarch
```
If the port does not open (the host or a policy can ignore the variable — check `http://localhost:9223/json`), use
path B if your Monarch build exposes DevTools (internal/dogfood builds usually do; ask the Monarch team for the current
switch), otherwise use path C from an internal build.

Notes
- Do **not** send the draft; discard it after the run. Nothing leaves the machine – fixture images are inline data URIs.
- `--modes keep,merge` limits the paste modes (default all four: 4 x 54 pastes, about 10 min).
- `--only WD-08,WD-09` limits the run; `--keep-last` leaves the last paste in the body for manual inspection.
- The compose body is cleared between fixtures with select-all + delete. If a signature/reply header is present,
  remove it first or results will include it (checks are scoped to pasted text, but screenshots are not).

## B. Manual DevTools run (no Node required)
1. Open compose → F12 → *Sources › Snippets* → new snippet → paste the content of `wph-outlook.js` → run (Ctrl+Enter).
   (Pasting 3 MB into the Console also works but is slow; build a smaller bundle with
   `node outlook/build-bundle.mjs --only WD-01,WD-08,WO-04` if needed.)
2. Click into the empty message body, then in the console: `await __wpo.runAll()` (all modes) or
   `await __wpo.runAll({modes: ['keep']})`, or `__wpo.runOne('WD-08', {mode: 'merge'})`.
3. `__wpo.download()` saves `outlook-results.json` → compare with `node tools/compare.mjs results/results.json outlook-results.json`.

## C. Real clipboard (the ground truth) — recorder
Synthetic paste events reproduce the clipboard payload exactly but bypass the browser/OS clipboard. To validate with the
real thing (and to cover Word Online, the Monarch native clipboard path, and real images):
1. Load the bundle (path B step 1), then `__wpo.startRecording({note: 'WD-08 numbering'})`.
   Paste mode: Ctrl+V records `keep`; Ctrl+Shift+V is detected automatically (`shift`, no `text/html`); for Merge /
   Text Only start with `startRecording({note: '...', mode: 'merge'})` (or `'text'`) and the recorder picks that option
   after your Ctrl+V. If it cannot find the option, choose it by hand and call `__wpo.recapture('merge')`.
2. In Word Desktop open `word-docs/WD-08.htm` (or any real document), Ctrl+A, Ctrl+C; Ctrl+V into the compose body.
   Repeat for other content (change `note` by calling `startRecording` again after `stopRecording`).
3. `__wpo.stopRecording(); __wpo.download()` → `outlook-recordings.json` (raw clipboard + Outlook's resulting HTML).
4. Replay the very same clipboard in the RoosterJS demo and diff:
   ```
   node run-demo.mjs --fixtures outlook-recordings.json --out results-replay --disable-demo-plugins markdownPaste
   node tools/compare.mjs results-replay/results.json outlook-recordings.json --out compare-rec
   ```
   Open `compare-rec/compare.html`: Outlook result and demo result side by side. Same defect in both → RoosterJS.
   Only in Outlook → Outlook (plugins, sanitizers, image upload, Monarch clipboard bridge).

Word Online: upload `word-docs/*.htm` (save as .docx first) or real documents to OneDrive, open in Word for the web,
copy, and paste with the recorder on. Also try the **Word Online → Monarch** path, where the clipboard crosses Edge →
Windows clipboard → WebView2.

## Interpreting results
- `detectedSource` shows which RoosterJS branch was used (`wordDesktop`, `wacComponents`, `default`, …). Under
  Trusted Types (OWA) detection is approximated with a regex and labelled `(regex)`.
- `compare.md` matches demo and Outlook runs by fixture **and** mode and gives totals per mode. Use the demo baseline
  (`results/`, Markdown auto-conversion off). If WD-05..09 lose their lists in Keep/Merge or RD-01 `shift` turns into a
  list in Outlook, Outlook has Markdown auto-conversion on (F-15); `results-demo-defaults/` shows the same pattern.
- `[G]` checks are generic (text coverage, broken / `file:///` images, leaked list glyphs, `mso-` styles).
  Text coverage is skipped when Trusted Types prevents parsing the source.
- A fixture that FAILs only on width (`WD-15`) depends on the compose width; check the screenshot.
