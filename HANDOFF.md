# Handoff: Word → Outlook paste analysis

Saved 2026-12-01. Start a new Copilot session by pasting this document in, or open the original session.

## Sessions
- **Original analysis session:** "Word to outlook paste analysis", id `7db16b5f-66ad-45db-aa6c-ddfc6f33f217`. It ran on a remote Linux host and has all the working files.
- **Local test-run session:** "Goal: run the Word→Outlook paste test ki…", id `da44f9c9-ec5f-4631-874e-313b5d466c1d`. It ran the *older* kit. Use a **new** local session for the paste-mode kit.

## Goal
Assess how Word content survives copy-paste into Outlook compose, in OWA and Monarch (client-web repo). Separate RoosterJS library issues from Outlook integration issues by using the RoosterJS demo as the control.

## Where everything is
- **Download (zip):** https://github.com/romanisa/roosterjs/archive/refs/heads/word-paste-analysis-tmp.zip
- **Branch:** `romanisa/roosterjs`, `word-paste-analysis-tmp`. This is an orphan branch on a public fork. Commit `0700690` holds the paste-mode version.
  - **Delete this branch when you're done.** It is public.
- The private repo `romanisa/word-paste-analysis` was not reachable from the agent, so nothing is in it.
- **Key files in the zip:**
  - `REPORT.md` is the main report:
    - §1 Executive summary
    - §3 Keep Source matrix
    - §3a Paste-mode matrix
    - §4 Findings F-01..F-16
    - §5 Recommendations
    - §6 Draft RoosterJS issues (not filed)
  - `outlook/`: the Outlook test kit.
    - `README.md`, `CHECKLIST.md` and `RESULTS-TEMPLATE.md` are the kit docs.
    - `run-outlook.mjs` drives Edge over CDP.
    - `build-bundle.mjs` and `wph-outlook.js` are the injected harness.
    - `clipboard-capture.html` records real Word clipboards.
  - `fixtures/` holds 54 fixtures: 30 Word Desktop, 13 Word Online and 11 real captures.
  - `harness/` holds the harness.
  - `tools/compare.mjs` compares two result sets.
  - `run-demo.mjs` runs the RoosterJS demo.
  - `results/` is the demo baseline with Markdown paste off. Pass counts:

    | Mode | Passed |
    |---|---|
    | Keep | 518/556 |
    | Merge | 582/590 |
    | Text | 537/537 |
    | Shift | 486/486 |

  - `results-demo-defaults/` is the demo with Markdown paste on (F-15 evidence). Pass counts:

    | Mode | Passed |
    |---|---|
    | Keep | 500/556 |
    | Merge | 577/590 |
    | Text | 537/537 |
    | Shift | 485/486 |

## Key conclusions so far
- RoosterJS fidelity is good overall: 93% of checks pass under Keep Source and body text is never lost.
- **Problem areas:**
  - List numbering formats and indentation (F-03/F-04/F-05).
  - `file:///` images from Word Desktop (F-07): RoosterJS never reads RTF `\pict`.
  - Word Online content without lists is not detected as Word Online (F-11/F-12).
  - Paragraph details such as hanging indent, small caps, wide tables and TOC fields.
- **Paste modes:**
  - The earlier synthetic paste was *Keep Source*, not text-only.
  - **Outlook's default is Merge Formatting.** Under Merge:
    - The list defects F-02/03/04/05 and the `file:///` image problem F-07 still apply.
    - F-16 applies: headings are flattened and sub/superscript, highlight and shading are dropped.
    - F-15 (Markdown auto-conversion breaks lists) applies only if Outlook enables `MarkdownPastePlugin({ autoConversion: true })`.
  - Text Only and Ctrl+Shift+V are clean.

## Next steps (pick up here)
1. **Run the Outlook kit locally.** Use a new local Copilot session in a new empty folder. Close the debug Edge window and fully quit Outlook first.

   Give it the local-agent prompt from the original session. In summary, the prompt says:
   - Download and unzip the zip above.
   - For **OWA** (CDP port 9222) and **Monarch** (port 9223):
     - **Run 1** with the default paste (Ctrl+V = Merge). Re-label the `keep` entries as `merge` (dropping the popup-merge entries) into `as-merge.json`, then compare that against the demo `merge` baseline.
     - **Run 2** after the user switches the default to Keep Source, with `--modes keep`. Compare against the demo `keep` baseline.
   - Make real-clipboard recordings with `clipboard-capture.html`, replay them and compare.
   - Check F-15, F-16, F-03/04/05, F-07 and the paste-popup labels.
   - Write `OUTLOOK-RESULTS.md` from `RESULTS-TEMPLATE.md`, including a "Top 5 problems under Merge default" section.
   - Rules: never send drafts, ask before changing settings, stop on errors.
2. **Fold the results back in.** Bring `OUTLOOK-RESULTS.md` and the `compare*.md` files back to Copilot and merge them into `REPORT.md`. That gives an OWA/Monarch vs RoosterJS-demo matrix and classifies each finding as RoosterJS, Outlook, or both.
3. **Code checks in client-web** (see `outlook/CHECKLIST.md`):
   - Confirm the shipped RoosterJS version is ≥ 9.62.
   - Find Outlook `beforePaste` handlers and sanitizers.
   - Check whether `MarkdownPastePlugin` autoConversion is enabled.
   - Check image handling (data-URI to inline attachment, `file:///` recovery).
   - Check Monarch's native clipboard path.
4. **Optional:** file the RoosterJS issues drafted in REPORT §6 (F-03, F-05, F-11, F-15, F-16 and others).
5. **Clean up:** delete the `word-paste-analysis-tmp` branch on `romanisa/roosterjs`.
