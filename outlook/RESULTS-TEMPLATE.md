# Outlook paste results — fill-in template

## Environment
| | OWA | Monarch |
|---|---|---|
| Date | | |
| Build / version (Settings › About, or `__wpo.env()`) | | |
| Browser / WebView2 version | | |
| RoosterJS version in bundle (CHECKLIST §1) | | |
| Tenant / ring (prod, dogfood, SDF) | | |
| Compose font setting | | |
| Word Desktop version (File › Account) | | |
| Word Online (date) | | |

## Scripted corpus (path A/B)
| | OWA | Monarch |
|---|---|---|
| Checks passing (`results.json`) | / | / |
| `compare.mjs` totals: RoosterJS / Outlook / Outlook mitigates | | |
| Fixtures with FATAL / script errors | | |
| Paste-options callout labels seen (`modeVia` / "candidates") | | |

Per paste mode (run summary table / `compare.md` per-mode totals; demo baseline in brackets):

| Mode | Demo baseline | OWA checks | OWA Outlook-only fails | Monarch checks | Monarch Outlook-only fails |
|---|---|---|---|---|---|
| Keep Source Formatting (Ctrl+V) | 518/556 | | | | |
| Merge Formatting (callout) | 582/590 | | | | |
| Text Only (callout) | 537/537 | | | | |
| Ctrl+Shift+V (text/plain only) | 486/486 | | | | |

Outlook-only failures (from `compare.md`):

| Fixture [mode] | Check | OWA | Monarch | Notes / screenshot |
|---|---|---|---|---|
| | | | | |

## Real clipboard recordings (path C)
| Rec | Source (Word Desktop / Word Online) | Content | Paste mode | Env | detected | Outlook vs demo replay differences | Verdict (RoosterJS / Outlook / Word) |
|---|---|---|---|---|---|---|---|
| REC-01 | | | keep / merge / text / shift | OWA | | | |

## Findings confirmation
| Finding (REPORT.md) | Demo | OWA | Monarch | Comment |
|---|---|---|---|---|
| F-01 small caps / all caps / super via `vertical-align` | ❌ | | | |
| F-02 hanging indent | ❌ | | | |
| F-03 number formats | ❌ | | | |
| F-04 custom bullets | ❌ | | | |
| F-05 nested indent | ❌ | | | |
| F-06 wide table | ❌ | | | |
| F-07 `file:///` images (text + picture) | ❌ | | | |
| F-08 dead bookmark/TOC links | ❌ | | | |
| F-09 hidden field codes visible | ❌ | | | |
| F-11 WO plain content → `default` (super/sub lost) | ❌ | | | |
| F-14 Word Online image URLs (recipient view) | ? | | | |
| F-15 Markdown auto-conversion (WD-05…09 Keep/Merge lose lists; RD-01 Ctrl+Shift+V becomes a list) | ❌ only with demo defaults | | | |
| F-16 Merge: headings flattened, sub/superscript dropped | ❌ (by design) | | | |

## Code-inspection answers (CHECKLIST.md)
| § | Answer | Link (file/line, PR, bug) |
|---|---|---|
| 1 version | | |
| 2 PastePlugin options, `defaultPasteType`, paste-options UI labels, MarkdownPastePlugin | | |
| 3 beforePaste handlers | | |
| 4 images / Monarch bridge | | |
| 5 sanitizers / TT | | |
| 6 compose CSS / send | | |
| 7 flags / telemetry / bugs | | |
