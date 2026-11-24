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

Outlook-only failures (from `compare.md`):

| Fixture | Check | OWA | Monarch | Notes / screenshot |
|---|---|---|---|---|
| | | | | |

## Real clipboard recordings (path C)
| Rec | Source (Word Desktop / Word Online) | Content | Env | detected | Outlook vs demo replay differences | Verdict (RoosterJS / Outlook / Word) |
|---|---|---|---|---|---|---|
| REC-01 | | | OWA | | | |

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

## Code-inspection answers (CHECKLIST.md)
| § | Answer | Link (file/line, PR, bug) |
|---|---|---|
| 1 version | | |
| 2 PastePlugin options | | |
| 3 beforePaste handlers | | |
| 4 images / Monarch bridge | | |
| 5 sanitizers / TT | | |
| 6 compose CSS / send | | |
| 7 flags / telemetry / bugs | | |
