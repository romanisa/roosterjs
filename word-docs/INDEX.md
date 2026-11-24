# Word source documents

Open each `.htm` in Word Desktop, check it looks like the description, then Ctrl+A → Ctrl+C → paste into Outlook with `__wpo.startRecording({note:"<id>"})` active.
Images that reference `file:///` are intentionally missing here — insert any picture in Word to reproduce WD-16/18/24.

| File | Category | What to check after paste |
|---|---|---|
| [WD-01.htm](WD-01.htm) | Text formatting | Character formatting (bold/italic/underline/strike/colors/highlight/fonts/sizes/super/sub/caps) — bold kept; italic kept; underline kept; strikethrough kept; red color kept; highlight kept; Times font kept; Courier font kept; 8pt size kept; 24pt size kept; default font = Aptos 12pt (source); superscript kept; subscript kept; vertical-align:super span kept; small caps kept; all caps kept; theme color kept |
| [WD-02.htm](WD-02.htm) | Paragraph | Alignment, indents, line spacing, spacing before/after — center; right; justify; left indent 0.5in (48px); first-line indent 48px; hanging indent; double spacing > single; space before 24pt (32px); MsoNormal spacing after 8pt (~11px) |
| [WD-03.htm](WD-03.htm) | Styles | Title, Heading 1-3, Quote (styles defined only in global CSS) — Title 28pt (~37px); H1 kept as heading; H1 color #0F4761; H1 20pt (~27px); H1 not bold (Word style normal weight); H2 16pt (~21px); H3 color; Quote italic; Quote centered |
| [WD-04.htm](WD-04.htm) | Lists | Simple bullet list (classic Word list paragraphs) — one UL; 3 LI; no leaked bullet glyph text; marker visible (disc); list indent reasonable (<80px); paragraph after list not in list |
| [WD-05.htm](WD-05.htm) | Lists | Simple numbered list — one OL; 3 LI; decimal; no leaked "1." text; starts at 1 |
| [WD-06.htm](WD-06.htm) | Lists | Multilevel numbered list 1./a./i. — 6 LI; 3 nesting levels; level2 lower-alpha; level3 lower-roman; Level1 B renders "2."; Level2 B renders "b." |
| [WD-07.htm](WD-07.htm) | Lists | Numbering continue / restart / start-at — continued list renders 3; continued list renders 4; restarted list renders 1; start-at renders 5; start-at renders 6 |
| [WD-08.htm](WD-08.htm) | Lists | Number formats: A. / I. / 1) / (a) / 1.1. legal — A. renders upper-alpha; A. (no mso-level-text) renders upper-alpha; I. renders upper-roman; 1) format; (a) format; 1.1. legal numbering |
| [WD-09.htm](WD-09.htm) | Lists | Custom bullets (Wingdings check, arrow, dash, picture-like) — 4 UL; check bullet shown as ✔ (or similar); arrow bullet shown as arrow; dash bullet shown as dash; square bullet shown as square; no Wingdings glyph letters leaked as text |
| [WD-10.htm](WD-10.htm) | Lists | HTML-mode lists (<ul><li class=MsoNormal mso-list>) nested, as emitted for docs created online — nested item depth 2; HtmlList two at depth 1; ol renders 2; 5 LI |
| [WD-11.htm](WD-11.htm) | Lists | List inside a table cell — list inside td; 2 LI; no leaked glyph |
| [WD-12.htm](WD-12.htm) | Tables | Simple 3x3 grid table — 1 table; 3 rows; 9 cells; cell borders visible; outer border complete (A1 has left & top-or-above); column width ~223px (155.8pt content + 2x5.4pt padding); header bold |
| [WD-13.htm](WD-13.htm) | Tables | Styled table: header shading, banding, merged cells, alignment — colspan=2 kept; rowspan=2 kept; header shading; header white text; band shading; vertical middle; centered cell text |
| [WD-14.htm](WD-14.htm) | Tables | Nested table — 2 tables; inner table inside cell |
| [WD-15.htm](WD-15.htm) | Tables | Wide table (9 in, 8 columns) - wider than compose pane — table present; 16 cells; all text present; table fits editor width (no horizontal overflow) |
| [WD-16.htm](WD-16.htm) | Images | Text + inline picture (file:/// temp path, VML fallback) — text kept; img element present; image loads (not file:///); no duplicate image (VML+IMG) |
| [WD-17.htm](WD-17.htm) | Images | Picture-only selection (HTML + image/png on clipboard) — exactly one img; image loads (data/blob, not file:///) |
| [WD-18.htm](WD-18.htm) | Images | Text + picture with image/png also on clipboard (Office bitmap rendering) — text kept (HTML chosen over bitmap); image loads |
| [WD-19.htm](WD-19.htm) | Links & references | Hyperlinks, mailto, bookmark link, file link, footnote — web link kept; mailto kept; link styled (underline/blue); file link neutralized (security); footnote ref kept; footnote body kept; bookmark link not pointing to dead anchor |
| [WD-20.htm](WD-20.htm) | Review | Comments (anchors + comment list) are dropped — commented text kept; comment marker [JD1] removed; comment body removed; no event handler attrs |
| [WD-21.htm](WD-21.htm) | Review | Tracked changes (insertions/deletions) with Track Changes on — inserted text present; deleted text not shown as normal text |
| [WD-22.htm](WD-22.htm) | Layout | Page break, section break, soft line breaks, tabs — soft breaks kept (2 <br> in para); tab whitespace kept; content after page break; content after section break; no huge empty gaps (<= 3 blank blocks) |
| [WD-23.htm](WD-23.htm) | Layout | Text box / shape (VML + absolute-positioned fallback) — textbox text kept once; no absolute positioning (overlap); textbox does not overlap following text |
| [WD-24.htm](WD-24.htm) | Objects | Equation (OMML with image fallback) and SmartArt/chart (image fallback) — surrounding text kept; equation visible (image loads or text); chart visible (image loads) |
| [WD-25.htm](WD-25.htm) | International | RTL (Arabic/Hebrew) and CJK paragraphs — Arabic text intact; Arabic paragraph RTL; Hebrew paragraph RTL; Arabic right aligned; Japanese intact + font; Chinese intact |
| [WD-26.htm](WD-26.htm) | International | Emoji and Wingdings/Symbol characters — emoji intact; Wingdings smiley not shown as plain "J"; typographic symbols intact |
| [WD-27.htm](WD-27.htm) | Layout | Empty paragraphs / blank lines and paragraph borders+shading — 2 blank lines preserved; paragraph shading kept; paragraph border kept |
| [WD-28.htm](WD-28.htm) | Lists | Numbered headings (Heading 1/2 with outline numbering) — "1.1" marker shown; "2" marker shown; heading color kept; heading size kept (20pt) |
| [WD-29.htm](WD-29.htm) | Links & references | Table of contents (field codes, hidden text, dotted tab leaders) — TOC text kept; hidden field code not visible; no dead #_Toc link |
| [WD-30.htm](WD-30.htm) | Performance | Large document (~40 pages: 240 paras, 200 bullets, 10 tables) — all content pasted; paste completes < 3s |
