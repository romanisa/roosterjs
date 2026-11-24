// Templates that reproduce the clipboard "text/html" payload Chrome exposes for
// Word Desktop (Windows, CF_HTML incl. <head>) and Word Online (WAC) copies.
// Modelled on real captures in fixtures/real/*.json.

export const TEMP = 'file:///C:/Users/user/AppData/Local/Temp/msohtmlclip1/01';

const WORD_HEAD_STYLES = `
 /* Font Definitions */
 @font-face {font-family:"Cambria Math"; panose-1:2 4 5 3 5 4 6 3 2 4;}
 @font-face {font-family:Aptos; panose-1:2 11 0 4 2 2 2 2 2 4;}
 @font-face {font-family:Symbol; panose-1:5 5 1 2 1 7 6 2 5 7;}
 @font-face {font-family:Wingdings; panose-1:5 0 0 0 0 0 0 0 0 0;}
 /* Style Definitions */
 p.MsoNormal, li.MsoNormal, div.MsoNormal
	{mso-style-unhide:no; mso-style-qformat:yes; mso-style-parent:"";
	margin-top:0in; margin-right:0in; margin-bottom:8.0pt; margin-left:0in;
	line-height:115%; mso-pagination:widow-orphan;
	font-size:12.0pt; font-family:"Aptos",sans-serif; mso-ascii-font-family:Aptos;
	mso-ascii-theme-font:minor-latin; mso-fareast-font-family:Aptos;
	mso-font-kerning:1.0pt; mso-ligatures:standardcontextual; mso-ansi-language:EN-US;}
 h1	{mso-style-priority:9; mso-style-qformat:yes; mso-style-link:"Heading 1 Char";
	margin-top:18.0pt; margin-right:0in; margin-bottom:4.0pt; margin-left:0in;
	line-height:115%; page-break-after:avoid; mso-outline-level:1;
	font-size:20.0pt; font-family:"Aptos Display",sans-serif; color:#0F4761;
	mso-font-kerning:1.0pt; font-weight:normal;}
 h2	{mso-style-priority:9; mso-style-qformat:yes; margin-top:8.0pt; margin-right:0in;
	margin-bottom:4.0pt; margin-left:0in; line-height:115%; page-break-after:avoid;
	mso-outline-level:2; font-size:16.0pt; font-family:"Aptos Display",sans-serif;
	color:#0F4761; font-weight:normal;}
 h3	{mso-style-priority:9; margin-top:8.0pt; margin-right:0in; margin-bottom:4.0pt;
	margin-left:0in; line-height:115%; mso-outline-level:3; font-size:14.0pt;
	font-family:"Aptos",sans-serif; color:#0F4761; font-weight:normal;}
 p.MsoTitle, li.MsoTitle, div.MsoTitle
	{mso-style-priority:10; mso-style-qformat:yes; margin-top:0in; margin-right:0in;
	margin-bottom:4.0pt; margin-left:0in; mso-add-space:auto; font-size:28.0pt;
	font-family:"Aptos Display",sans-serif; letter-spacing:-.5pt; mso-font-kerning:14.0pt;}
 p.MsoQuote, li.MsoQuote, div.MsoQuote
	{mso-style-priority:29; mso-style-qformat:yes; margin-top:8.0pt; margin-right:.6in;
	margin-bottom:8.0pt; margin-left:.6in; text-align:center; line-height:115%;
	font-size:12.0pt; font-family:"Aptos",sans-serif; color:#404040; font-style:italic;}
 a:link, span.MsoHyperlink
	{mso-style-priority:99; color:#467886; mso-themecolor:hyperlink; text-decoration:underline; text-underline:single;}
 p.MsoListParagraph, li.MsoListParagraph, div.MsoListParagraph
	{mso-style-priority:34; mso-style-qformat:yes; margin-top:0in; margin-right:0in;
	margin-bottom:8.0pt; margin-left:.5in; mso-add-space:auto; line-height:115%;
	font-size:12.0pt; font-family:"Aptos",sans-serif;}
 p.MsoListParagraphCxSpFirst, li.MsoListParagraphCxSpFirst, div.MsoListParagraphCxSpFirst
	{mso-style-priority:34; mso-style-qformat:yes; mso-style-type:export-only; margin-top:0in;
	margin-right:0in; margin-bottom:0in; margin-left:.5in; mso-add-space:auto; line-height:115%;
	font-size:12.0pt; font-family:"Aptos",sans-serif;}
 p.MsoListParagraphCxSpMiddle, li.MsoListParagraphCxSpMiddle, div.MsoListParagraphCxSpMiddle
	{mso-style-priority:34; mso-style-qformat:yes; mso-style-type:export-only; margin-top:0in;
	margin-right:0in; margin-bottom:0in; margin-left:.5in; mso-add-space:auto; line-height:115%;
	font-size:12.0pt; font-family:"Aptos",sans-serif;}
 p.MsoListParagraphCxSpLast, li.MsoListParagraphCxSpLast, div.MsoListParagraphCxSpLast
	{mso-style-priority:34; mso-style-qformat:yes; mso-style-type:export-only; margin-top:0in;
	margin-right:0in; margin-bottom:8.0pt; margin-left:.5in; mso-add-space:auto; line-height:115%;
	font-size:12.0pt; font-family:"Aptos",sans-serif;}
 span.Heading1Char {mso-style-name:"Heading 1 Char"; mso-style-priority:9; mso-style-unhide:no;
	mso-style-locked:yes; mso-style-link:"Heading 1"; font-family:"Aptos Display",sans-serif; color:#0F4761;}
 .MsoChpDefault {mso-style-type:export-only; mso-default-props:yes; font-family:"Aptos",sans-serif;}
 .MsoPapDefault {mso-style-type:export-only; margin-bottom:8.0pt; line-height:115%;}
@page WordSection1 {size:8.5in 11.0in; margin:1.0in 1.0in 1.0in 1.0in;}
div.WordSection1 {page:WordSection1;}`;

/** Bullet list definition, 3 levels (Symbol / Courier "o" / Wingdings). */
export const bulletListDef = (id = 'l0') => `
@list ${id} {mso-list-id:1601914459; mso-list-type:hybrid; mso-list-template-ids:-1057454152 67698689 67698691 67698693;}
@list ${id}:level1 {mso-level-number-format:bullet; mso-level-text:\\F0B7; mso-level-tab-stop:none; mso-level-number-position:left; text-indent:-.25in; font-family:Symbol;}
@list ${id}:level2 {mso-level-number-format:bullet; mso-level-text:o; mso-level-tab-stop:none; mso-level-number-position:left; text-indent:-.25in; font-family:"Courier New";}
@list ${id}:level3 {mso-level-number-format:bullet; mso-level-text:\\F0A7; mso-level-tab-stop:none; mso-level-number-position:left; text-indent:-.25in; font-family:Wingdings;}`;

/** Default Word numbered (multilevel) list: 1. / a. / i. */
export const numberListDef = (id = 'l1', startAt) => `
@list ${id} {mso-list-id:2009401512; mso-list-type:hybrid; mso-list-template-ids:-1257460998 67698703 67698713 67698715;}
@list ${id}:level1 {${startAt ? `mso-level-start-at:${startAt}; ` : ''}mso-level-tab-stop:none; mso-level-number-position:left; text-indent:-.25in;}
@list ${id}:level2 {mso-level-number-format:alpha-lower; mso-level-tab-stop:none; mso-level-number-position:left; text-indent:-.25in;}
@list ${id}:level3 {mso-level-number-format:roman-lower; mso-level-tab-stop:none; mso-level-number-position:right; text-indent:-9.0pt;}`;

/** One-level list definition with custom number format/text. */
export const customListDef = (id, fmt, text, font) => `
@list ${id} {mso-list-id:${100000 + parseInt(id.slice(1))}; mso-list-type:hybrid;}
@list ${id}:level1 {${fmt ? `mso-level-number-format:${fmt}; ` : ''}${text ? `mso-level-text:${text}; ` : ''}mso-level-tab-stop:none; mso-level-number-position:left; text-indent:-.25in;${font ? ` font-family:${font};` : ''}}`;

/** Wrap a body fragment into a Word Desktop CF_HTML document as Chrome exposes it. */
export function wordDesktop(body, { lists = '', css = '' } = {}) {
    return `<html xmlns:v="urn:schemas-microsoft-com:vml"
xmlns:o="urn:schemas-microsoft-com:office:office"
xmlns:w="urn:schemas-microsoft-com:office:word"
xmlns:m="http://schemas.microsoft.com/office/2004/12/omml"
xmlns="http://www.w3.org/TR/REC-html40">

<head>
<meta http-equiv=Content-Type content="text/html; charset=utf-8">
<meta name=ProgId content=Word.Document>
<meta name=Generator content="Microsoft Word 15">
<meta name=Originator content="Microsoft Word 15">
<link rel=File-List href="${TEMP}/clip_filelist.xml">
<!--[if gte mso 9]><xml>
 <o:OfficeDocumentSettings>
  <o:AllowPNG/>
 </o:OfficeDocumentSettings>
</xml><![endif]-->
<link rel=themeData href="${TEMP}/clip_themedata.thmx">
<link rel=colorSchemeMapping href="${TEMP}/clip_colorschememapping.xml">
<!--[if gte mso 9]><xml>
 <w:WordDocument>
  <w:View>Normal</w:View>
  <w:Zoom>0</w:Zoom>
  <w:TrackMoves/>
  <w:TrackFormatting/>
 </w:WordDocument>
</xml><![endif]-->
<style>
<!--${WORD_HEAD_STYLES}${lists}${css}
-->
</style>
</head>

<body lang=EN-US style='tab-interval:.5in;word-wrap:break-word'>
<!--StartFragment-->
${body}
<!--EndFragment-->
</body>

</html>`;
}

/** Word Desktop "classic" list paragraph (p with mso-list + fake bullet). */
export function wdListPara(text, { list = 'l0', level = 1, lfo = 1, marker = '·', markerFont = 'Symbol', pos = 'Middle', tag = 'p', cls } = {}) {
    const ml = 0.5 * level;
    const fontSpan = markerFont
        ? `<span style='font-family:${markerFont};mso-fareast-font-family:${markerFont};mso-bidi-font-family:${markerFont}'>`
        : `<span style='mso-fareast-font-family:Aptos;mso-bidi-font-family:Aptos'>`;
    const klass = cls || `MsoListParagraphCxSp${pos}`;
    return `<${tag} class=${klass} style='margin-left:${ml}in;mso-add-space:auto;text-indent:-.25in;mso-list:${list} level${level} lfo${lfo}'><![if !supportLists]>${fontSpan}<span style='mso-list:Ignore'>${marker}<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span></span></span><![endif]>${text}<o:p></o:p></${tag}>`;
}

export const p = (inner, style = '') => `<p class=MsoNormal${style ? ` style='${style}'` : ''}>${inner}<o:p></o:p></p>`;

/** Word Desktop inline picture (VML + IMG fallback with local temp file path). */
export function wdImage(n, w = 160, h = 90) {
    return `<span style='mso-no-proof:yes'><!--[if gte vml 1]><v:shape id="Picture_x0020_${n}" o:spid="_x0000_i10${n}" type="#_x0000_t75" style='width:${w * 0.75}pt;height:${h * 0.75}pt;visibility:visible;mso-wrap-style:square'>
 <v:imagedata src="${TEMP}/clip_image00${2 * n - 1}.png" o:title=""/>
</v:shape><![endif]--><![if !vml]><img width=${w} height=${h} src="${TEMP}/clip_image00${2 * n}.png" v:shapes="Picture_x0020_${n}"><![endif]></span>`;
}

// ---------------- Word Online (WAC) ----------------
let scx = 0;
const SC = () => `SCXW${190000000 + ++scx} BCX8`;
const BASE = 'margin: 0px; padding: 0px; user-select: text; -webkit-user-drag: none; -webkit-tap-highlight-color: transparent;';
const ROOT_STYLE = `${BASE} overflow: visible; cursor: text; clear: both; position: relative; direction: ltr; color: rgb(0, 0, 0); font-family: &quot;Segoe UI&quot;, &quot;Segoe UI Web&quot;, Arial, Verdana, sans-serif; font-size: 12px; font-style: normal; font-weight: 400; letter-spacing: normal; text-align: start; text-indent: 0px; text-transform: none; white-space: normal; background-color: rgb(255, 255, 255);`;

/** A Word Online text run. */
export function woRun(text, style = '') {
    style = escQ(style);
    const s = SC();
    return `<span data-contrast="auto" xml:lang="EN-US" lang="EN-US" class="TextRun ${s}" style="${BASE} font-variant-ligatures: none !important; font-size: 12pt; line-height: 20.5042px; font-family: Aptos, Aptos_EmbeddedFont, Aptos_MSFontService, sans-serif; ${style}"><span class="NormalTextRun ${s}" style="${BASE}">${text}</span></span>`;
}
const eop = (props = '{"134233117":false,"134233118":false,"335559738":0,"335559739":160}', extraClass = '') =>
    `<span class="EOP ${extraClass}${SC()}" data-ccp-props="${props.replace(/"/g, '&quot;')}" style="${BASE} font-size: 12pt; line-height: 20.5042px; font-family: Aptos, Aptos_EmbeddedFont, Aptos_MSFontService, sans-serif;">&nbsp;</span>`;

/** A Word Online paragraph (with optional heading role). */
export function woPara(runs, { style = '', heading, eopClass = '' } = {}) {
    style = escQ(style);
    const s = SC();
    const h = heading ? ` role="heading" aria-level="${heading}"` : '';
    return `<div class="OutlineElement Ltr ${s}" style="${BASE} overflow: visible; cursor: text; clear: both; position: relative; direction: ltr;"><p class="Paragraph ${s}" xml:lang="EN-US" lang="EN-US" paraid="${1000000 + scx}" paraeid="{a1b2c3d4-0000-0000-0000-000000000000}{${scx}}"${h} style="${BASE} overflow-wrap: break-word; white-space: pre-wrap; font-weight: normal; font-style: normal; vertical-align: baseline; font-kerning: none; background-color: transparent; color: windowtext; text-align: left; text-indent: 0px; ${style}">${runs}${eop(undefined, eopClass)}</p></div>`;
}

/** Word Online list item, wrapped in its own ListContainerWrapper + ul/ol, as Word Online emits. */
export function woListItem(runs, { ordered = false, level = 1, listId = 1, start = 1, levelText, font = 'Symbol', styleType } = {}) {
    const s = SC();
    const lt = levelText ?? (ordered ? `%${level}.` : '');
    const tag = ordered ? 'ol' : 'ul';
    const cls = ordered ? 'NumberListStyle1' : 'BulletListStyle1';
    const lst = styleType ? ` list-style-type: ${styleType};` : '';
    return `<div class="ListContainerWrapper ${s}" style="${BASE} position: relative;"><${tag} class="${cls} ${s}" role="list"${ordered ? ` start="${start}"` : ''} style="${BASE} overflow: visible; cursor: text; list-style-type: ${ordered ? 'decimal' : 'disc'}; font-family: verdana;"><li data-leveltext="${lt}" data-font="${ordered ? '' : font}" data-listid="${listId}" data-list-defn-props="{}" aria-setsize="-1" data-aria-posinset="${start}" data-aria-level="${level}" role="listitem" class="OutlineElement Ltr ${s}" style="${BASE} margin: 0px 0px 0px ${24 * level}px; overflow: visible; cursor: text; clear: both; position: relative; direction: ltr; display: block; font-size: 12pt; font-family: Aptos, Aptos_MSFontService, sans-serif; vertical-align: baseline;${lst}"><p class="Paragraph ${s}" xml:lang="EN-US" lang="EN-US" paraid="${2000000 + scx}" paraeid="{a1b2c3d4-0000-0000-0000-000000000000}{${scx}}" style="${BASE} overflow-wrap: break-word; white-space: pre-wrap; font-weight: normal; font-style: normal; vertical-align: baseline; font-kerning: none; background-color: transparent; color: windowtext; text-align: left; text-indent: 0px;">${runs}${eop()}</p></li></${tag}></div>`;
}

const TABLE_HANDLES = () =>
    ['TableHoverRowHandle', 'TableHoverColumnHandle', 'TableCellLeftBorderHandle', 'TableCellTopBorderHandle', 'TableColumnResizeHandle', 'TableInsertRowGapBlank']
        .map(c => `<div class="${c} ${SC()}" style="${BASE} position: absolute; overflow: visible; width: 7px; height: 7px; z-index: 3;"></div>`)
        .join('');

/** Word Online table. rows: array of arrays of {html, colspan, rowspan, bg, color} | string */
export function woTable(rows, { handles = true, width = 312 } = {}) {
    const s = SC();
    const trs = rows
        .map(
            (cells, ri) =>
                `<tr class="TableRow ${s}" role="row" aria-rowindex="${ri + 1}" style="${BASE} overflow: visible; height: 20px;">` +
                cells
                    .map(c => {
                        const cell = typeof c == 'string' ? { html: c } : c;
                        const span = `${cell.colspan ? ` colspan="${cell.colspan}"` : ''}${cell.rowspan ? ` rowspan="${cell.rowspan}"` : ''}`;
                        return `<td class="${ri == 0 ? 'FirstRow ' : ''}${s}" role="${ri == 0 ? 'columnheader' : 'rowheader'}" data-celllook="0"${span} style="${BASE} vertical-align: top; overflow: visible; position: relative; background-color: ${cell.bg || 'transparent'}; border: 1px solid; width: ${width * (cell.colspan || 1)}px;">${handles ? TABLE_HANDLES() : ''}<div class="TableCellContent ${s}" style="${BASE.replace('padding: 0px;', 'padding: 0px 7px;')} overflow: visible;">${woPara(woRun(cell.html, cell.color ? `color: ${cell.color};` : ''))}</div></td>`;
                    })
                    .join('') +
                `</tr>`
        )
        .join('');
    return `<div class="OutlineElement Ltr ${s}" style="${ROOT_STYLE}"><div class="TableContainer Ltr ${s}" style="margin: 2px 0px 2px -5px; padding: 0px; position: relative; display: flex; justify-content: flex-start;"><table class="Table Ltr TableWordWrap ${s}" data-tablestyle="MsoTableGrid" data-tablelook="1696" aria-rowcount="${rows.length}" style="${BASE} table-layout: fixed; width: 0px; overflow: visible; border-collapse: collapse; empty-cells: show; position: relative; background: transparent; border-spacing: 0px;"><tbody class="${s}" style="${BASE}">${trs}</tbody></table></div></div>`;
}

/** Word Online inline image. */
export function woImage(src, w = 160, h = 90) {
    const s = SC();
    return `<span class="WACImageContainer NoPadding DragDrop BlobObject ${s}" style="${BASE} cursor: move; position: relative; display: inline-block; margin: 0px;"><img class="WACImage ${s}" src="${src}" alt="" style="${BASE} border: none; white-space: pre !important; vertical-align: baseline; width: ${w}px; height: ${h}px;"><span class="WACImageBorder ${s}" style="${BASE} position: absolute; top: 0px; left: 0px; width: 100%; height: 100%; display: block; border: none;"></span></span>`;
}

/** Wrap Word Online fragments as Chrome exposes the clipboard HTML. */
// Real Word Online HTML never repeats a property within one style attribute; keep last value (CSS cascade semantics).
const dedupeStyle = st => {
    const m = new Map();
    for (const d of st.replace(/&quot;/g, '\u0001').split(';')) {
        const i = d.indexOf(':');
        if (i > 0) m.set(d.slice(0, i).trim().toLowerCase(), d.slice(i + 1).trim());
    }
    return [...m].map(([k, v]) => `${k}: ${v};`).join(' ').replace(/\u0001/g, '&quot;');
};
const escQ = s => s.replace(/"/g, '&quot;');
export const wordOnline = body =>
    `<html><body><!--StartFragment-->${body.replace(/style="([^"]*)"/g, (_, st) => `style="${dedupeStyle(st)}"`)}<!--EndFragment--></body></html>`;

export const resetIds = () => (scx = 0);
