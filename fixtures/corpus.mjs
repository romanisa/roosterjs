// Test corpus: Word Desktop (Windows) + Word Online -> Outlook/RoosterJS paste.
// Each fixture: { id, source, category, title, origin, html, text?, withImage?, checks: [[name, expr]] }
// `expr` is a JS expression evaluated in the page. Helpers available:
//   root (editor div), $$(sel) => array, cs(el) => computed style, txt(el) => innerText,
//   findText(str) => deepest element containing str, rgb(str) => normalized color.
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import * as T from './templates.mjs';

const { wordDesktop: WD, wdListPara: LP, p: P, wordOnline: WO, woRun: R, woPara: WP, woListItem: WL, woTable, woImage, wdImage, TEMP } = T;
const dir = path.dirname(fileURLToPath(import.meta.url));
export const SAMPLE_PNG_B64 = fs.readFileSync(path.join(dir, 'sample.png.b64'), 'utf8');

const fixtures = [];
const add = f => fixtures.push({ origin: 'synthetic', checks: [], ...f });

// ======================= WORD DESKTOP =======================
const S = 'Word Desktop';

add({
    id: 'WD-01', source: S, category: 'Text formatting', title: 'Character formatting (bold/italic/underline/strike/colors/highlight/fonts/sizes/super/sub/caps)',
    html: WD(
        P(`<b>Bold</b> <i>Italic</i> <u>Underline</u> <s>Strike</s> <span style='color:#C00000'>RedText</span> <span style='background:yellow;mso-highlight:yellow'>Highlighted</span>`) +
        P(`<span style='font-family:"Times New Roman",serif'>TimesText</span> <span style='font-family:"Courier New";mso-bidi-font-family:"Courier New"'>CourierText</span> <span style='font-size:8.0pt;line-height:115%'>Small8pt</span> <span style='font-size:24.0pt;line-height:115%'>Big24pt</span>`) +
        P(`E=mc<sup>2</sup> H<sub>2</sub>O x<span style='vertical-align:super'>vsuper</span> <span style='font-variant:small-caps'>SmallCaps</span> <span style='text-transform:uppercase'>allcaps</span> <s><span style='mso-effects-double-strike'>DoubleStrike</span></s> <span style='color:#0070C0;mso-themecolor:accent1'>ThemeBlue</span>`)
    ),
    checks: [
        ['bold kept', `cs(findText('Bold')).fontWeight >= 600`],
        ['italic kept', `cs(findText('Italic')).fontStyle == 'italic'`],
        ['underline kept', `/underline/.test(decorations(findText('Underline')))`],
        ['strikethrough kept', `/line-through/.test(decorations(findText('Strike')))`],
        ['red color kept', `rgb(cs(findText('RedText')).color) == 'rgb(192,0,0)'`],
        ['highlight kept', `bgOf(findText('Highlighted')) == 'rgb(255,255,0)'`],
        ['Times font kept', `/Times New Roman/.test(cs(findText('TimesText')).fontFamily)`],
        ['Courier font kept', `/Courier New/.test(cs(findText('CourierText')).fontFamily)`],
        ['8pt size kept', `Math.round(parseFloat(cs(findText('Small8pt')).fontSize)) == 11`],
        ['24pt size kept', `Math.round(parseFloat(cs(findText('Big24pt')).fontSize)) == 32`],
        ['default font = Aptos 12pt (source)', `/Aptos/.test(cs(findText('Bold')).fontFamily) && Math.round(parseFloat(cs(findText('Bold')).fontSize)) == 16`],
        ['superscript kept', `!!findText('2', 'sup') || cs(findText('2')).verticalAlign == 'super'`],
        ['subscript kept', `!!findText('2', 'sub') || $$('sub').length > 0`],
        ['vertical-align:super span kept', `cs(findText('vsuper')).verticalAlign == 'super' || !!findText('vsuper').closest('sup')`],
        ['small caps kept', `cs(findText('SmallCaps')).fontVariantCaps == 'small-caps' || cs(findText('SmallCaps')).fontVariant.includes('small-caps')`],
        ['all caps kept', `cs(findText('allcaps')).textTransform == 'uppercase'`],
        ['theme color kept', `rgb(cs(findText('ThemeBlue')).color) == 'rgb(0,112,192)'`],
    ],
});

add({
    id: 'WD-02', source: S, category: 'Paragraph', title: 'Alignment, indents, line spacing, spacing before/after',
    html: WD(
        P('CenterPara', 'text-align:center') +
        P('RightPara', 'text-align:right') +
        P('JustifyPara lorem ipsum dolor sit amet consectetur adipiscing elit sed do eiusmod tempor incididunt ut labore et dolore magna aliqua', 'text-align:justify') +
        P('IndentPara', 'margin-left:.5in') +
        P('FirstLinePara with a first line indent and text that wraps to a second line so the indent is visible in the layout for testing', 'text-indent:.5in') +
        P('HangingPara with a hanging indent and text that wraps to a second line so the indent is visible in the layout for testing', 'margin-left:.5in;text-indent:-.5in') +
        P('DoubleSpaced line one with enough words to wrap onto line two in the editor so the line spacing difference can be measured', 'line-height:200%') +
        P('SingleSpaced line one with enough words to wrap onto line two in the editor so the line spacing difference can be measured', 'margin-bottom:0in;line-height:normal') +
        P('SpacedPara', 'margin-top:24.0pt;margin-bottom:24.0pt')
    ),
    checks: [
        ['center', `cs(blockOf('CenterPara')).textAlign == 'center'`],
        ['right', `cs(blockOf('RightPara')).textAlign == 'right'`],
        ['justify', `cs(blockOf('JustifyPara')).textAlign == 'justify'`],
        ['left indent 0.5in (48px)', `Math.abs(leftOf('IndentPara') - leftOf('JustifyPara') - 48) < 4`],
        ['first-line indent 48px', `Math.round(parseFloat(cs(blockOf('FirstLinePara')).textIndent)) == 48`],
        ['hanging indent', `parseFloat(cs(blockOf('HangingPara')).textIndent) < 0 || false`],
        ['double spacing > single', `lineGap('DoubleSpaced') > lineGap('SingleSpaced') * 1.5`],
        ['space before 24pt (32px)', `Math.round(parseFloat(cs(blockOf('SpacedPara')).marginTop)) == 32`],
        ['MsoNormal spacing after 8pt (~11px)', `Math.round(parseFloat(cs(blockOf('CenterPara')).marginBottom)) == 11`],
    ],
});

add({
    id: 'WD-03', source: S, category: 'Styles', title: 'Title, Heading 1-3, Quote (styles defined only in global CSS)',
    html: WD(
        `<p class=MsoTitle>DocTitle<o:p></o:p></p>` +
        `<h1>Heading1Text<o:p></o:p></h1>` +
        `<h2>Heading2Text<o:p></o:p></h2>` +
        `<h3>Heading3Text<o:p></o:p></h3>` +
        P('BodyText under heading') +
        `<p class=MsoQuote>QuoteText<o:p></o:p></p>`
    ),
    checks: [
        ['Title 28pt (~37px)', `Math.round(parseFloat(cs(findText('DocTitle')).fontSize)) == 37`],
        ['H1 kept as heading', `!!findText('Heading1Text').closest('h1')`],
        ['H1 color #0F4761', `rgb(cs(findText('Heading1Text')).color) == 'rgb(15,71,97)'`],
        ['H1 20pt (~27px)', `Math.round(parseFloat(cs(findText('Heading1Text')).fontSize)) == 27`],
        ['H1 not bold (Word style normal weight)', `cs(findText('Heading1Text')).fontWeight < 600`],
        ['H2 16pt (~21px)', `Math.round(parseFloat(cs(findText('Heading2Text')).fontSize)) == 21`],
        ['H3 color', `rgb(cs(findText('Heading3Text')).color) == 'rgb(15,71,97)'`],
        ['Quote italic', `cs(findText('QuoteText')).fontStyle == 'italic'`],
        ['Quote centered', `cs(blockOf('QuoteText')).textAlign == 'center'`],
    ],
});

add({
    id: 'WD-04', source: S, category: 'Lists', title: 'Simple bullet list (classic Word list paragraphs)',
    html: WD(
        P('Before list') +
        LP('Bullet one', { pos: 'First' }) + LP('Bullet two') + LP('Bullet three', { pos: 'Last' }) +
        P('After list'),
        { lists: T.bulletListDef('l0') }
    ),
    checks: [
        ['one UL', `$$('ul').length == 1`],
        ['3 LI', `$$('li').length == 3`],
        ['no leaked bullet glyph text', `!$$('li').some(li => /^[\\s\\u00a0]*[·o§•]/.test(li.innerText))`],
        ['marker visible (disc)', `['disc','circle','square'].includes(cs($$('li')[0]).listStyleType) || /"/.test(cs($$('li')[0]).listStyleType)`],
        ['list indent reasonable (<80px)', `$$('li')[0].getBoundingClientRect().left - root.getBoundingClientRect().left < 80`],
        ['paragraph after list not in list', `!findText('After list').closest('li')`],
    ],
});

add({
    id: 'WD-05', source: S, category: 'Lists', title: 'Simple numbered list',
    html: WD(
        LP('Number one', { list: 'l1', marker: '1.', markerFont: null, pos: 'First' }) +
        LP('Number two', { list: 'l1', marker: '2.', markerFont: null }) +
        LP('Number three', { list: 'l1', marker: '3.', markerFont: null, pos: 'Last' }),
        { lists: T.numberListDef('l1') }
    ),
    checks: [
        ['one OL', `$$('ol').length == 1`],
        ['3 LI', `$$('li').length == 3`],
        ['decimal', `cs($$('li')[0]).listStyleType == 'decimal' || cs($$('ol')[0]).listStyleType == 'decimal'`],
        ['no leaked "1." text', `!$$('li').some(li => /^\\s*\\d+\\./.test(li.innerText))`],
        ['starts at 1', `($$('ol')[0].start || 1) == 1`],
    ],
});

add({
    id: 'WD-06', source: S, category: 'Lists', title: 'Multilevel numbered list 1./a./i.',
    html: WD(
        LP('Level1 A', { list: 'l1', marker: '1.', markerFont: null, pos: 'First' }) +
        LP('Level2 A', { list: 'l1', level: 2, marker: 'a.', markerFont: null }) +
        LP('Level3 A', { list: 'l1', level: 3, marker: 'i.', markerFont: null }) +
        LP('Level3 B', { list: 'l1', level: 3, marker: 'ii.', markerFont: null }) +
        LP('Level2 B', { list: 'l1', level: 2, marker: 'b.', markerFont: null }) +
        LP('Level1 B', { list: 'l1', marker: '2.', markerFont: null, pos: 'Last' }),
        { lists: T.numberListDef('l1') }
    ),
    checks: [
        ['6 LI', `$$('li').length == 6`],
        ['3 nesting levels', `listDepth(findText('Level3 A')) == 3`],
        ['level2 lower-alpha', `listType(findText('Level2 A')) == 'lower-alpha'`],
        ['level3 lower-roman', `listType(findText('Level3 A')) == 'lower-roman'`],
        ['Level1 B renders "2."', `renderedNumber(findText('Level1 B')) == 2`],
        ['Level2 B renders "b."', `renderedNumber(findText('Level2 B')) == 2`],
    ],
});

add({
    id: 'WD-07', source: S, category: 'Lists', title: 'Numbering continue / restart / start-at',
    html: WD(
        LP('ContA one', { list: 'l1', marker: '1.', markerFont: null, pos: 'First' }) +
        LP('ContA two', { list: 'l1', marker: '2.', markerFont: null, pos: 'Last' }) +
        P('Interrupting paragraph') +
        LP('ContA three', { list: 'l1', marker: '3.', markerFont: null, pos: 'First' }) +
        LP('ContA four', { list: 'l1', marker: '4.', markerFont: null, pos: 'Last' }) +
        P('Second interruption') +
        LP('Restart one', { list: 'l2', lfo: 2, marker: '1.', markerFont: null, pos: 'First' }) +
        LP('Restart two', { list: 'l2', lfo: 2, marker: '2.', markerFont: null, pos: 'Last' }) +
        P('Third interruption') +
        LP('StartAt five', { list: 'l3', lfo: 3, marker: '5.', markerFont: null, pos: 'First' }) +
        LP('StartAt six', { list: 'l3', lfo: 3, marker: '6.', markerFont: null, pos: 'Last' }),
        { lists: T.numberListDef('l1') + T.numberListDef('l2') + T.numberListDef('l3', 5) }
    ),
    checks: [
        ['continued list renders 3', `renderedNumber(findText('ContA three')) == 3`],
        ['continued list renders 4', `renderedNumber(findText('ContA four')) == 4`],
        ['restarted list renders 1', `renderedNumber(findText('Restart one')) == 1`],
        ['start-at renders 5', `renderedNumber(findText('StartAt five')) == 5`],
        ['start-at renders 6', `renderedNumber(findText('StartAt six')) == 6`],
    ],
});

add({
    id: 'WD-08', source: S, category: 'Lists', title: 'Number formats: A. / I. / 1) / (a) / 1.1. legal',
    html: WD(
        LP('UpperAlpha item', { list: 'l4', lfo: 4, marker: 'A.', markerFont: null, pos: 'First' }) +
        LP('UpperAlpha second', { list: 'l4', lfo: 4, marker: 'B.', markerFont: null, pos: 'Last' }) + P('sep1') +
        LP('UpperRoman item', { list: 'l5', lfo: 5, marker: 'I.', markerFont: null, pos: 'First' }) +
        LP('UpperRoman second', { list: 'l5', lfo: 5, marker: 'II.', markerFont: null, pos: 'Last' }) + P('sep2') +
        LP('ParenNumber item', { list: 'l6', lfo: 6, marker: '1)', markerFont: null, pos: 'First' }) + P('sep3') +
        LP('DoubleParenAlpha item', { list: 'l7', lfo: 7, marker: '(a)', markerFont: null, pos: 'First' }) + P('sep4') +
        LP('UpperAlphaNoText item', { list: 'l9', lfo: 9, marker: 'A.', markerFont: null, pos: 'First' }) + P('sep5') +
        LP('Legal one', { list: 'l8', lfo: 8, marker: '1.', markerFont: null, pos: 'First' }) +
        LP('Legal one-one', { list: 'l8', lfo: 8, level: 2, marker: '1.1.', markerFont: null, pos: 'Last' }),
        {
            lists:
                T.customListDef('l4', 'alpha-upper', '"%1\\."') +
                T.customListDef('l5', 'roman-upper', '"%1\\."') +
                T.customListDef('l6', null, '"%1\\)"') +
                T.customListDef('l7', 'alpha-lower', '"\\(%1\\)"') +
                T.customListDef('l9', 'alpha-upper', null) +
                `\n@list l8 {mso-list-id:555; mso-list-template-ids:1;}\n@list l8:level1 {mso-level-tab-stop:none; mso-level-number-position:left; margin-left:.25in; text-indent:-.25in;}\n@list l8:level2 {mso-level-text:"%1\\.%2\\."; mso-level-tab-stop:none; mso-level-number-position:left; margin-left:.6in; text-indent:-.35in;}`,
        }
    ),
    checks: [
        ['A. renders upper-alpha', `/upper-alpha|UpperAlpha|"A/.test(listType(findText('UpperAlpha item'))) || markerText(findText('UpperAlpha item')).startsWith('A')`],
        ['A. (no mso-level-text) renders upper-alpha', `/upper-alpha/.test(listType(findText('UpperAlphaNoText item'))) || markerText(findText('UpperAlphaNoText item')).startsWith('A')`],
        ['I. renders upper-roman', `/upper-roman/.test(listType(findText('UpperRoman item'))) || markerText(findText('UpperRoman item')).startsWith('I')`],
        ['1) format', `markerText(findText('ParenNumber item')).trim() == '1)'`],
        ['(a) format', `markerText(findText('DoubleParenAlpha item')).trim() == '(a)'`],
        ['1.1. legal numbering', `markerText(findText('Legal one-one')).trim().startsWith('1.1')`],
    ],
});

add({
    id: 'WD-09', source: S, category: 'Lists', title: 'Custom bullets (Wingdings check, arrow, dash, picture-like)',
    html: WD(
        LP('CheckBullet item', { list: 'l10', lfo: 10, marker: 'ü', markerFont: 'Wingdings', pos: 'First' }) + P('s1') +
        LP('ArrowBullet item', { list: 'l11', lfo: 11, marker: 'Ø', markerFont: 'Wingdings', pos: 'First' }) + P('s2') +
        LP('DashBullet item', { list: 'l12', lfo: 12, marker: '-', markerFont: '"Aptos",sans-serif', pos: 'First' }) + P('s3') +
        LP('SquareBullet item', { list: 'l13', lfo: 13, marker: '§', markerFont: 'Wingdings', pos: 'First' }),
        {
            lists:
                T.customListDef('l10', 'bullet', '\\F0FC', 'Wingdings') +
                T.customListDef('l11', 'bullet', '\\F0D8', 'Wingdings') +
                T.customListDef('l12', 'bullet', '-', '"Aptos",sans-serif') +
                T.customListDef('l13', 'bullet', '\\F0A7', 'Wingdings'),
        }
    ),
    checks: [
        ['4 UL', `$$('ul').length == 4`],
        ['check bullet shown as ✔ (or similar)', `/✔|✓/.test(markerText(findText('CheckBullet item')))`],
        ['arrow bullet shown as arrow', `/➢|➔|►|➤/.test(markerText(findText('ArrowBullet item')))`],
        ['dash bullet shown as dash', `/^-|—|–/.test(markerText(findText('DashBullet item')).trim())`],
        ['square bullet shown as square', `/square|■|▪/.test(listType(findText('SquareBullet item')) + markerText(findText('SquareBullet item')))`],
        ['no Wingdings glyph letters leaked as text', `!/^[üØ§]/.test(findText('CheckBullet item').closest('li')?.innerText.trim() || '')`],
    ],
});

add({
    id: 'WD-10', source: S, category: 'Lists', title: 'HTML-mode lists (<ul><li class=MsoNormal mso-list>) nested, as emitted for docs created online',
    html: WD(
        `<ul style='margin-top:0in' type=disc>
 <li class=MsoNormal style='mso-list:l0 level1 lfo1;tab-stops:list .5in'><span lang=EN-US>HtmlList one<o:p></o:p></span></li>
 <ul style='margin-top:0in' type=circle>
  <li class=MsoNormal style='mso-list:l0 level2 lfo1;tab-stops:list 1.0in'><span lang=EN-US>HtmlList nested<o:p></o:p></span></li>
 </ul>
 <li class=MsoNormal style='mso-list:l0 level1 lfo1;tab-stops:list .5in'><span lang=EN-US>HtmlList two<o:p></o:p></span></li>
</ul>
<ol style='margin-top:0in' start=1 type=1>
 <li class=MsoNormal style='mso-list:l1 level1 lfo2;tab-stops:list .5in'><span lang=EN-US>HtmlOl one<o:p></o:p></span></li>
 <li class=MsoNormal style='mso-list:l1 level1 lfo2;tab-stops:list .5in'><span lang=EN-US>HtmlOl two<o:p></o:p></span></li>
</ol>`,
        { lists: T.bulletListDef('l0') + T.numberListDef('l1') }
    ),
    checks: [
        ['nested item depth 2', `listDepth(findText('HtmlList nested')) == 2`],
        ['HtmlList two at depth 1', `listDepth(findText('HtmlList two')) == 1`],
        ['ol renders 2', `renderedNumber(findText('HtmlOl two')) == 2`],
        ['5 LI', `$$('li').length == 5`],
    ],
});

const td = (inner, style = '', attrs = '') =>
    `<td ${attrs} valign=top style='border:solid windowtext 1.0pt;mso-border-alt:solid windowtext .5pt;padding:0in 5.4pt 0in 5.4pt;${style}'><p class=MsoNormal style='margin-bottom:0in;line-height:normal'>${inner}<o:p></o:p></p></td>`;
const wdTable = (rows, style = '') =>
    `<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0 style='border-collapse:collapse;border:none;mso-border-alt:solid windowtext .5pt;mso-yfti-tbllook:1184;mso-padding-alt:0in 5.4pt 0in 5.4pt;${style}'>\n${rows
        .map((r, i) => ` <tr style='mso-yfti-irow:${i}'>\n  ${r.join('\n  ')}\n </tr>`)
        .join('\n')}\n</table>`;

add({
    id: 'WD-11', source: S, category: 'Lists', title: 'List inside a table cell',
    html: WD(
        wdTable([[td('CellHeader', 'width:233.75pt', 'width=312'), td('Other', 'width:233.75pt', 'width=312')],
            [`<td width=312 valign=top style='width:233.75pt;border:solid windowtext 1.0pt;border-top:none;padding:0in 5.4pt 0in 5.4pt'>${LP('CellBullet one', { pos: 'First' })}${LP('CellBullet two', { pos: 'Last' })}</td>`, td('x', 'width:233.75pt', 'width=312')]]),
        { lists: T.bulletListDef('l0') }
    ),
    checks: [
        ['list inside td', `!!findText('CellBullet one').closest('td') && !!findText('CellBullet one').closest('li')`],
        ['2 LI', `$$('li').length == 2`],
        ['no leaked glyph', `!$$('li').some(li => /^[\\s\\u00a0]*[·]/.test(li.innerText))`],
    ],
});

add({
    id: 'WD-12', source: S, category: 'Tables', title: 'Simple 3x3 grid table',
    html: WD(
        wdTable([
            [td('<b>H1</b>', 'width:155.8pt', 'width=208'), td('<b>H2</b>', 'width:155.8pt;border-left:none', 'width=208'), td('<b>H3</b>', 'width:155.8pt;border-left:none', 'width=208')],
            [td('A1', 'width:155.8pt;border-top:none', 'width=208'), td('A2', 'width:155.8pt;border-top:none;border-left:none', 'width=208'), td('A3', 'width:155.8pt;border-top:none;border-left:none', 'width=208')],
            [td('B1', 'width:155.8pt;border-top:none', 'width=208'), td('B2', 'width:155.8pt;border-top:none;border-left:none', 'width=208'), td('B3', 'width:155.8pt;border-top:none;border-left:none', 'width=208')],
        ]) + P('After table')
    ),
    checks: [
        ['1 table', `$$('table').length == 1`],
        ['3 rows', `$$('tr').length == 3`],
        ['9 cells', `$$('td,th').length == 9`],
        ['cell borders visible', `$$('td').every(td => ['Top','Bottom','Left','Right'].filter(s => parseFloat(cs(td)['border'+s+'Width']) > 0 && cs(td)['border'+s+'Style'] != 'none').length >= 2)`],
        ['outer border complete (A1 has left & top-or-above)', `parseFloat(cs(findText('A1').closest('td')).borderLeftWidth) > 0`],
        ['column width ~223px (155.8pt content + 2x5.4pt padding)', `Math.abs(findText('A2').closest('td').getBoundingClientRect().width - 223) < 12`],
        ['header bold', `cs(findText('H1')).fontWeight >= 600`],
    ],
});

add({
    id: 'WD-13', source: S, category: 'Tables', title: 'Styled table: header shading, banding, merged cells, alignment',
    html: WD(
        wdTable([
            [td(`<b><span style='color:white;mso-themecolor:background1'>ShadedHeader</span></b>`, 'width:155.8pt;background:#156082;mso-background-themecolor:accent1', 'width=208 colspan=2'), td(`<b><span style='color:white'>H3</span></b>`, 'width:155.8pt;background:#156082', 'width=208')],
            [td('RowSpanCell', 'width:155.8pt;vertical-align:middle', 'width=208 rowspan=2 valign=middle'), td('Band1', 'width:155.8pt;background:#C1E4F5', 'width=208'), td('RightAligned', 'width:155.8pt;background:#C1E4F5;text-align:right', 'width=208 align=right')],
            [td('Band2', 'width:155.8pt', 'width=208'), td('<p class=MsoNormal align=center style=\'text-align:center\'>CenteredCell</p>', 'width:155.8pt', 'width=208')],
        ])
    ),
    checks: [
        ['colspan=2 kept', `findText('ShadedHeader').closest('td,th').colSpan == 2`],
        ['rowspan=2 kept', `findText('RowSpanCell').closest('td,th').rowSpan == 2`],
        ['header shading', `rgb(cs(findText('ShadedHeader').closest('td,th')).backgroundColor) == 'rgb(21,96,130)'`],
        ['header white text', `rgb(cs(findText('ShadedHeader')).color) == 'rgb(255,255,255)'`],
        ['band shading', `rgb(cs(findText('Band1').closest('td')).backgroundColor) == 'rgb(193,228,245)'`],
        ['vertical middle', `cs(findText('RowSpanCell').closest('td')).verticalAlign == 'middle'`],
        ['centered cell text', `cs(blockOf('CenteredCell')).textAlign == 'center'`],
    ],
});

add({
    id: 'WD-14', source: S, category: 'Tables', title: 'Nested table',
    html: WD(
        wdTable([[td('Outer cell', 'width:233pt', 'width=311'), `<td width=311 valign=top style='width:233pt;border:solid windowtext 1.0pt;border-left:none;padding:0in 5.4pt 0in 5.4pt'>${wdTable([[td('InnerA'), td('InnerB')]])}<p class=MsoNormal><o:p>&nbsp;</o:p></p></td>`]])
    ),
    checks: [
        ['2 tables', `$$('table').length == 2`],
        ['inner table inside cell', `!!findText('InnerA').closest('table').parentElement.closest('td')`],
    ],
});

add({
    id: 'WD-15', source: S, category: 'Tables', title: 'Wide table (9 in, 8 columns) - wider than compose pane',
    html: WD(wdTable([Array.from({ length: 8 }, (_, i) => td('WideCol' + i, 'width:81pt', 'width=108')), Array.from({ length: 8 }, (_, i) => td('v' + i, 'width:81pt;border-top:none', 'width=108'))], 'width:9.0in')),
    checks: [
        ['table present', `$$('table').length == 1`],
        ['16 cells', `$$('td').length == 16`],
        ['all text present', `[0,1,2,3,4,5,6,7].every(i => !!findText('WideCol' + i))`],
        ['table fits editor width (no horizontal overflow)', `$$('table')[0].getBoundingClientRect().width <= root.clientWidth + 2`],
    ],
});

add({
    id: 'WD-16', source: S, category: 'Images', title: 'Text + inline picture (file:/// temp path, VML fallback)',
    html: WD(P('Text before picture') + P(wdImage(1)) + P('Text after picture')),
    checks: [
        ['text kept', `!!findText('Text before picture') && !!findText('Text after picture')`],
        ['img element present', `$$('img').length >= 1`],
        ['image loads (not file:///)', `$$('img').length > 0 && $$('img').every(i => !/^file:/i.test(i.getAttribute('src')||'') && i.naturalWidth > 0)`],
        ['no duplicate image (VML+IMG)', `$$('img').length <= 1`],
    ],
});

add({
    id: 'WD-17', source: S, category: 'Images', title: 'Picture-only selection (HTML + image/png on clipboard)',
    html: WD(P(wdImage(1))), text: '', withImage: true,
    checks: [
        ['exactly one img', `$$('img').length == 1`],
        ['image loads (data/blob, not file:///)', `$$('img').length == 1 && !/^file:/i.test($$('img')[0].getAttribute('src')) && $$('img')[0].naturalWidth > 0`],
    ],
});

add({
    id: 'WD-18', source: S, category: 'Images', title: 'Text + picture with image/png also on clipboard (Office bitmap rendering)',
    html: WD(P('MixedText before') + P(wdImage(1)) + P('MixedText after')), text: 'MixedText before\r\n\r\nMixedText after', withImage: true,
    checks: [
        ['text kept (HTML chosen over bitmap)', `!!findText('MixedText before')`],
        ['image loads', `$$('img').length > 0 && $$('img').every(i => i.naturalWidth > 0)`],
    ],
});

add({
    id: 'WD-19', source: S, category: 'Links & references', title: 'Hyperlinks, mailto, bookmark link, file link, footnote',
    html: WD(
        P(`Visit <a href="https://www.microsoft.com/">WebLink</a> or mail <a href="mailto:someone@contoso.com">MailLink</a>. See <a href="#_Introduction">BookmarkLink</a> and <a href="file:///\\\\server\\share\\doc.docx">FileLink</a>.`) +
        P(`Footnoted claim<a style='mso-footnote-id:ftn1' href="#_ftn1" name="_ftnref1" title=""><span class=MsoFootnoteReference><span style='mso-special-character:footnote'><![if !supportFootnotes]><span class=MsoFootnoteReference><span style='font-size:12.0pt;line-height:115%'>[1]</span></span><![endif]></span></span></a> end.`) +
        `<div style='mso-element:footnote-list'><![if !supportFootnotes]><br clear=all><hr align=left size=1 width="33%"><![endif]><div style='mso-element:footnote' id=ftn1><p class=MsoFootnoteText><a style='mso-footnote-id:ftn1' href="#_ftnref1" name="_ftn1" title=""><span class=MsoFootnoteReference><span style='mso-special-character:footnote'><![if !supportFootnotes]><span class=MsoFootnoteReference>[1]</span><![endif]></span></span></a> FootnoteBodyText<o:p></o:p></p></div></div>`
    ),
    checks: [
        ['web link kept', `findText('WebLink').closest('a')?.href == 'https://www.microsoft.com/'`],
        ['mailto kept', `/^mailto:/.test(findText('MailLink').closest('a')?.href || '')`],
        ['link styled (underline/blue)', `/underline/.test(decorations(findText('WebLink')))`],
        ['file link neutralized (security)', `!findText('FileLink').closest('a[href]') || !/^file:/.test(findText('FileLink').closest('a').getAttribute('href'))`],
        ['footnote ref kept', `/\\[1\\]/.test(root.innerText)`],
        ['footnote body kept', `!!findText('FootnoteBodyText')`],
        ['bookmark link not pointing to dead anchor', `!(findText('BookmarkLink').closest('a')?.getAttribute('href') || '').startsWith('#')`],
    ],
});

add({
    id: 'WD-20', source: S, category: 'Review', title: 'Comments (anchors + comment list) are dropped',
    html: WD(
        P(`<span class=MsoCommentReference><span style='font-size:8.0pt'>&nbsp;</span></span>CommentedText<span class=MsoCommentReference><span style='font-size:8.0pt;line-height:115%'><![if !supportAnnotations]><a class=msocomanchor id="_anchor_1" href="#_msocom_1" name="_msoanchor_1">[JD1]</a><![endif]><span style='mso-special-character:comment'>&nbsp;</span></span></span>`) +
        `<div style='mso-element:comment-list'><![if !supportAnnotations]><hr class=msocomoff align=left size=1 width="33%"><![endif]><![if !supportAnnotations]><div style='mso-element:comment'><![endif]><span style='mso-comment-author:"Jane Doe"'><![if !supportAnnotations]><a name="_msocom_1"></a><![endif]></span><div class=msocomtxt id="_com_1" language=JavaScript onmouseover="msoCommentShow('_anchor_1','_com_1')" onmouseout="msoCommentHide('_com_1')"><p class=MsoCommentText><span class=MsoCommentReference><span style='font-size:8.0pt'><span style='mso-special-character:comment'>&nbsp;<![if !supportAnnotations]><a href="#_msoanchor_1" class=msocomoff>[JD1]</a><![endif]></span></span></span>SecretCommentBody<o:p></o:p></p></div><![if !supportAnnotations]></div><![endif]></div>`
    ),
    checks: [
        ['commented text kept', `!!findText('CommentedText')`],
        ['comment marker [JD1] removed', `!/\\[JD1\\]/.test(root.innerText)`],
        ['comment body removed', `!/SecretCommentBody/.test(root.innerText)`],
        ['no event handler attrs', `!/onmouseover/i.test(root.innerHTML)`],
    ],
});

add({
    id: 'WD-21', source: S, category: 'Review', title: 'Tracked changes (insertions/deletions) with Track Changes on',
    html: WD(P(`Base text <ins cite="mailto:Jane%20Doe" datetime="2026-11-01T10:00"><span style='color:red'>InsertedText</span></ins> <del cite="mailto:Jane%20Doe" datetime="2026-11-01T10:00">DeletedText</del> end.`)),
    checks: [
        ['inserted text present', `!!findText('InsertedText')`],
        ['deleted text not shown as normal text', `!findText('DeletedText') || /line-through/.test(decorations(findText('DeletedText')))`],
    ],
});

add({
    id: 'WD-22', source: S, category: 'Layout', title: 'Page break, section break, soft line breaks, tabs',
    html: WD(
        P(`Line one<br>SoftBreak line two<br>Line three`) +
        P(`Before<span style='mso-tab-count:1'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>AfterTab`) +
        `<span style='font-size:12.0pt;line-height:115%;font-family:"Aptos",sans-serif'><br clear=all style='mso-special-character:line-break;page-break-before:always'></span>` +
        P('AfterPageBreak') +
        `<b><span style='font-size:12.0pt;line-height:115%;font-family:"Aptos",sans-serif'><br clear=all style='page-break-before:always;mso-break-type:section-break'></span></b>` +
        `<div class=WordSection2>${P('AfterSectionBreak')}</div>`
    ),
    checks: [
        ['soft breaks kept (2 <br> in para)', `blockOf('SoftBreak').querySelectorAll('br').length >= 2`],
        ['tab whitespace kept', `/Before[\\s\\u00a0]{3,}AfterTab/.test(blockOf('AfterTab').innerText)`],
        ['content after page break', `!!findText('AfterPageBreak')`],
        ['content after section break', `!!findText('AfterSectionBreak')`],
        ['no huge empty gaps (<= 3 blank blocks)', `blankBlocks() <= 3`],
    ],
});

add({
    id: 'WD-23', source: S, category: 'Layout', title: 'Text box / shape (VML + absolute-positioned fallback)',
    html: WD(
        P('Before textbox') +
        `<p class=MsoNormal><!--[if gte vml 1]><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype><v:shape id="Text_x0020_Box_x0020_1" o:spid="_x0000_s1026" type="#_x0000_t202" style='position:absolute;margin-left:0;margin-top:5.6pt;width:150pt;height:45pt;z-index:251659264;visibility:visible' fillcolor="white [3201]" strokeweight=".5pt"><v:textbox><![if !mso]><table cellpadding=0 cellspacing=0 width="100%"><tr><td><![endif]><div><p class=MsoNormal>TextInBox<o:p></o:p></p></div><![if !mso]></td></tr></table><![endif]></v:textbox></v:shape><![endif]--><![if !vml]><span style='mso-ignore:vglayout;position:absolute;z-index:251659264;left:0px;margin-left:0px;margin-top:7px;width:202px;height:62px'><table cellpadding=0 cellspacing=0><tr><td width=202 height=62 bgcolor=white style='border:.75pt solid black;vertical-align:top;background:white'><![endif]><![if !mso]><span style='position:absolute;mso-ignore:vglayout;left:0pt;z-index:251659264'><table cellpadding=0 cellspacing=0 width="100%"><tr><td><![endif]><div v:shape="Text_x0020_Box_x0020_1" style='padding:3.6pt 7.2pt 3.6pt 7.2pt' class=shape><p class=MsoNormal>TextInBox<o:p></o:p></p></div><![if !mso]></td></tr></table></span><![endif]><![if !vml]></td></tr></table></span><![endif]><o:p></o:p></p>` +
        P('After textbox')
    ),
    checks: [
        ['textbox text kept once', `(root.innerText.match(/TextInBox/g) || []).length == 1`],
        ['no absolute positioning (overlap)', `!$$('*').some(e => cs(e).position == 'absolute')`],
        ['textbox does not overlap following text', `findText('After textbox').getBoundingClientRect().top >= findText('TextInBox').getBoundingClientRect().bottom - 1`],
    ],
});

add({
    id: 'WD-24', source: S, category: 'Objects', title: 'Equation (OMML with image fallback) and SmartArt/chart (image fallback)',
    html: WD(
        P(`Equation: <!--[if gte msEquation 12]><m:oMath><i><span style='font-family:"Cambria Math",serif'><m:r>E</m:r><m:r>=</m:r><m:r>m</m:r></span></i><m:sSup><m:sSupPr><span style='font-family:"Cambria Math",serif;font-style:italic'></span></m:sSupPr><m:e><i><span style='font-family:"Cambria Math",serif'><m:r>c</m:r></span></i></m:e><m:sup><i><span style='font-family:"Cambria Math",serif'><m:r>2</m:r></span></i></m:sup></m:sSup></m:oMath><![endif]--><![if !msEquation]><span style='font-size:12.0pt;line-height:115%;position:relative;top:3.0pt'><img width=52 height=19 src="${TEMP}/clip_image001.png"></span><![endif]> EqEnd`) +
        P(`Chart: <!--[if gte mso 9]><o:wrapblock>chart</o:wrapblock><![endif]--><![if !vml]><img width=320 height=180 src="${TEMP}/clip_image003.png" v:shapes="Chart_x0020_1"><![endif]> ChartEnd`)
    ),
    checks: [
        ['surrounding text kept', `!!findText('EqEnd') && !!findText('ChartEnd')`],
        ['equation visible (image loads or text)', `/E\\s*=\\s*m\\s*c\\s*2/.test(blockOf('EqEnd').innerText) || $$('img').some(i => i.naturalWidth > 0 && blockOf('EqEnd').contains(i))`],
        ['chart visible (image loads)', `$$('img').some(i => i.naturalWidth > 0 && blockOf('ChartEnd').contains(i))`],
    ],
});

add({
    id: 'WD-25', source: S, category: 'International', title: 'RTL (Arabic/Hebrew) and CJK paragraphs',
    html: WD(
        `<p class=MsoNormal dir=RTL style='text-align:right;direction:rtl;unicode-bidi:embed'><span lang=AR-SA dir=RTL style='font-family:"Arial",sans-serif;mso-ascii-font-family:Aptos'>مرحبا بالعالم RtlArabic</span><o:p></o:p></p>` +
        `<p class=MsoNormal dir=RTL style='text-align:right;direction:rtl;unicode-bidi:embed'><span lang=HE dir=RTL style='font-family:"Arial",sans-serif'>שלום עולם RtlHebrew</span><o:p></o:p></p>` +
        P(`<span lang=JA style='font-family:"Yu Mincho",serif;mso-fareast-font-family:"Yu Mincho"'>日本語のテキスト CjkJapanese</span>`) +
        P(`<span lang=ZH-CN style='font-family:"Microsoft YaHei",sans-serif'>中文文本 CjkChinese</span>`)
    ),
    checks: [
        ['Arabic text intact', `/مرحبا بالعالم/.test(root.innerText)`],
        ['Arabic paragraph RTL', `cs(blockOf('RtlArabic')).direction == 'rtl'`],
        ['Hebrew paragraph RTL', `cs(blockOf('RtlHebrew')).direction == 'rtl'`],
        ['Arabic right aligned', `['right','start'].includes(cs(blockOf('RtlArabic')).textAlign)`],
        ['Japanese intact + font', `/日本語のテキスト/.test(root.innerText) && /Yu Mincho/.test(cs(findText('CjkJapanese')).fontFamily)`],
        ['Chinese intact', `/中文文本/.test(root.innerText)`],
    ],
});

add({
    id: 'WD-26', source: S, category: 'International', title: 'Emoji and Wingdings/Symbol characters',
    html: WD(
        P(`Emoji <span style='font-family:"Segoe UI Emoji",sans-serif;mso-bidi-font-family:"Segoe UI Emoji"'>😀👍🎉</span> EmojiEnd`) +
        P(`Smiley <span style='font-family:Wingdings;mso-ascii-font-family:Aptos;mso-hansi-font-family:Aptos;mso-char-type:symbol;mso-symbol-font-family:Wingdings'><span style='mso-char-type:symbol;mso-symbol-font-family:Wingdings'>J</span></span> SmileyEnd`) +
        P(`Copyright © Registered ® Trademark ™ Euro € Em—dash “smart quotes” SymbolsEnd`)
    ),
    checks: [
        ['emoji intact', `/😀👍🎉/.test(root.innerText)`],
        ['Wingdings smiley not shown as plain "J"', `!/Smiley\\s*J\\s*SmileyEnd/.test(root.innerText) || /Wingdings/.test(cs(findText('Smiley').parentElement).fontFamily + (root.innerHTML.match(/Wingdings/)||''))`],
        ['typographic symbols intact', `/© Registered ® Trademark ™ Euro € Em—dash “smart quotes”/.test(root.innerText)`],
    ],
});

add({
    id: 'WD-27', source: S, category: 'Layout', title: 'Empty paragraphs / blank lines and paragraph borders+shading',
    html: WD(
        P('BlankBefore') + `<p class=MsoNormal><o:p>&nbsp;</o:p></p>` + `<p class=MsoNormal><o:p>&nbsp;</o:p></p>` + P('BlankAfter') +
        `<div style='mso-element:para-border-div;border:solid #4EA72E 1.0pt;padding:1.0pt 4.0pt 1.0pt 4.0pt;background:#D9F2D0'><p class=MsoNormal style='background:#D9F2D0;border:none;padding:0in'>BorderedShaded<o:p></o:p></p></div>`
    ),
    checks: [
        ['2 blank lines preserved', `blankBlocks() == 2`],
        ['paragraph shading kept', `rgb(bgOf(findText('BorderedShaded'))) == 'rgb(217,242,208)'`],
        ['paragraph border kept', `(() => { for (let e = findText('BorderedShaded'); e && e != root; e = e.parentElement) if (parseFloat(cs(e).borderTopWidth) > 0) return true; return false })()`],
    ],
});

add({
    id: 'WD-28', source: S, category: 'Lists', title: 'Numbered headings (Heading 1/2 with outline numbering)',
    html: WD(
        `<h1 style='margin-left:.3in;text-indent:-.3in;mso-list:l14 level1 lfo14'><![if !supportLists]><span style='mso-fareast-font-family:"Aptos Display"'><span style='mso-list:Ignore'>1<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp;&nbsp;&nbsp; </span></span></span><![endif]>NumHeadingIntro<o:p></o:p></h1>` +
        P('Body text') +
        `<h2 style='margin-left:.4in;text-indent:-.4in;mso-list:l14 level2 lfo14'><![if !supportLists]><span style='mso-fareast-font-family:"Aptos Display"'><span style='mso-list:Ignore'>1.1<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp;&nbsp;&nbsp; </span></span></span><![endif]>NumHeadingScope<o:p></o:p></h2>` +
        `<h1 style='margin-left:.3in;text-indent:-.3in;mso-list:l14 level1 lfo14'><![if !supportLists]><span style='mso-fareast-font-family:"Aptos Display"'><span style='mso-list:Ignore'>2<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp;&nbsp;&nbsp; </span></span></span><![endif]>NumHeadingDetails<o:p></o:p></h1>`,
        { lists: `\n@list l14 {mso-list-id:1400; mso-list-template-ids:1;}\n@list l14:level1 {mso-level-style-link:"Heading 1"; mso-level-text:%1; mso-level-tab-stop:none; mso-level-number-position:left; margin-left:.3in; text-indent:-.3in;}\n@list l14:level2 {mso-level-style-link:"Heading 2"; mso-level-text:"%1\\.%2"; mso-level-tab-stop:none; mso-level-number-position:left; margin-left:.4in; text-indent:-.4in;}` }
    ),
    checks: [
        ['"1.1" marker shown', `/^1\\.1/.test(markerText(findText('NumHeadingScope')).trim())`],
        ['"2" marker shown', `/^2/.test(markerText(findText('NumHeadingDetails')).trim())`],
        ['heading color kept', `rgb(cs(findText('NumHeadingIntro')).color) == 'rgb(15,71,97)'`],
        ['heading size kept (20pt)', `Math.round(parseFloat(cs(findText('NumHeadingIntro')).fontSize)) == 27`],
    ],
});

add({
    id: 'WD-29', source: S, category: 'Links & references', title: 'Table of contents (field codes, hidden text, dotted tab leaders)',
    html: WD(
        `<p class=MsoToc1 style='tab-stops:right dotted 6.5in'><span class=MsoHyperlink><a href="#_Toc1"><span style='mso-no-proof:yes'>TocIntroduction</span><span style='color:windowtext;display:none;mso-hide:screen;text-decoration:none;text-underline:none'><span style='mso-tab-count:1 dotted'>. </span></span><span style='color:windowtext;display:none;mso-hide:screen'>PAGEREF _Toc1 \\h</span><span style='color:windowtext;mso-no-proof:yes;text-decoration:none'><span style='mso-tab-count:1 dotted'>........................ </span>1</span></a></span><o:p></o:p></p>`,
        { css: '\n p.MsoToc1 {mso-style-priority:39; margin-bottom:5.0pt; font-size:12.0pt; font-family:"Aptos",sans-serif;}' }
    ),
    checks: [
        ['TOC text kept', `!!findText('TocIntroduction')`],
        ['hidden field code not visible', `!/PAGEREF/.test(root.innerText)`],
        ['no dead #_Toc link', `!$$('a').some(a => (a.getAttribute('href')||'').startsWith('#_Toc'))`],
    ],
});

// Large document (performance)
{
    let body = '';
    const lists = T.bulletListDef('l0') + T.numberListDef('l1');
    for (let s = 0; s < 40; s++) {
        body += `<h1>Section ${s}<o:p></o:p></h1>`;
        for (let i = 0; i < 6; i++) body += P(`<span style='color:#333333'>Paragraph ${s}.${i} ` + 'Lorem ipsum dolor sit amet, <b>consectetur</b> adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. '.repeat(3) + `</span>`);
        for (let i = 0; i < 5; i++) body += LP(`Bullet ${s}.${i}`, { pos: i == 0 ? 'First' : i == 4 ? 'Last' : 'Middle' });
        if (s % 4 == 0) body += wdTable(Array.from({ length: 6 }, (_, r) => Array.from({ length: 4 }, (_, c) => td(`R${r}C${c}`, 'width:116pt', 'width=155'))));
    }
    body += P('LargeDocEnd');
    add({
        id: 'WD-30', source: S, category: 'Performance', title: 'Large document (~40 pages: 240 paras, 200 bullets, 10 tables)',
        html: WD(body, { lists }),
        checks: [
            ['all content pasted', `!!findText('LargeDocEnd') && $$('li').length == 200 && $$('table').length == 10`],
            ['paste completes < 3s', `__pasteMs < 3000`],
        ],
    });
}

// ======================= WORD ONLINE =======================
const O = 'Word Online';
T.resetIds();

add({
    id: 'WO-01', source: O, category: 'Text formatting', title: 'Character formatting (plain paragraphs - no list/table/image)',
    html: WO(
        WP(R('Bold', 'font-weight: bold;') + R(' ') + R('Italic', 'font-style: italic;') + R(' ') + R('Underline', 'text-decoration: underline;') + R(' ') + R('Strike', 'text-decoration: line-through;') + R(' ') + R('RedText', 'color: rgb(192, 0, 0);') + R(' ') + R('Highlighted', 'background-color: rgb(255, 255, 0);')) +
        WP(R('TimesText', 'font-family: "Times New Roman", "Times New Roman_MSFontService", serif;') + R(' ') + R('Big24pt', 'font-size: 24pt; line-height: 40px;') + R(' ') + R('Small8pt', 'font-size: 8pt;') + R(' x') + R('sup', 'font-size: 9.1pt; vertical-align: super;') + R(' H') + R('2', 'font-size: 9.1pt; vertical-align: sub;') + R('O'))
    ),
    checks: [
        ['bold', `cs(findText('Bold')).fontWeight >= 600`],
        ['italic', `cs(findText('Italic')).fontStyle == 'italic'`],
        ['underline', `/underline/.test(decorations(findText('Underline')))`],
        ['strike', `/line-through/.test(decorations(findText('Strike')))`],
        ['red', `rgb(cs(findText('RedText')).color) == 'rgb(192,0,0)'`],
        ['highlight', `bgOf(findText('Highlighted')) == 'rgb(255,255,0)'`],
        ['Times', `/Times New Roman/.test(cs(findText('TimesText')).fontFamily)`],
        ['24pt', `Math.round(parseFloat(cs(findText('Big24pt')).fontSize)) == 32`],
        ['superscript', `cs(findText('sup')).verticalAlign == 'super' || !!findText('sup').closest('sup')`],
        ['no Segoe UI 12px leaking as body font', `!/Segoe UI/.test(cs(findText('Bold')).fontFamily)`],
        ['no _MSFontService pseudo-fonts in output', `!/_MSFontService|_EmbeddedFont/.test(root.innerHTML)`],
        ['no white background on text (dark mode safety)', `!$$('*').some(e => /background-color:\\s*rgb\\(255, 255, 255\\)/.test(e.getAttribute('style')||''))`],
        ['no pre-wrap whitespace leaking', `!$$('*').some(e => /white-space:\\s*pre-wrap/.test(e.getAttribute('style')||''))`],
    ],
});

add({
    id: 'WO-02', source: O, category: 'Styles', title: 'Headings and Title',
    html: WO(
        WP(R('WoTitle', 'font-size: 28pt; line-height: 46px; font-family: "Aptos Display", "Aptos Display_EmbeddedFont", "Aptos Display_MSFontService", sans-serif; letter-spacing: -0.5pt;'), { heading: 1 }) +
        WP(R('WoHeading1', 'font-size: 20pt; line-height: 33px; font-family: "Aptos Display", "Aptos Display_MSFontService", sans-serif; color: rgb(15, 71, 97);'), { heading: 1 }) +
        WP(R('WoHeading2', 'font-size: 16pt; line-height: 27px; color: rgb(15, 71, 97);'), { heading: 2 }) +
        WP(R('WoBody'))
    ),
    checks: [
        ['title size 28pt', `Math.round(parseFloat(cs(findText('WoTitle')).fontSize)) == 37`],
        ['H1 color', `rgb(cs(findText('WoHeading1')).color) == 'rgb(15,71,97)'`],
        ['H1 size', `Math.round(parseFloat(cs(findText('WoHeading1')).fontSize)) == 27`],
        ['H2 size', `Math.round(parseFloat(cs(findText('WoHeading2')).fontSize)) == 21`],
    ],
});

add({
    id: 'WO-03', source: O, category: 'Lists', title: 'Bullet list with nesting',
    html: WO(
        WP(R('WoBefore')) +
        WL(R('WoBullet one')) + WL(R('WoBullet nested'), { level: 2, font: 'Courier New' }) + WL(R('WoBullet two')) +
        WP(R('WoAfter'))
    ),
    checks: [
        ['3 LI', `$$('li').length == 3`],
        ['nested depth 2', `listDepth(findText('WoBullet nested')) == 2`],
        ['back to depth 1', `listDepth(findText('WoBullet two')) == 1`],
        ['same list for one/two', `findText('WoBullet one').closest('ul') == findText('WoBullet two').closest('ul')`],
        ['after para not in list', `!findText('WoAfter').closest('li')`],
        ['indent reasonable (<80px)', `findText('WoBullet one').closest('li').getBoundingClientRect().left - root.getBoundingClientRect().left < 80`],
    ],
});

add({
    id: 'WO-04', source: O, category: 'Lists', title: 'Multilevel numbered list (one <ol> per item, as Word Online emits)',
    html: WO(
        WL(R('WoNum one'), { ordered: true, start: 1 }) +
        WL(R('WoNum sub a'), { ordered: true, level: 2, start: 1, levelText: '%2.', styleType: 'lower-alpha' }) +
        WL(R('WoNum sub b'), { ordered: true, level: 2, start: 2, levelText: '%2.', styleType: 'lower-alpha' }) +
        WL(R('WoNum two'), { ordered: true, start: 2 }) +
        WL(R('WoNum three'), { ordered: true, start: 3 })
    ),
    checks: [
        ['5 LI', `$$('li').length == 5`],
        ['renders 2', `renderedNumber(findText('WoNum two')) == 2`],
        ['renders 3', `renderedNumber(findText('WoNum three')) == 3`],
        ['sub renders b', `renderedNumber(findText('WoNum sub b')) == 2`],
        ['sub is lower-alpha', `listType(findText('WoNum sub a')) == 'lower-alpha'`],
        ['sub nested depth 2', `listDepth(findText('WoNum sub a')) == 2`],
    ],
});

add({
    id: 'WO-05', source: O, category: 'Lists', title: 'Numbered list interrupted by a paragraph (continues at 3)',
    html: WO(
        WL(R('WoCont one'), { ordered: true, start: 1 }) + WL(R('WoCont two'), { ordered: true, start: 2 }) +
        WP(R('WoInterrupt')) +
        WL(R('WoCont three'), { ordered: true, start: 3 }) +
        WP(R('WoInterrupt2')) +
        WL(R('WoNew one'), { ordered: true, start: 1, listId: 2 })
    ),
    checks: [
        ['continues at 3', `renderedNumber(findText('WoCont three')) == 3`],
        ['new list restarts at 1', `renderedNumber(findText('WoNew one')) == 1`],
        ['interrupt para not a list item', `!findText('WoInterrupt').closest('li')`],
    ],
});

add({
    id: 'WO-06', source: O, category: 'Tables', title: 'Table with header shading, merged cells and editing handles',
    html: WO(
        woTable([
            [{ html: 'WoHeader', colspan: 2, bg: 'rgb(21, 96, 130)', color: 'rgb(255, 255, 255)' }, { html: 'WoH3', bg: 'rgb(21, 96, 130)', color: 'rgb(255, 255, 255)' }],
            [{ html: 'WoRowSpan', rowspan: 2 }, 'WoB1', 'WoB2'],
            ['WoC1', 'WoC2'],
        ]) + WP(R('WoAfterTable'))
    ),
    checks: [
        ['table present', `$$('table').length == 1`],
        ['no editing handle divs leaked', `!/TableHoverRowHandle|TableColumnResizeHandle|TableInsertRowGapBlank/.test(root.innerHTML)`],
        ['colspan kept', `findText('WoHeader').closest('td,th').colSpan == 2`],
        ['rowspan kept', `findText('WoRowSpan').closest('td,th').rowSpan == 2`],
        ['header shading', `rgb(cs(findText('WoHeader').closest('td,th')).backgroundColor) == 'rgb(21,96,130)'`],
        ['header white text', `rgb(cs(findText('WoHeader')).color) == 'rgb(255,255,255)'`],
        ['borders visible', `parseFloat(cs(findText('WoB1').closest('td')).borderTopWidth) > 0`],
        ['cell padding kept', `findText('WoB1').getBoundingClientRect().left - findText('WoB1').closest('td').getBoundingClientRect().left >= 5`],
    ],
});

add({
    id: 'WO-07', source: O, category: 'Tables', title: 'Table only (no handles) + plain text (WAC detection edge case)',
    html: WO(WP(R('WoPlainBefore')) + woTable([['WoT1', 'WoT2'], ['WoT3', 'WoT4']], { handles: false }) + WP(R('WoPlainAfter'))),
    checks: [
        ['table present', `$$('table').length == 1`],
        ['4 cells', `$$('td').length == 4`],
        ['no negative margin on table container', `!$$('*').some(e => /margin[^;]*-5px/.test(e.getAttribute('style')||''))`],
        ['no display:flex containers leaked', `!$$('*').some(e => cs(e).display == 'flex')`],
    ],
});

add({
    id: 'WO-08', source: O, category: 'Images', title: 'Inline images (data: URI and Office CDN https URL)',
    html: WO(WP(R('WoImgBefore') + woImage('data:image/png;base64,__PNG__')) + WP(woImage('https://euc-word-edit.officeapps.live.com/we/ResReader.ashx?n=E2o1.png&v=00000000-0000-0000-0000-000000000001&usid=x') + R('WoImgAfter'))),
    checks: [
        ['2 images', `$$('img').length == 2`],
        ['data URI image loads', `$$('img').some(i => /^data:/.test(i.getAttribute('src')) && i.naturalWidth > 0)`],
        ['size kept 160x90', `$$('img').some(i => Math.round(i.getBoundingClientRect().width) == 160)`],
        ['no WACImageBorder overlay leaked', `!/WACImageBorder/.test(root.innerHTML) || !$$('span.WACImageBorder,[class*=WACImageBorder]').some(e => cs(e).position == 'absolute')`],
        ['officeapps URL flagged (auth-bound, will break for recipients)', `!$$('img').some(i => /officeapps\\.live\\.com/.test(i.getAttribute('src')))`],
    ],
});

add({
    id: 'WO-09', source: O, category: 'Review', title: 'Comment highlight + hyperlink',
    html: WO(WP(R('WoLink', '') .replace('WoLink', '<a href="https://contoso.com/" target="_blank" rel="noreferrer noopener" class="Hyperlink">WoLink</a>') + R(' ') + `<span class="CommentHighlightRest SCXW1 BCX8" style="background-color: rgba(209, 209, 209, 0.5);">${R('WoCommented')}</span>` + `<span class="CommentHighlightClicked SCXW1 BCX8" style="background-color: rgb(255, 225, 154);">${R('WoCommentClicked')}</span>`)),
    checks: [
        ['link kept', `findText('WoLink').closest('a')?.href == 'https://contoso.com/'`],
        ['comment highlight removed', `bgOf(findText('WoCommented')) == '' || bgOf(findText('WoCommented')) == 'rgba(0,0,0,0)'`],
        ['clicked comment highlight removed', `bgOf(findText('WoCommentClicked')) == '' || bgOf(findText('WoCommentClicked')) == 'rgba(0,0,0,0)'`],
    ],
});

add({
    id: 'WO-10', source: O, category: 'Layout', title: 'Empty paragraphs, selected EOP marker, paragraph spacing',
    html: WO(WP(R('WoP1'), { style: 'margin-bottom: 10.6667px;' }) + WP('', { eopClass: 'Selected ' }) + WP('') + WP(R('WoP2'), { eopClass: 'Selected ' })),
    checks: [
        ['2 blank lines preserved', `blankBlocks() == 2`],
        ['no selection highlight leaked', `!$$('*').some(e => /background-color:\\s*(highlight|rgb\\(0, 120, 215\\))/.test(e.getAttribute('style')||''))`],
        ['no stray nbsp at end of text paragraph', `!/WoP2[\\u00a0 ]+$/.test(blockOf('WoP2').innerText) `],
    ],
});

add({
    id: 'WO-11', source: O, category: 'International', title: 'RTL and CJK paragraphs',
    html: WO(
        WP(R('مرحبا بالعالم WoRtl', 'font-family: Arial, Arial_MSFontService, sans-serif;'), { style: 'text-align: right; direction: rtl;' }).replace('direction: ltr;', 'direction: rtl;').replace('class="OutlineElement Ltr', 'class="OutlineElement Rtl') +
        WP(R('日本語のテキスト WoCjk', 'font-family: "Yu Mincho", "Yu Mincho_MSFontService", serif;'))
    ),
    checks: [
        ['Arabic intact', `/مرحبا بالعالم/.test(root.innerText)`],
        ['RTL direction', `cs(blockOf('WoRtl')).direction == 'rtl'`],
        ['CJK intact', `/日本語のテキスト/.test(root.innerText)`],
    ],
});

{
    let body = '';
    for (let s = 0; s < 40; s++) {
        body += WP(R(`WoSection ${s}`, 'font-size: 20pt; color: rgb(15, 71, 97);'), { heading: 1 });
        for (let i = 0; i < 6; i++) body += WP(R(`Paragraph ${s}.${i} ` + 'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. '.repeat(3)));
        for (let i = 0; i < 5; i++) body += WL(R(`WoBullet ${s}.${i}`));
        if (s % 4 == 0) body += woTable(Array.from({ length: 6 }, (_, r) => Array.from({ length: 4 }, (_, c) => `R${r}C${c}`)));
    }
    body += WP(R('WoLargeDocEnd'));
    add({
        id: 'WO-12', source: O, category: 'Performance', title: 'Large document (~40 pages)',
        html: WO(body),
        checks: [
            ['all content pasted', `!!findText('WoLargeDocEnd') && $$('li').length == 200 && $$('table').length == 10`],
            ['paste completes < 3s', `__pasteMs < 3000`],
        ],
    });
}

// Control: identical to WO-01 plus one Word Online list item, which makes RoosterJS detect 'wacComponents'.
// Differences vs WO-01 isolate what the WAC-specific processing fixes that the 'default' path misses.
{
    const wo01 = fixtures.find(f => f.id == 'WO-01');
    add({
        id: 'WO-13', source: O, category: 'Text formatting', title: 'CONTROL: WO-01 + one list item (forces wacComponents detection)',
        html: wo01.html.replace('<!--EndFragment-->', WL(R('ControlListItem')) + '<!--EndFragment-->'),
        checks: wo01.checks,
    });
}

// ======================= REAL CAPTURES =======================
const realDir = path.join(dir, 'real');
const gh = (file, id, title, category, checks = []) => {
    const d = JSON.parse(fs.readFileSync(path.join(realDir, file), 'utf8'));
    add({ id, source: S, category, title, origin: 'real (GitHub issue attachment)', html: d.rawHtml, text: d.text, checks });
};
gh('gh-22165653-clipboard-word.json', 'RD-01', 'roosterjs#3139: HTML-mode bullet list with nested level (Word Desktop)', 'Lists', [
    ['nested item depth 2', `listDepth(findText('Hello world')) == 2`],
    ['5 LI', `$$('li').length == 5`],
    ['list indent reasonable (<80px)', `$$('li')[0].getBoundingClientRect().left - root.getBoundingClientRect().left < 80`],
]);
gh('gh-21361228-clipboardData.json', 'RD-02', 'roosterjs#3088: table with bullet list in cells (Word Desktop, OneNote-like)', 'Tables', [
    ['table present', `$$('table').length >= 1`],
    ['bullets in cell', `$$('td li').length >= 5`],
    ['no leaked Symbol bullet glyph', `!$$('li').some(li => /^[\\s\\u00a0]*[·]/.test(li.innerText))`],
]);
gh('gh-22623320-clipboardData.7.json', 'RD-03', 'roosterjs#3164: bullets then Tab should nest (Word Desktop)', 'Lists', [
    ['list present', `$$('li').length >= 2`],
]);

// RD-03's capture lost the Word <head>/<meta> (re-serialised by a browser), so detection fails. Re-wrap the
// real body in a Word Desktop document head to see what RoosterJS does with this real list markup when detected.
{
    const rd03 = fixtures.find(f => f.id == 'RD-03');
    const body = rd03.html.replace(/<!--\[if !supportLists\]-->/g, '<![if !supportLists]>').replace(/<!--\[endif\]-->/g, '<![endif]>');
    add({
        id: 'RD-03W', source: S, category: 'Lists', title: 'RD-03 real body re-wrapped in Word Desktop head (indented bullets, level1 inline margin-left:54pt, level2 90pt)',
        origin: 'real body + synthetic head', html: WD(body, { lists: T.bulletListDef('l0') }), text: rd03.text,
        checks: [
            ['list present', `$$('li').length >= 2`],
            ['level 2 nested deeper than level 1', `listDepth(findText('Redundant steps')) > listDepth(findText('Objective:'))`],
            ['level 2 indented right of level 1 (visual)', `leftOf('Redundant steps') > leftOf('Objective:') + 10`],
        ],
    });
}

const tests = JSON.parse(fs.readFileSync(path.join(realDir, 'rooster-tests.json'), 'utf8'));
const seen = new Set(fixtures.map(f => f.html.length));
let n = 4;
tests.filter(t => t.prop == 'rawHtml' && t.html.length > 1000).forEach(t => {
    if (seen.has(t.html.length)) return;
    seen.add(t.html.length);
    const isWac = /OutlineElement|WACImage|ListContainerWrapper/.test(t.html);
    const isWord = /ProgId content=Word|xmlns:w=/.test(t.html);
    if (!isWac && !isWord) return;
    add({
        id: (isWac ? 'RO-' : 'RD-') + String(n++).padStart(2, '0'),
        source: isWac ? O : S,
        category: 'Mixed',
        title: `RoosterJS e2e capture: ${t.ctx || t.file}`,
        origin: 'real (RoosterJS test capture)',
        html: t.html,
    });
});

export default fixtures;
