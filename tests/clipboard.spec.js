// What the cleaner makes of the HTML Word and Excel put on the clipboard.
// The HTML here is written in the shape those programs write it (see
// helpers.js for the wrapping); corpus.spec.js runs the cleaner over HTML
// that Word itself made.
import { test, expect } from '@playwright/test'
import { open, clipHTML, word, li, excel, PNG, PNG_URL, expectSafe } from './helpers.js'

test.beforeEach(async ({ page }) => { await open(page) })
const P = (inner, attrs = '') => '<p class=MsoNormal' + (attrs ? ' ' + attrs : '') + '>' + inner + '<o:p></o:p></p>'

test('which HTML is from Office', async ({ page }) => {
  const source = (html) => page.evaluate((html) => window.office.officeSource(html), html)
  expect(await source(word(P('x')))).toBe('word')
  expect(await source(excel('<tr><td>1</td></tr>'))).toBe('excel')
  expect(await source('<p class="MsoNormal">x</p>')).toBe('word')
  expect(await source('<p style="mso-list:l0 level1 lfo1">x</p>')).toBe('word')
  expect(await source('<html xmlns:o="urn:schemas-microsoft-com:office:office"><body><p>x</p></body></html>')).toBe('office')
  expect(await source('<div class="OutlineElement Ltr SCXW1 BCX0"><p class="Paragraph SCXW1"><span class="TextRun SCXW1">x</span></p></div>')).toBe('office')
  expect(await source('<meta charset="utf-8"><b style="font-weight:normal" id="docs-internal-guid-1"><p>google</p></b>')).toBe('google-docs')
  expect(await source('<google-sheets-html-origin><table><tr><td>1</td></tr></table>')).toBe('google-sheets')
  expect(await source('<span data-sheets-value="{&quot;1&quot;:2}" data-sheets-userformat="{}">one cell</span>')).toBe('google-sheets')
  expect(await source('<html><head><meta name="generator" content="LibreOffice 7.5 (Linux)"/></head><body><p>x</p></body></html>')).toBe('libreoffice')
  expect(await source('<html><head><meta name="Generator" content="Cocoa HTML Writer"></head><body><p class="p1">x</p></body></html>')).toBe('apple')
  for (const other of ['', '<p>plain</p>', '<table><tr><td>1</td></tr></table>', '<p class="msonormal-ish">x</p>', '<p>the word mso-list: in text</p>', '<p>about docs-internal-guid- and LibreOffice</p>']) expect(await source(other), other).toBe(null)
})

test('paragraphs, headings and the marks on text', async ({ page }) => {
  const html = word(
    '<h1>Heading <i>one</i><o:p></o:p></h1>' + '<p class=MsoTitle>The title<o:p></o:p></p>' +
    P("<span lang=EN-US>plain <b>bold</b> <i>italic</i> <u>under</u> <s>struck</s> x<sup>2</sup> H<sub>2</sub>O <b style='mso-bidi-font-weight:normal'><i style='mso-bidi-font-style:normal'>both</i></b></span>") +
    P("<span style='font-weight:bold'>css bold</span> <span style='font-style:italic;text-decoration:underline line-through'>css more</span> <b><span style='font-weight:normal'>not bold</span></b> <span style='vertical-align:super'>up</span>") +
    P("<span style='color:red'>red</span> <span style='color:#00B050'>green</span> <span style='color:black;mso-themecolor:text1'>black</span> <span style='color:windowtext'>auto</span> <span style='background:yellow;mso-highlight:yellow'>marked</span> <span style='font-size:24.0pt;font-family:\"Arial\",sans-serif'>big</span>") +
    P('centred', "align=center style='text-align:center'") + P('right', "style='text-align:right'") + P('justified', "style='text-align:justify'"))
  expect(await clipHTML(page, html)).toBe(
    '<h1>Heading <em>one</em></h1><h1>The title</h1>' +
    '<p>plain <strong>bold</strong> <em>italic</em> <u>under</u> <s>struck</s> x<sup>2</sup> H<sub>2</sub>O <strong><em>both</em></strong></p>' +
    '<p><strong>css bold</strong> <em><u><s>css more</s></u></em> not bold <sup>up</sup></p>' +
    '<p><span style="color: #ff0000">red</span> <span style="color: #00b050">green</span> black auto <mark data-color="#ffff00" style="background-color: #ffff00">marked</mark> big</p>' +
    '<p style="text-align: center">centred</p><p style="text-align: right">right</p><p style="text-align: justify">justified</p>')
  expect(await clipHTML(page, word(P("<span style='font-size:24.0pt;font-family:\"Arial Black\",sans-serif;color:red'>big</span>")), { styles: ['fontSize', 'fontFamily'] })).toBe('<p><span style="font-size: 24pt; font-family: \'Arial Black\'">big</span></p>')
})

test('the look a style gives comes from the style sheet', async ({ page }) => {
  const html = word("<p class=Fancy>styled <span class=Shout>loud</span><o:p></o:p></p><p class=MsoQuote>quoted<o:p></o:p></p><p class=MsoQuote>more<o:p></o:p></p><p class=MsoNormal><a href=\"https://example.com/\"><span class=MsoHyperlink>link</span></a></p>",
    'p.Fancy, li.Fancy, div.Fancy {font-style:italic; text-align:center; color:#C00000;}\nspan.Shout {font-weight:bold; text-transform:uppercase;}')
  expect(await clipHTML(page, html)).toBe('<p style="text-align: center"><span style="color: #c00000"><em>styled </em></span><span style="color: #c00000"><strong><em>LOUD</em></strong></span></p><blockquote><p>quoted</p><p>more</p></blockquote><p><a href="https://example.com/">link</a></p>')
})

test('what Word writes that is not content is left out', async ({ page }) => {
  const html = word(
    P('text<span style=\'mso-spacerun:yes\'>&nbsp;&nbsp; </span>three spaces<span style=\'mso-tab-count:1\'>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; </span>tab') +
    P('wrapped\nover\r\n  lines   in the\tsource') +
    P('<o:p>&nbsp;</o:p>') +
    P("<span style='display:none;mso-hide:all'>hidden</span>shown<span class=MsoCommentReference><span style='mso-special-character:comment'>&nbsp;</span></span>") +
    P("<span style='mso-element:field-begin'></span> TOC \\o \"1-3\" <span style='mso-element:field-separator'></span>field result<span style='mso-element:field-end'></span>") +
    P("line<br>break<br clear=all style='mso-special-character:line-break;page-break-before:always'>page") +
    '<!--[if gte mso 9]><xml><w:WordDocument><w:View>Normal</w:View></w:WordDocument></xml><![endif]-->' +
    "<div style='mso-element:comment-list'><div style='mso-element:comment'><p class=MsoCommentText>a comment</p></div></div>" +
    P('<del>deleted</del><ins>inserted</ins> <w:Sdt ShowingPlcHdr="t" ID="1"><span>in a control</span></w:Sdt> <st1:place w:st="on">Paris</st1:place>'))
  expect(await clipHTML(page, html)).toBe(
    '<p>text \u00a0\u00a0three spaces\ttab</p><p>wrapped over lines in the source</p><p></p><p>shown</p><p>field result</p><p>line<br>breakpage</p><p><u>inserted</u> in a control Paris</p>')
})

test('lists: paragraphs with a bullet typed out become lists', async ({ page }) => {
  const html = word(P('before') + li('l0', 1, '·', 'a', 'MsoListParagraphCxSpFirst') + li('l0', 1, '·', 'b <b>bold</b>', 'MsoListParagraphCxSpMiddle') + li('l0', 2, 'o', 'b1', 'MsoListParagraphCxSpMiddle') + li('l0', 3, '§', 'b1x', 'MsoListParagraphCxSpMiddle') + li('l0', 1, '·', 'c', 'MsoListParagraphCxSpLast') +
    li('l1', 1, '1.', 'one') + li('l1', 2, 'a)', 'one a') + li('l1', 3, 'i.', 'one a i') + li('l1', 2, 'b)', 'one b') + li('l1', 1, '2.', 'two') + P('after'))
  expect(await clipHTML(page, html)).toBe(
    '<p>before</p><ul><li><p>a</p></li><li><p>b <strong>bold</strong></p><ul><li><p>b1</p><ul><li><p>b1x</p></li></ul></li></ul></li><li><p>c</p></li></ul>' +
    '<ol><li><p>one</p><ol type="a"><li><p>one a</p><ol type="i"><li><p>one a i</p></li></ol></li><li><p>one b</p></li></ol></li><li><p>two</p></li></ol><p>after</p>')
})

test('lists: where they start, another list after one, and a second paragraph in an item', async ({ page }) => {
  const html = word(li('l1', 1, '3.', 'three') + li('l1', 1, '4.', 'four') + P('between') + li('l1', 1, '5.', 'five') +
    li('l2', 1, 'C.', 'letters') + "<p class=MsoListParagraph style='margin-left:36.0pt'>more of it<o:p></o:p></p>" + li('l2', 1, 'D.', 'last') +
    li('l1', 3, 'i.', 'deep at once'))
  expect(await clipHTML(page, html)).toBe('<ol start="3"><li><p>three</p></li><li><p>four</p></li></ol><p>between</p><ol start="5"><li><p>five</p></li></ol><ol start="3" type="A"><li><p>letters</p><p>more of it</p></li><li><p>last</p><ol type="i"><li><p>deep at once</p></li></ol></li></ol>')
})

test('lists without the marks of a list around the bullet, as Safari hands them over, and without a style sheet', async ({ page }) => {
  const safari = (list, level, marker, inner) => `<p class="MsoListParagraph" style="text-indent:-18pt;mso-list:${list} level${level} lfo1"><span style="font-family:Symbol"><span style="mso-list:Ignore">${marker}<span style="font:7pt 'Times New Roman'">&nbsp;&nbsp;&nbsp; </span></span></span>${inner}<o:p></o:p></p>`
  expect(await clipHTML(page, word(safari('l0', 1, '·', 'a') + safari('l1', 1, '1.', 'one') + safari('l1', 2, 'a)', 'sub')))).toBe('<ul><li><p>a</p></li></ul><ol><li><p>one</p><ol type="a"><li><p>sub</p></li></ol></li></ol>')
  // No @list rules: the marker says what kind of list it is.
  const bare = (marker, inner, level = 1) => `<p class=MsoListParagraph style='mso-list:l9 level${level} lfo3'><![if !supportLists]><span style='mso-list:Ignore'>${marker}<span>&nbsp;&nbsp;</span></span><![endif]>${inner}</p>`
  expect(await clipHTML(page, '<html xmlns:w="urn:schemas-microsoft-com:office:word"><body>' + bare('·', 'dot') + bare('2.', 'two', 2) + bare('3.', 'three', 2) + bare('o', 'circle') + bare('-', 'dash') + '</body></html>')).toBe(
    '<ul><li><p>dot</p><ol start="2"><li><p>two</p></li><li><p>three</p></li></ol></li><li><p>circle</p></li><li><p>dash</p></li></ul>')
})

test('lists: a numbered heading keeps its number, and the lists Word writes as lists', async ({ page }) => {
  const heading = "<h1 style='mso-list:l1 level1 lfo1'><![if !supportLists]><span style='mso-list:Ignore'>1.<span>&nbsp;&nbsp;</span></span><![endif]>Numbered<o:p></o:p></h1>" +
    "<h2 style='mso-list:l0 level1 lfo2'><![if !supportLists]><span style='mso-list:Ignore'>·<span>&nbsp;</span></span><![endif]>Bulleted<o:p></o:p></h2>"
  expect(await clipHTML(page, word(heading))).toBe('<h1>1. Numbered</h1><h2>Bulleted</h2>')
  // Some items as paragraphs and some as a list in a list.
  const mixed = li('l0', 1, '·', 'one', 'MsoNormal') + "<ul style='margin-top:0cm' type=disc><ul style='margin-top:0cm' type=circle><li class=MsoNormal style='mso-list:l0 level2 lfo1'>sub one<o:p></o:p></li><li class=MsoNormal style='mso-list:l0 level2 lfo1'>sub two<o:p></o:p></li></ul></ul>" + li('l0', 1, '·', 'two', 'MsoNormal')
  expect(await clipHTML(page, word(mixed))).toBe('<ul><li><p>one</p><ul><li><p>sub one</p></li><li><p>sub two</p></li></ul></li><li><p>two</p></li></ul>')
  // Word in the browser: a list of its own for every item.
  const web = (tag, id, level, inner, start = '') => `<div class="ListContainerWrapper SCXW1 BCX0"><${tag} class="NumberListStyle1 SCXW1" role="list"${start}><li data-leveltext="%1." data-listid="${id}" data-aria-posinset="1" data-aria-level="${level}" class="OutlineElement Ltr SCXW1"><p class="Paragraph SCXW1"><span class="TextRun SCXW1"><span class="NormalTextRun SCXW1">${inner}</span></span><span class="EOP SCXW1">&nbsp;</span></p></li></${tag}></div>`
  expect(await clipHTML(page, '<div class="OutlineElement Ltr SCXW1"><p class="Paragraph SCXW1"><span class="TextRun SCXW1">intro</span></p></div>' + web('ol', 5, 1, 'one') + web('ol', 5, 2, 'sub', ' start="1"') + web('ol', 5, 1, 'two', ' start="2"') + web('ul', 7, 1, 'dot'))).toBe(
    '<p>intro</p><ol><li><p>one</p><ol><li><p>sub</p></li></ol></li><li><p>two</p></li></ol><ul><li><p>dot</p></li></ul>')
})

test('tables from Word: merged cells, header rows, cell backgrounds, a table in a cell', async ({ page }) => {
  const cell = (inner, attrs = '') => '<td ' + attrs + " style='border:solid windowtext 1.0pt;padding:0cm 5.4pt 0cm 5.4pt'>" + inner + '</td>'
  const html = word("<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0 style='border-collapse:collapse'><thead><tr>" + cell(P('<b>H1</b>')) + cell(P('H2')) + cell(P('H3')) + '</tr></thead>' +
    '<tr>' + cell(P('wide'), 'colspan=2') + cell(P('tall'), 'rowspan=2') + '</tr>' +
    '<tr>' + cell(P('a') + P('b')) + "<td style='background:#CCCCCC;padding:0cm'>" + P('grey', "align=center style='text-align:center'") + '</td></tr>' +
    '<tr>' + cell('<table class=MsoTableGrid border=1><tr><td>' + P('inner') + '</td></tr></table>' + P('&nbsp;')) + cell('bare text') + cell(P('<o:p>&nbsp;</o:p>')) + '</tr></table>')
  expect(await clipHTML(page, html)).toBe(
    '<table><tbody><tr><th><p><strong>H1</strong></p></th><th><p>H2</p></th><th><p>H3</p></th></tr><tr><td colspan="2"><p>wide</p></td><td rowspan="2"><p>tall</p></td></tr>' +
    '<tr><td><p>a</p><p>b</p></td><td><p style="text-align: center">grey</p></td></tr><tr><td><table><tbody><tr><td><p>inner</p></td></tr></tbody></table><p></p></td><td><p>bare text</p></td><td><p></p></td></tr></tbody></table>')
  expect(await clipHTML(page, html, { styles: ['cellBackground'] })).toContain('<td style="background-color: #cccccc"><p>grey</p></td>')
})

test('pictures: the HTML names files on the other disk, the RTF holds them', async ({ page }) => {
  const hex = PNG.toString('hex')
  const pict = (data, type = '\\pngblip') => '{\\*\\shppict{\\pict{\\*\\picprop\\shplid1025{\\sp{\\sn shapeType}{\\sv 75}}}\\picscalex100\\picscaley100\\picw26\\pich26\\picwgoal15\\pichgoal15' + type + '\\bliptag-1{\\*\\blipuid 00}' + data.replace(/(.{64})/g, '$1\r\n') + '}}{\\nonshppict{\\pict\\picscalex100\\wmetafile8\\picw26 0100090000}}'
  const rtf = '{\\rtf1\\ansi{\\fonttbl{\\f0 Calibri;}}\\pard text ' + pict(hex) + ' more ' + pict('010009000003', '\\emfblip') + ' and ' + pict(hex.toUpperCase(), '\\pngblip') + '\\par}'
  const img = (n, extra = '') => "<span style='mso-no-proof:yes'><!--[if gte vml 1]><v:shape id=\"P" + n + '" type="#_x0000_t75" style=\'width:48pt;height:48pt\'><v:imagedata src="file:///C:/Users/x/AppData/Local/Temp/msohtmlclip1/01/clip_image00' + n + '.png" o:title=""/></v:shape><![endif]--><![if !vml]><img width=64 height=64 src="file:///C:/Users/x/AppData/Local/Temp/msohtmlclip1/01/clip_image00' + n + '.png"' + extra + ' v:shapes="P' + n + '"><![endif]></span>'
  const html = word(P('one ' + img(1, ' alt="A dot"') + ' two ' + img(2) + ' three ' + img(3)) + P('<img src="https://example.com/a.png" width=10 height=20>') + P('<a href="https://example.com/">' + img(4) + '</a>'))
  const pictures = await page.evaluate((rtf) => window.office.rtfPictures(rtf).map((p) => p && { type: p.type, size: p.base64.length, width: p.width }), rtf)
  expect(pictures).toEqual([{ type: 'image/png', size: PNG.toString('base64').length, width: 1 }, null, { type: 'image/png', size: PNG.toString('base64').length, width: 1 }])
  // The second is in a format browsers do not show; the fourth has no data.
  expect(await clipHTML(page, html, { rtf })).toBe('<p>one <img src="' + PNG_URL + '" alt="A dot" width="64" height="64"> two three <img src="' + PNG_URL + '" width="64" height="64"></p><img src="https://example.com/a.png" width="10" height="20">')
  // Without the RTF, or when pictures are not wanted, there are none.
  expect(await clipHTML(page, html)).toBe('<p>one two three</p><img src="https://example.com/a.png" width="10" height="20">')
  expect(await clipHTML(page, html, { rtf, images: false })).toBe('<p>one two three</p>')
})

test('the table Word makes to place a picture is not a table', async ({ page }) => {
  const html = word(P("text <span style='mso-ignore:vglayout'><table cellpadding=0 cellspacing=0 align=left><tr><td width=12 height=3></td></tr><tr><td></td><td><img width=10 height=10 src=\"https://example.com/a.png\"></td></tr></table></span>after") +
    '<table cellpadding=0 cellspacing=0><tr><td width=5></td><td><img width=7 height=7 src="https://example.com/b.png"></td></tr></table>')
  expect(await clipHTML(page, html)).toBe('<p>text <img src="https://example.com/a.png" width="10" height="10">after</p><img src="https://example.com/b.png" width="7" height="7">')
})

test('an empty paragraph with a line under it is a rule, a boxed one is not', async ({ page }) => {
  const html = word(P('a') + "<div style='mso-element:para-border-div;border:none;border-bottom:solid windowtext 1.0pt;padding:0cm 0cm 1.0pt 0cm'>" + P('<o:p>&nbsp;</o:p>', "style='border:none'") + '</div>' + P('b') +
    "<div style='mso-element:para-border-div;border:solid windowtext 1.0pt;padding:1.0pt'>" + P('<o:p>&nbsp;</o:p>') + '</div>' + "<div style='mso-element:para-border-div;border:none;border-bottom:solid windowtext 1.0pt'>" + P('underlined text') + '</div>')
  expect(await clipHTML(page, html)).toBe('<p>a</p><hr><p>b</p><p></p><p>underlined text</p>')
})

test('links: kept when they lead somewhere', async ({ page }) => {
  const html = word(P('<a href="https://example.com/a?b=1&amp;c=2">web</a> <a href="mailto:a@example.com">mail</a> <a href="#_Toc123">inside</a> <a href="file:///C:/Users/x/doc.docx#part">file</a> <a name="_Toc123">target</a> <a href="javascript:alert(1)">script</a> <a href="https://example.com/"><b>bold</b> <u>link</u></a>'))
  const out = await clipHTML(page, html)
  expect(out).toBe('<p><a href="https://example.com/a?b=1&amp;c=2">web</a> <a href="mailto:a@example.com">mail</a> inside file target script <a href="https://example.com/"><strong>bold</strong> link</a></p>')
  expectSafe(out)
})

test('cells copied in Excel', async ({ page }) => {
  const rows = "<tr height=20 style='height:15.0pt'><td height=20 class=xl65 width=64 style='height:15.0pt;width:48pt'>Name</td><td class=xl65 width=64>Count</td><td class=xl67 width=64>Mid</td></tr>" +
    "<tr height=20><td height=20 class=xl66>Fill</td><td class=xl69 align=right x:num=\"1234.5\">1234.50</td><td class=xl68>red</td></tr>" +
    "<tr height=20><td height=20 colspan=2 style='mso-ignore:colspan'>long text that runs over</td><td>two<br style='mso-data-placement:same-cell'>lines</td></tr>" +
    "<tr height=20><td colspan=2 rowspan=1 class=xl67>merged</td><td><font class=\"font5\">rich</font><font class=\"font0\"> text</font></td></tr>" +
    "<tr height=20><td style='display:none'>hidden</td><td></td><td><a href=\"https://example.com/\">link</a></td></tr>"
  const html = excel(rows)
  expect(await clipHTML(page, html)).toBe('<table><tbody>' +
    '<tr><td><p><strong>Name</strong></p></td><td><p><strong>Count</strong></p></td><td><p style="text-align: center">Mid</p></td></tr>' +
    '<tr><td><p>Fill</p></td><td><p style="text-align: right">1234.50</p></td><td><p><span style="color: #ff0000"><em>red</em></span></p></td></tr>' +
    '<tr><td><p>long text that runs over</p></td><td><p></p></td><td><p>two<br>lines</p></td></tr>' +
    '<tr><td colspan="2"><p style="text-align: center">merged</p></td><td><p><span style="color: #ff0000"><strong>rich</strong></span> text</p></td></tr>' +
    '<tr><td><p></p></td><td><p><a href="https://example.com/">link</a></p></td></tr></tbody></table>')
  expect(await clipHTML(page, html, { styles: ['cellBackground'] })).toContain('<td style="background-color: #ffff00"><p>Fill</p></td>')
  // One cell is its text, not a table.
  expect(await clipHTML(page, excel('<tr height=20><td height=20 class=xl65 width=64>just <i>this</i></td></tr>'))).toBe('<p><strong>just </strong><strong><em>this</em></strong></p>')
})

test('nothing that runs comes through', async ({ page }) => {
  const hostile = word(
    P('<script>alert(1)</script><img src=x onerror=alert(1)><svg onload=alert(1)><circle/></svg><iframe src="https://evil.example/"></iframe><object data="x"></object><embed src="x"><math><mtext></mtext></math>') +
    P('<a href="javascript:alert(1)" onclick="alert(1)">a</a> <a href=" JaVa&#9;ScRiPt:alert(1)">b</a> <a href="vbscript:x">c</a> <a href="data:text/html,<script>alert(1)</script>">d</a>') +
    P("<span style='color:red;background:url(javascript:alert(1))' onmouseover=alert(1)>styled</span> <span style='color:expression(alert(1))'>old</span> <span style=\"font-family:'x;} *{display:none}'\">font</span>") +
    P('<img src="data:image/svg+xml;base64,PHN2ZyBvbmxvYWQ9YWxlcnQoMSk+" alt=\'"><script>alert(1)</script>\'><img src="data:text/html;base64,PHNjcmlwdD4=">') +
    '<form action="https://evil.example/"><input name=x><button>go</button></form><style>*{display:none}</style><link rel=stylesheet href="https://evil.example/x.css"><meta http-equiv=refresh content="0;url=https://evil.example/">' +
    '<table onclick=alert(1)><tr onmouseover=alert(1)><td onclick=alert(1) style="background:url(x)" colspan="2&quot; onclick=&quot;alert(1)">cell</td></tr></table>' +
    li('l0', 1, '<img src=x onerror=alert(1)>', 'item <b onclick=alert(1)>x</b>'))
  for (const styles of [undefined, ['color', 'highlight', 'align', 'fontSize', 'fontFamily', 'cellBackground']]) {
    const out = await clipHTML(page, hostile, { styles })
    expectSafe(out)
    expect(out).toContain('styled')
    expect(out).toContain('<td')
    const found = await page.evaluate((out) => {
      window.ran = 0
      const el = document.createElement('div')
      el.innerHTML = out
      document.body.appendChild(el)
      const count = { bad: el.querySelectorAll('script, iframe, object, embed, svg, math, form, input, style, link, meta').length, handlers: Array.from(el.querySelectorAll('*')).filter((e) => Array.from(e.attributes).some((a) => /^on/i.test(a.name))).length, images: el.querySelectorAll('img').length }
      el.remove()
      return count
    }, out)
    expect(found).toEqual({ bad: 0, handlers: 0, images: 0 })
  }
  expect(page.errors).toEqual([])
})

test('footnotes: their numbers in the text, the notes in a list at the end', async ({ page }) => {
  const ref = (n, back) => `<a style='mso-footnote-id:ftn${n}' href="#_ftn${back ? 'ref' : ''}${n}" name="_ftn${back ? '' : 'ref'}${n}" title=""><span class=MsoFootnoteReference><span style='mso-special-character:footnote'><![if !supportFootnotes]><span class=MsoFootnoteReference><span style='font-size:10.0pt'>[${n}]</span></span><![endif]></span></span></a>`
  const html = word(P('First' + ref(1) + ' and second' + ref(2) + '.') +
    "<div style='mso-element:footnote-list'><![if !supportFootnotes]><br clear=all><hr align=left size=1 width=\"33%\"><![endif]>" +
    "<div style='mso-element:footnote' id=ftn1><p class=MsoFootnoteText>" + ref(1, true) + ' A <i>note</i>.<o:p></o:p></p></div>' +
    "<div style='mso-element:footnote' id=ftn2><p class=MsoFootnoteText>" + ref(2, true) + ' Another.<o:p></o:p></p></div></div>')
  expect(await clipHTML(page, html)).toBe('<p>First<sup>1</sup> and second<sup>2</sup>.</p><hr><ol><li><p>A <em>note</em>.</p></li><li><p>Another.</p></li></ol>')
})

test('text set in a symbol font is the characters it looks like', async ({ page }) => {
  const html = word(P("angle <span style='font-family:Symbol'>Ð</span> and <span style='font-family:Symbol;mso-char-type:symbol'>p</span>r<sup>2</sup> <span style='font-family:Wingdings;mso-char-type:symbol;mso-symbol-font-family:Wingdings'><span style='mso-char-type:symbol;mso-symbol-font-family:Wingdings'>ü</span></span> done"))
  expect(await clipHTML(page, html)).toBe('<p>angle ∠ and πr<sup>2</sup> ✔ done</p>')
})

test('every look is kept when asked, and none when not', async ({ page }) => {
  const html = word(
    "<p class=MsoNormal dir=RTL style='margin-left:36.0pt;line-height:150%;text-align:right;direction:rtl'><span style='color:red;font-size:14.0pt;font-family:\"Georgia\",serif'>indented</span><o:p></o:p></p>" +
    li('l0', 1, '·', 'disc') + li('l0', 2, 'o', 'circle') + li('l0', 3, '§', 'square') +
    "<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0><tr><td width=200 style='width:150.0pt;background:#DDDDDD'>" + P('wide') + "</td><td width=100 style='width:75.0pt'>" + P('narrow') + '</td></tr><tr><td colspan=2 width=300>' + P('both') + '</td></tr></table>' +
    '<pre>line one\n  line two</pre>')
  expect(await clipHTML(page, html, { styles: 'keep' })).toBe(
    '<p dir="rtl" style="text-align: right; margin-left: 48px; line-height: 1.5"><span style="color: #ff0000; font-size: 14pt; font-family: Georgia">indented</span></p>' +
    '<ul style="list-style-type: disc"><li><p>disc</p><ul style="list-style-type: circle"><li><p>circle</p><ul style="list-style-type: square"><li><p>square</p></li></ul></li></ul></li></ul>' +
    '<table><tbody><tr><td colwidth="200" style="background-color: #dddddd"><p><span style="font-size: 11pt; font-family: Calibri">wide</span></p></td><td colwidth="100"><p><span style="font-size: 11pt; font-family: Calibri">narrow</span></p></td></tr><tr><td colspan="2" colwidth="200,100"><p><span style="font-size: 11pt; font-family: Calibri">both</span></p></td></tr></tbody></table>' +
    '<pre><code>line one\n  line two</code></pre>')
  expect(await clipHTML(page, html, { styles: 'clean' })).toBe(
    '<p>indented</p><ul><li><p>disc</p><ul><li><p>circle</p><ul><li><p>square</p></li></ul></li></ul></li></ul>' +
    '<table><tbody><tr><td><p>wide</p></td><td><p>narrow</p></td></tr><tr><td colspan="2"><p>both</p></td></tr></tbody></table><pre><code>line one\n  line two</code></pre>')
  // As it comes: colour, highlight, alignment and direction.
  expect(await clipHTML(page, html)).toContain('<p dir="rtl" style="text-align: right"><span style="color: #ff0000">indented</span></p>')
})

test('content copied in Google Docs', async ({ page }) => {
  const span = (text, css = '') => `<span style="font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:400;font-style:normal;font-variant:normal;text-decoration:none;vertical-align:baseline;white-space:pre;white-space:pre-wrap;${css}">${text}</span>`
  const para = (inner, css = '') => `<p dir="ltr" style="line-height:1.38;margin-top:0pt;margin-bottom:0pt;${css}">${inner}</p>`
  const item = (type, inner, extra = '') => `<li dir="ltr" style="list-style-type:${type};font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:400;font-style:normal;vertical-align:baseline;white-space:pre;" aria-level="1"${extra}>${inner}</li>`
  const html = '<meta charset="utf-8"><b style="font-weight:normal;" id="docs-internal-guid-9f1c2d3e-7fff-1234-abcd-0123456789ab">' +
    `<h1 dir="ltr" style="line-height:1.38;margin-top:20pt;margin-bottom:6pt;">${span('Heading', 'font-size:20pt;')}</h1>` +
    para(span('plain ') + span('bold', 'font-weight:700;') + span(' ') + span('italic', 'font-style:italic;') + span(' ') + span('under', 'text-decoration:underline;') + span(' ') + span('red', 'color:#ff0000;') + span(' ') + span('marked', 'background-color:#ffff00;') + span(' x') + span('2', 'vertical-align:super;font-size:0.6em;') +
      ' <a href="https://example.com/" style="text-decoration:none;">' + span('link', 'color:#1155cc;text-decoration:underline;') + '</a>') +
    para(span('centred'), 'text-align:center;') + '<br />' +
    '<ol style="margin-top:0;margin-bottom:0;padding-inline-start:48px;">' + item('decimal', para(span('one'))) +
      '<ol style="margin-top:0;margin-bottom:0;padding-inline-start:48px;">' + item('lower-alpha', para(span('one a'))) + '<ul style="margin-top:0;margin-bottom:0;">' + item('square', para(span('deep'))) + '</ul></ol>' +
      item('decimal', para(span('two'))) + '</ol>' +
    '<ul style="margin-top:0;margin-bottom:0;padding-inline-start:28px;">' +
      item('none', '<img src="data:image/png;base64,iVBORw0KGgo=" width="17.25" height="17.25" role="checkbox" aria-checked="true" aria-hidden="true" />' + `<p dir="ltr" role="presentation" style="line-height:1.38;">${span('done')}</p>`, ' role="checkbox" aria-checked="true"') +
      item('none', `<p dir="ltr" role="presentation" style="line-height:1.38;">${span('to do')}</p>`, ' role="checkbox" aria-checked="false"') + '</ul>' +
    '<div dir="ltr" style="margin-left:0pt;" align="left"><table style="border:none;border-collapse:collapse;"><colgroup><col width="120" /><col width="80" /></colgroup><tbody><tr style="height:0pt">' +
      `<td style="border:solid #000000 1pt;vertical-align:top;background-color:#d9ead3;padding:5pt;">${para(span('cell', 'font-weight:700;'))}</td><td style="border:solid #000000 1pt;vertical-align:top;padding:5pt;">${para(span('other'))}</td></tr></tbody></table></div>` +
    '</b><br class="Apple-interchange-newline">'
  expect(await clipHTML(page, html)).toBe(
    '<h1>Heading</h1><p>plain <strong>bold</strong> <em>italic</em> <u>under</u> <span style="color: #ff0000">red</span> <mark data-color="#ffff00" style="background-color: #ffff00">marked</mark> x<sup>2</sup> <a href="https://example.com/">link</a></p>' +
    '<p style="text-align: center">centred</p><p></p>' +
    '<ol><li><p>one</p><ol type="a"><li><p>one a</p><ul><li><p>deep</p></li></ul></li></ol></li><li><p>two</p></li></ol>' +
    '<ul data-type="taskList"><li data-type="taskItem" data-checked="true"><p>done</p></li><li data-type="taskItem" data-checked="false"><p>to do</p></li></ul>' +
    '<table><tbody><tr><td><p><strong>cell</strong></p></td><td><p>other</p></td></tr></tbody></table>')
  const kept = await clipHTML(page, html, { styles: 'keep' })
  expect(kept).toContain('<td colwidth="120" style="background-color: #d9ead3">')
  expect(kept).toContain('<ul style="list-style-type: square">')
  expect(kept).toContain('line-height: 1.38')
})

test('cells copied in Google Sheets and in LibreOffice', async ({ page }) => {
  const sheets = '<google-sheets-html-origin><style type="text/css"><!--td {border: 1px solid #cccccc;}br {mso-data-placement:same-cell;}--></style><table xmlns="http://www.w3.org/1999/xhtml" cellspacing="0" cellpadding="0" dir="ltr" border="1" style="table-layout:fixed;font-size:10pt;font-family:Arial;width:0px;border-collapse:collapse;border:none" data-sheets-root="1"><colgroup><col width="100"/><col width="100"/></colgroup><tbody>' +
    '<tr style="height:21px;"><td style="overflow:hidden;padding:2px 3px 2px 3px;vertical-align:bottom;font-weight:bold;" data-sheets-value="{&quot;1&quot;:2,&quot;2&quot;:&quot;Item&quot;}">Item</td><td style="overflow:hidden;padding:2px 3px;vertical-align:bottom;background-color:#ffff00;text-align:right;" data-sheets-value="{&quot;1&quot;:3,&quot;3&quot;:12.5}" data-sheets-numberformat="{&quot;1&quot;:2,&quot;2&quot;:&quot;0.00&quot;,&quot;3&quot;:1}">12.50</td></tr>' +
    '<tr style="height:21px;"><td style="overflow:hidden;padding:2px 3px;vertical-align:bottom;" rowspan="1" colspan="2" data-sheets-value="{&quot;1&quot;:2,&quot;2&quot;:&quot;wide&quot;}">wide<br/>two lines</td></tr></tbody></table>'
  expect(await clipHTML(page, sheets, { styles: ['align', 'cellBackground'] })).toBe('<table><tbody><tr><td><p><strong>Item</strong></p></td><td style="background-color: #ffff00"><p style="text-align: right">12.50</p></td></tr><tr><td colspan="2"><p>wide<br>two lines</p></td></tr></tbody></table>')
  expect(await clipHTML(page, '<style type="text/css"><!--td {border: 1px solid #cccccc;}--></style><span style="font-size:10pt;font-family:Arial;font-weight:bold;" data-sheets-value="{&quot;1&quot;:2,&quot;2&quot;:&quot;one&quot;}" data-sheets-userformat="{&quot;2&quot;:16897}">one cell</span>')).toBe('<p><strong>one cell</strong></p>')
  const calc = '<html><head><meta http-equiv="content-type" content="text/html; charset=utf-8"/><title></title><meta name="generator" content="LibreOffice 7.5.3.2 (Linux)"/><style type="text/css">body,div,table,thead,tbody,tfoot,tr,th,td,p { font-family:"Liberation Sans"; font-size:x-small }</style></head><body><table cellspacing="0" border="0"><colgroup width="85"></colgroup><colgroup width="120"></colgroup>' +
    '<tr><td height="17" align="left"><b>Name</b></td><td align="right" bgcolor="#FFFF00" sdval="5" sdnum="1033;"><font color="#FF0000">5</font></td></tr></table></body></html>'
  expect(await clipHTML(page, calc, { styles: 'keep' })).toBe('<table><tbody><tr><td colwidth="85"><p><strong>Name</strong></p></td><td colwidth="120" style="background-color: #ffff00"><p style="text-align: right"><span style="color: #ff0000">5</span></p></td></tr></tbody></table>')
  const writer = '<html><head><meta name="generator" content="LibreOffice 7.5.3.2 (Linux)"/></head><body lang="en-US" dir="ltr"><h2 class="western">Head</h2><p style="line-height: 100%; margin-bottom: 0in"><font color="#c9211e"><font face="Liberation Serif, serif"><font size="4" style="font-size: 14pt"><b>big red</b></font></font></font> <span style="background: #ffff00">marked</span></p><ol><li><p style="margin-bottom: 0in">one</p><ol type="a"><li><p>sub</p></li></ol></li></ol></body></html>'
  expect(await clipHTML(page, writer)).toBe('<h2>Head</h2><p><span style="color: #c9211e"><strong>big red</strong></span> <mark data-color="#ffff00" style="background-color: #ffff00">marked</mark></p><ol><li><p>one</p><ol type="a"><li><p>sub</p></li></ol></li></ol>')
})

test('content copied in a Mac application (the sample is what the system itself wrote)', async ({ page }) => {
  const { readFileSync } = await import('node:fs')
  const html = readFileSync('tests/fixtures/cocoa.html', 'utf8')
  expect(await page.evaluate((html) => window.office.officeSource(html), html)).toBe('apple')
  expect(await clipHTML(page, html, { styles: ['color', 'align', 'cellBackground'] })).toBe(
    '<p><strong>Title</strong></p><p>Plain <strong>bold</strong> <em>italic</em> <u>under</u> <span style="color: #fb0007">red</span> <a href="https://example.com/">link</a></p><p style="text-align: center">centred</p>' +
    '<ul><li><p>one</p></li><li><p>two</p><ul><li><p>nested</p></li></ul></li></ul><ol><li><p>first</p></li></ol><table><tbody><tr><td><p>a</p></td><td style="background-color: #ffff0b"><p>b</p></td></tr></tbody></table>')
})
