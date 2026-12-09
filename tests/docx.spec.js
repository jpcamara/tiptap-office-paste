// What the reader makes of a .docx file, part by part. The files are built
// here from the XML a document has inside, so each test says exactly what it
// is given.
import { test, expect } from '@playwright/test'
import { open, docx, docxHTML, p, r, styled, item, tc, tr, tbl, picture, PNG_URL, expectSafe, STYLES, NUMBERING } from './helpers.js'

test.beforeEach(async ({ page }) => { await open(page) })
const html = (page, body, parts, options) => docxHTML(page, docx(body, parts), options)

test('paragraphs and the marks on text', async ({ page }) => {
  const body = p(r('plain ') + r('bold', '<w:b/>') + r(' ') + r('italic', '<w:i/>') + r(' ') + r('under', '<w:u w:val="single"/>') + r(' ') + r('struck', '<w:strike/>') + r(' ') + r('double', '<w:dstrike/>')) +
    p(r('x') + r('2', '<w:vertAlign w:val="superscript"/>') + r(' H') + r('2', '<w:vertAlign w:val="subscript"/>') + r('O')) +
    p(r('all', '<w:b/><w:i/><w:u w:val="double"/><w:strike/>'))
  expect(await html(page, body)).toBe(
    '<p>plain <strong>bold</strong> <em>italic</em> <u>under</u> <s>struck</s> <s>double</s></p>' +
    '<p>x<sup>2</sup> H<sub>2</sub>O</p>' +
    '<p><strong><em><u><s>all</s></u></em></strong></p>')
})

test('a mark that is turned off, and marks that come from styles', async ({ page }) => {
  const body = p(r('off', '<w:b w:val="0"/><w:i w:val="false"/><w:u w:val="none"/>') + r(' on', '<w:b w:val="1"/>')) +
    // The paragraph's style is bold: its text is, a run can say it is not, and
    // a run in a style that is bold too is not (the two turn each other off).
    p(r('style ') + r('not', '<w:b w:val="0"/>') + r(' both', '<w:rStyle w:val="Emph"/>'), styled('Strong')) +
    p(r('run style', '<w:rStyle w:val="Emph"/>'))
  expect(await html(page, body)).toBe(
    '<p>off<strong> on</strong></p>' +
    '<p><strong>style </strong>not<em> both</em></p>' +
    '<p><strong><em>run style</em></strong></p>')
})

test('colours, highlights, sizes and fonts are kept as asked', async ({ page }) => {
  const body = p(r('red', '<w:color w:val="FF0000"/>') + r(' auto', '<w:color w:val="auto"/>') + r(' black', '<w:color w:val="000000"/>') +
    r(' marked', '<w:highlight w:val="yellow"/>') + r(' shaded', '<w:shd w:val="clear" w:fill="00FF00"/>') + r(' both', '<w:highlight w:val="cyan"/><w:shd w:fill="FF0000"/>') +
    r(' big', '<w:sz w:val="48"/>') + r(' arial', '<w:rFonts w:ascii="Arial"/>'))
  expect(await html(page, body)).toBe('<p><span style="color: #ff0000">red</span> auto black<mark data-color="#ffff00" style="background-color: #ffff00"> marked</mark><mark data-color="#00ff00" style="background-color: #00ff00"> shaded</mark><mark data-color="#00ffff" style="background-color: #00ffff"> both</mark> big arial</p>')
  expect(await html(page, body, {}, { styles: [] })).toBe('<p>red auto black marked shaded both big arial</p>')
  expect(await html(page, body, {}, { styles: ['fontSize', 'fontFamily'] })).toBe(
    '<p><span style="font-size: 11pt; font-family: Calibri">red auto black marked shaded both</span><span style="font-size: 24pt; font-family: Calibri"> big</span><span style="font-size: 11pt; font-family: Arial"> arial</span></p>')
})

test('headings come from the style: its name, what it is based on, or its outline level', async ({ page }) => {
  const body = p(r('One'), styled('Heading1')) + p(r('Two') + r(' bold', '<w:b/>') + r(' italic', '<w:i/>'), styled('Heading2')) + p(r('Title'), styled('Title')) +
    p(r('Based'), styled('Chapter')) + p(r('Outline'), styled('Outlined')) + p(r('Seven'), styled('Heading7')) + p(r('Body'))
  // The colour and weight of a heading style are the style's, not the text's.
  expect(await html(page, body)).toBe('<h1>One</h1><h2>Two bold<em> italic</em></h2><h1>Title</h1><h2>Based</h2><h3>Outline</h3><h6>Seven</h6><p>Body</p>')
})

test('alignment, from the paragraph or its style', async ({ page }) => {
  const body = p(r('c'), '<w:jc w:val="center"/>') + p(r('r'), '<w:jc w:val="right"/>') + p(r('e'), '<w:jc w:val="end"/>') + p(r('j'), '<w:jc w:val="both"/>') + p(r('l'), '<w:jc w:val="left"/>') +
    p(r('s'), styled('Centered')) + p(r('o'), styled('Centered') + '<w:jc w:val="left"/>') + p(r('h'), styled('Heading1') + '<w:jc w:val="center"/>')
  expect(await html(page, body)).toBe('<p style="text-align: center">c</p><p style="text-align: right">r</p><p style="text-align: right">e</p><p style="text-align: justify">j</p><p>l</p><p style="text-align: center">s</p><p>o</p><h1 style="text-align: center">h</h1>')
  expect(await html(page, body, {}, { styles: [] })).toBe('<p>c</p><p>r</p><p>e</p><p>j</p><p>l</p><p>s</p><p>o</p><h1>h</h1>')
})

test('lists: bullets and numbers, nested', async ({ page }) => {
  const body = p(r('before')) + p(r('a'), item(1)) + p(r('b'), item(1)) + p(r('b1'), item(1, 1)) + p(r('b1x'), item(1, 2)) + p(r('c'), item(1)) +
    p(r('one'), item(2)) + p(r('one a'), item(2, 1)) + p(r('one a i'), item(2, 2)) + p(r('one b'), item(2, 1)) + p(r('two'), item(2)) + p(r('after'))
  expect(await html(page, body)).toBe(
    '<p>before</p><ul><li><p>a</p></li><li><p>b</p><ul><li><p>b1</p><ul><li><p>b1x</p></li></ul></li></ul></li><li><p>c</p></li></ul>' +
    '<ol><li><p>one</p><ol type="a"><li><p>one a</p><ol type="i"><li><p>one a i</p></li></ol></li><li><p>one b</p></li></ol></li><li><p>two</p></li></ol><p>after</p>')
})

test('a numbered list goes on counting after a paragraph, starts again when it is another list, and takes a deeper list of another kind into its item', async ({ page }) => {
  const body = p(r('one'), item(2)) + p(r('two'), item(2)) + p(r('between')) + p(r('three'), item(2)) +
    p(r('again'), item(4)) + p(r('from five'), item(3, 2))
  expect(await html(page, body)).toBe('<ol><li><p>one</p></li><li><p>two</p></li></ol><p>between</p><ol start="3"><li><p>three</p></li></ol><ol><li><p>again</p><ol type="I"><li><p>from five</p></li></ol></li></ol>')
})

test('a list that skips a level, a list item that is empty, and a second paragraph in an item', async ({ page }) => {
  const body = p(r('deep'), item(1, 2)) + p(r('top'), item(1)) + p('', item(1)) + p(r('more'), styled('ListParagraph')) + p(r('last'), item(1))
  expect(await html(page, body)).toBe('<ul><li><p>deep</p></li><li><p>top</p></li><li><p></p><p>more</p></li><li><p>last</p></li></ul>')
})

test('a list by the style of its paragraphs, and no list where the number is 0', async ({ page }) => {
  const body = p(r('styled one'), styled('ListNumber')) + p(r('styled two'), styled('ListNumber')) + p(r('not'), styled('ListNumber') + '<w:numPr><w:numId w:val="0"/></w:numPr>')
  expect(await html(page, body)).toBe('<ol><li><p>styled one</p></li><li><p>styled two</p></li></ol><p>not</p>')
})

test('a numbered heading stays a heading and keeps its number as text', async ({ page }) => {
  const body = p(r('Start'), styled('Heading1') + item(3, 0)) + p(r('Part'), styled('Heading2') + item(3, 1)) + p(r('Part'), styled('Heading2') + item(3, 1)) + p(r('Next'), styled('Heading1') + item(3, 0)) + p(r('Sub'), styled('Heading2') + item(3, 1))
  expect(await html(page, body)).toBe('<h1>5 Start</h1><h2>5.1 Part</h2><h2>5.2 Part</h2><h1>6 Next</h1><h2>6.1 Sub</h2>')
})

test('tables: merged cells, header rows, a table in a cell', async ({ page }) => {
  const body = tbl(
    tr(tc(p(r('H1'))) + tc(p(r('H2'))) + tc(p(r('H3'))), '<w:tblHeader/>') +
    tr(tc(p(r('wide')), '<w:gridSpan w:val="2"/>') + tc(p(r('tall')), '<w:vMerge w:val="restart"/>')) +
    tr(tc(p(r('a')) + p(r('b'))) + tc(tbl(tr(tc(p(r('in')))))+ p('')) + tc(p(''), '<w:vMerge/>')) +
    tr(tc(p(r('x')), '<w:shd w:val="clear" w:fill="CCCCCC"/>') + tc(p(r('y'), '<w:jc w:val="center"/>')) + tc(p(r('z')))))
  expect(await html(page, body)).toBe(
    '<table><tbody><tr><th><p>H1</p></th><th><p>H2</p></th><th><p>H3</p></th></tr>' +
    '<tr><td colspan="2"><p>wide</p></td><td rowspan="2"><p>tall</p></td></tr>' +
    '<tr><td><p>a</p><p>b</p></td><td><table><tbody><tr><td><p>in</p></td></tr></tbody></table><p></p></td></tr>' +
    '<tr><td><p>x</p></td><td><p style="text-align: center">y</p></td><td><p>z</p></td></tr></tbody></table>')
  expect(await html(page, tbl(tr(tc(p(r('x')), '<w:shd w:fill="CCCCCC"/>'))), {}, { styles: ['cellBackground'] })).toBe('<table><tbody><tr><td style="background-color: #cccccc"><p>x</p></td></tr></tbody></table>')
})

test('links: the element, the field, and the ones that go nowhere', async ({ page }) => {
  const rels = [{ id: 'rId10', type: 'hyperlink', target: 'https://example.com/a?b=1&amp;c=2', external: true }, { id: 'rId11', type: 'hyperlink', target: 'javascript:alert(1)', external: true }, { id: 'rId12', type: 'hyperlink', target: 'mailto:a@example.com', external: true }]
  const field = (instr, inner) => '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">' + instr + '</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + inner + '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  const body = p(r('see ') + '<w:hyperlink r:id="rId10">' + r('here', '<w:rStyle w:val="Hyperlink"/>') + r(' bold', '<w:b/>') + '</w:hyperlink>' + r('.')) +
    p('<w:hyperlink r:id="rId10" w:anchor="part">' + r('anchored') + '</w:hyperlink>' + '<w:hyperlink w:anchor="inside">' + r(' inside') + '</w:hyperlink>' + '<w:hyperlink r:id="rId11">' + r(' script') + '</w:hyperlink>' + '<w:hyperlink r:id="rId12">' + r(' mail') + '</w:hyperlink>') +
    p(field(' HYPERLINK "https://example.org/" \\o "tip" ', r('field')) + r(' ') + field(' HYPERLINK \\l "bookmark" ', r('local')) + r(' ') + field(' PAGE ', r('7')) + r(' ') + '<w:fldSimple w:instr=" HYPERLINK &quot;https://example.net/&quot; ">' + r('simple') + '</w:fldSimple>')
  const out = await html(page, body, { rels })
  // A link's colour and underline are the editor's to give.
  expect(out).toBe(
    '<p>see <a href="https://example.com/a?b=1&amp;c=2">here<strong> bold</strong></a>.</p>' +
    '<p><a href="https://example.com/a?b=1&amp;c=2#part">anchored</a> inside script<a href="mailto:a@example.com"> mail</a></p>' +
    '<p><a href="https://example.org/">field</a> local 7 <a href="https://example.net/">simple</a></p>')
  expectSafe(out)
})

test('pictures: in the file, linked, sized, described, and those a browser does not show', async ({ page }) => {
  const rels = [{ id: 'rId20', type: 'image', target: 'media/image1.png' }, { id: 'rId21', type: 'image', target: 'media/image2.emf' }, { id: 'rId22', type: 'image', target: 'https://example.com/pic.png', external: true }, { id: 'rId23', type: 'hyperlink', target: 'https://example.com/', external: true }, { id: 'rId24', type: 'image', target: 'file:///C:/secret.png', external: true }]
  const body = p(r('a ') + picture('rId20', { descr: 'A &quot;dot&quot;' }) + r(' b')) + p(picture('rId21')) + p(picture('rId22', { kind: 'link', cx: 0, cy: 0 })) + p(picture('rId20', { link: 'rId23' })) + p(picture('rId24', { kind: 'link' })) +
    p('<w:r><w:pict><v:shape style="width:30pt;height:15pt"><v:imagedata r:id="rId20" o:title="old"/></v:shape></w:pict></w:r>')
  const out = await html(page, body, { rels })
  expect(out).toBe(
    '<p>a <img src="' + PNG_URL + '" alt="A &quot;dot&quot;" width="100" height="50"> b</p><p></p>' +
    // A picture alone in its paragraph is written without the paragraph.
    '<img src="https://example.com/pic.png">' +
    '<a href="https://example.com/"><img src="' + PNG_URL + '" width="100" height="50"></a><p></p>' +
    '<img src="' + PNG_URL + '" alt="old" width="40" height="20">')
  expect(await html(page, body, { rels }, { images: false })).toBe('<p>a \u00a0b</p>')
  // A picture in a heading follows it.
  expect(await html(page, p(r('Head') + picture('rId20'), styled('Heading1')), { rels })).toBe('<h1>Head</h1><img src="' + PNG_URL + '" width="100" height="50">')
})

test('footnotes and endnotes are numbered where they are named and listed at the end', async ({ page }) => {
  const note = (id, text) => '<w:footnote w:id="' + id + '">' + p('<w:r><w:footnoteRef/></w:r>' + r(' ' + text)) + '</w:footnote>'
  const body = p(r('first') + '<w:r><w:footnoteReference w:id="2"/></w:r>' + r(' second') + '<w:r><w:endnoteReference w:id="1"/></w:r>') + p(r('third') + '<w:r><w:footnoteReference w:id="3"/></w:r>')
  const out = await html(page, body, {
    footnotes: '<w:footnote w:type="separator" w:id="0">' + p('<w:r><w:separator/></w:r>') + '</w:footnote>' + note(2, 'a note') + note(3, 'another'),
    endnotes: '<w:endnote w:id="1">' + p('<w:r><w:endnoteRef/></w:r>' + r(' at the end', '<w:i/>')) + '</w:endnote>'
  })
  expect(out).toBe('<p>first<sup>1</sup> second<sup>2</sup></p><p>third<sup>3</sup></p><hr><ol><li><p>a note</p></li><li><p><em>at the end</em></p></li><li><p>another</p></li></ol>')
})

test('what a tracked change leaves, content controls, and the other wrappers', async ({ page }) => {
  const body = p(r('kept ') + '<w:ins w:id="1" w:author="a">' + r('added ') + '</w:ins>' + '<w:del w:id="2" w:author="a"><w:r><w:delText>gone </w:delText></w:r></w:del>' + '<w:moveFrom>' + r('moved away ') + '</w:moveFrom><w:moveTo>' + r('moved here ') + '</w:moveTo>' +
    '<w:sdt><w:sdtPr><w:alias w:val="x"/></w:sdtPr><w:sdtContent>' + r('controlled ') + '</w:sdtContent></w:sdt>' + '<w:smartTag w:element="place">' + r('tagged') + '</w:smartTag>') +
    '<w:sdt><w:sdtContent>' + p(r('a block in a control')) + '</w:sdtContent></w:sdt>' +
    p('<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:t>new way</w:t></mc:Choice><mc:Fallback><w:t>old way</w:t></mc:Fallback></mc:AlternateContent></w:r>') +
    p(r('math: ') + '<m:oMath><m:r><m:t>x</m:t></m:r><m:r><m:t>=1</m:t></m:r></m:oMath>')
  expect(await html(page, body)).toBe('<p>kept added moved here controlled tagged</p><p>a block in a control</p><p>old way</p><p>math: x=1</p>')
})

test('a text box follows the paragraph it hangs from', async ({ page }) => {
  const body = p(r('anchor') + '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><a:graphic><a:graphicData><wps:wsp><wps:txbx><w:txbxContent>' + p(r('in the box')) + '</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox><w:txbxContent>' + p(r('in the box')) + '</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>') + p(r('next'))
  expect(await html(page, body)).toBe('<p>anchor</p><p>in the box</p><p>next</p>')
})

test('spaces, tabs, breaks, hidden text and capitals', async ({ page }) => {
  const body = p(r('  two  spaces   three ')) + p(r('a') + '<w:r><w:tab/></w:r>' + r('b') + '<w:r><w:br/></w:r>' + r('c') + '<w:r><w:br w:type="page"/></w:r>' + r('d') + '<w:r><w:cr/></w:r>' + r('e')) +
    p(r('seen') + r(' hidden', '<w:vanish/>') + r(' loud', '<w:caps/>') + '<w:r><w:noBreakHyphen/></w:r><w:r><w:softHyphen/></w:r>' + '<w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r><w:r><w:sym w:font="Arial" w:char="00E9"/></w:r>') +
    p(r('&lt;b&gt;not markup&lt;/b&gt; &amp; "quotes"'))
  expect(await html(page, body)).toBe('<p>two \u00a0spaces \u00a0\u00a0three</p><p>a\tb<br>cd<br>e</p><p>seen LOUD\u2011✔\u00e9</p><p>&lt;b&gt;not markup&lt;/b&gt; &amp; "quotes"</p>')
})

test('empty paragraphs are kept between text and left off at the ends; a lone line is a rule; quotes', async ({ page }) => {
  const body = p('') + p('') + p(r('a')) + p('') + p('', '<w:pBdr><w:bottom w:val="single" w:sz="6"/></w:pBdr>') + p('', '<w:pBdr><w:top w:val="single"/><w:left w:val="single"/><w:bottom w:val="single"/><w:right w:val="single"/></w:pBdr>') +
    p(r('q1'), styled('Quote')) + p(r('q2'), styled('Quote')) + p(r('b')) + p('') + p(r(' '))
  expect(await html(page, body)).toBe('<p>a</p><p></p><hr><p></p><blockquote><p><span style="color: #404040"><em>q1</em></span></p><p><span style="color: #404040"><em>q2</em></span></p></blockquote><p>b</p>')
})

test('a document in the strict form of the format', async ({ page }) => {
  const strict = 'xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"'
  expect(await html(page, p(r('strict', '<w:b/>'), styled('Heading1')) + p(r('item'), item(2)), { namespace: strict, mainType: 'http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument' })).toBe('<h1>strict</h1><ol><li><p>item</p></li></ol>')
})

test('what is not a document is refused, and says so', async ({ page }) => {
  const failure = (b64) => page.evaluate(async (b64) => {
    const mod = await window.office.docx()
    try { mod.docxToHTML(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))); return 'read' } catch (e) { return (e instanceof mod.OfficeFileError ? 'refused: ' : 'threw: ') + e.message }
  }, b64)
  expect(await failure(Buffer.from('this is not a zip at all').toString('base64'))).toMatch(/^refused: /)
  expect(await failure(Buffer.from([]).toString('base64'))).toMatch(/^refused: /)
  const { xlsx, c, row } = await import('./helpers.js')
  expect(await failure(xlsx([{ name: 'S', data: row(1, c('A1', 1)) }]))).toMatch(/^refused: .*Word/)
  // A document type could define text that grows without end, or name a file.
  expect(await failure(docx(p(r('&lol;')), { doctype: '<!DOCTYPE w:document [<!ENTITY lol "lol"><!ENTITY big "&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;">]>' }))).toMatch(/^refused: /)
})

test('text that looks like markup, and addresses that would run, come out harmless', async ({ page }) => {
  const rels = [{ id: 'rId30', type: 'hyperlink', target: 'JaVaScRiPt:alert(1)', external: true }, { id: 'rId31', type: 'hyperlink', target: ' java\tscript:alert(1)', external: true }, { id: 'rId32', type: 'hyperlink', target: 'data:text/html,&lt;script&gt;alert(1)&lt;/script&gt;', external: true }, { id: 'rId33', type: 'image', target: 'javascript:alert(1)', external: true }, { id: 'rId34', type: 'hyperlink', target: 'https://example.com/&quot; onmouseover=&quot;alert(1)', external: true }]
  const body = p(r('&lt;script&gt;alert(1)&lt;/script&gt;&lt;img src=x onerror=alert(1)&gt;')) + p(['rId30', 'rId31', 'rId32'].map((id) => '<w:hyperlink r:id="' + id + '">' + r('link ') + '</w:hyperlink>').join('')) + p(picture('rId33', { kind: 'link', descr: '&quot;&gt;&lt;script&gt;alert(1)&lt;/script&gt;' })) +
    p('<w:hyperlink r:id="rId34">' + r('quoted') + '</w:hyperlink>') + p(r('font', '<w:rFonts w:ascii="x&apos;;} body{display:none} &lt;/style&gt;&lt;script&gt;alert(1)&lt;/script&gt;"/><w:color w:val="red;background:url(javascript:alert(1))"/>'))
  const out = await html(page, body, { rels }, { styles: ['color', 'highlight', 'align', 'fontSize', 'fontFamily'] })
  expect(out).toContain('&lt;script&gt;alert(1)&lt;/script&gt;&lt;img src=x onerror=alert(1)&gt;')
  expect(out).toContain('<a href="https://example.com/&quot;%20onmouseover=&quot;alert(1)">')
  expect(out).not.toMatch(/<script|<img|javascript:|data:text|display:none|url\(/i)
  // Put into a page, it is text and links and nothing that runs.
  const found = await page.evaluate((out) => {
    const el = document.createElement('div')
    el.innerHTML = out
    return { scripts: el.querySelectorAll('script, img, style, iframe').length, handlers: Array.from(el.querySelectorAll('*')).filter((e) => Array.from(e.attributes).some((a) => /^on/i.test(a.name))).length }
  }, out)
  expect(found).toEqual({ scripts: 0, handlers: 0 })
})

test('a table takes the look of its style: the first row, the bands, the fills', async ({ page }) => {
  const styles = STYLES + `<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid Table 4"/><w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr>
    <w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:shd w:val="clear" w:fill="4472C4"/></w:tcPr></w:tblStylePr>
    <w:tblStylePr w:type="firstCol"><w:rPr><w:b/></w:rPr></w:tblStylePr>
    <w:tblStylePr w:type="lastRow"><w:rPr><w:i/></w:rPr></w:tblStylePr>
    <w:tblStylePr w:type="band1Horz"><w:tcPr><w:shd w:val="clear" w:fill="D9E2F3"/></w:tcPr></w:tblStylePr></w:style>`
  const table = (look) => '<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/>' + look + '</w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="1500"/></w:tblGrid>' +
    tr(tc(p(r('H1'))) + tc(p(r('H2')))) + tr(tc(p(r('a'))) + tc(p(r('b', '<w:b w:val="0"/>')))) + tr(tc(p(r('c'))) + tc(p(r('d')), '<w:shd w:fill="FF0000"/>')) + tr(tc(p(r('e'))) + tc(p(r('f')))) + '</w:tbl>'
  const all = { styles: ['color', 'cellBackground', 'columnWidth'] }
  expect(await html(page, table('<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>'), { styles }, all)).toBe('<table><tbody>' +
    '<tr><td colwidth="200" style="background-color: #4472c4"><p><span style="color: #ffffff"><strong>H1</strong></span></p></td><td colwidth="100" style="background-color: #4472c4"><p><span style="color: #ffffff"><strong>H2</strong></span></p></td></tr>' +
    '<tr><td colwidth="200" style="background-color: #d9e2f3"><p><strong>a</strong></p></td><td colwidth="100" style="background-color: #d9e2f3"><p>b</p></td></tr>' +
    '<tr><td colwidth="200"><p><strong>c</strong></p></td><td colwidth="100" style="background-color: #ff0000"><p>d</p></td></tr>' +
    '<tr><td colwidth="200" style="background-color: #d9e2f3"><p><strong>e</strong></p></td><td colwidth="100" style="background-color: #d9e2f3"><p>f</p></td></tr></tbody></table>')
  // The table says which parts of the style it uses: here the last row and no bands.
  expect(await html(page, table('<w:tblLook w:firstRow="0" w:lastRow="1" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/>'), { styles })).toBe(
    '<table><tbody><tr><td><p>H1</p></td><td><p>H2</p></td></tr><tr><td><p>a</p></td><td><p>b</p></td></tr><tr><td><p>c</p></td><td><p>d</p></td></tr><tr><td><p><em>e</em></p></td><td><p><em>f</em></p></td></tr></tbody></table>')
})

test('every look is kept when asked: how far in, how far apart, which way, which bullet', async ({ page }) => {
  const body = p(r('in', '<w:color w:val="FF0000"/><w:sz w:val="28"/><w:rFonts w:ascii="Georgia"/>'), '<w:bidi/><w:spacing w:line="360" w:lineRule="auto"/><w:ind w:left="720"/><w:jc w:val="right"/>') +
    p(r('exact'), '<w:spacing w:line="300" w:lineRule="exact"/>') + p(r('disc'), item(1)) + p(r('circle'), item(1, 1)) + p(r('square'), item(1, 2))
  const numbering = NUMBERING.replace('w:val="•"', 'w:val="&#xF0B7;"').replace('w:val="§"', 'w:val="&#xF0A7;"')
  expect(await html(page, body, { numbering }, { styles: 'keep' })).toBe(
    '<p dir="rtl" style="text-align: right; margin-left: 48px; line-height: 1.5"><span style="color: #ff0000; font-size: 14pt; font-family: Georgia">in</span></p>' +
    '<p><span style="font-size: 11pt; font-family: Calibri">exact</span></p>' +
    '<ul style="list-style-type: disc"><li><p><span style="font-size: 11pt; font-family: Calibri">disc</span></p><ul style="list-style-type: circle"><li><p><span style="font-size: 11pt; font-family: Calibri">circle</span></p><ul style="list-style-type: square"><li><p><span style="font-size: 11pt; font-family: Calibri">square</span></p></li></ul></li></ul></li></ul>')
  expect(await html(page, body, { numbering }, { styles: 'clean' })).toBe('<p>in</p><p>exact</p><ul><li><p>disc</p><ul><li><p>circle</p><ul><li><p>square</p></li></ul></li></ul></li></ul>')
})

test('which element a style becomes can be said, and lines of code are a block', async ({ page }) => {
  const styles = STYLES + '<w:style w:type="paragraph" w:styleId="HTMLPreformatted"><w:name w:val="HTML Preformatted"/><w:basedOn w:val="Normal"/><w:rPr><w:rFonts w:ascii="Courier New"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Pull"><w:name w:val="Pull Quote"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Listing"><w:name w:val="Listing"/><w:basedOn w:val="Normal"/></w:style>'
  const body = p(r('if (a &lt; b) {'), styled('HTMLPreformatted')) + p(r('  return') + '<w:r><w:br/></w:r>' + r('}'), styled('HTMLPreformatted')) + p(r('said'), styled('Pull')) + p(r('listing'), styled('Listing')) + p(r('Big'), styled('Strong')) + p(r('One'), styled('Heading1'))
  expect(await html(page, body, { styles })).toBe('<pre><code>if (a &lt; b) {\n  return\n}</code></pre><p>said</p><p>listing</p><p><strong>Big</strong></p><h1>One</h1>')
  expect(await html(page, body, { styles }, { styleMap: { 'Pull Quote': 'blockquote', Listing: 'pre', 'strong para': 'h3', 'heading 1': 'p' } })).toBe('<pre><code>if (a &lt; b) {\n  return\n}</code></pre><blockquote><p>said</p></blockquote><pre><code>listing</code></pre><h3>Big</h3><p><span style="color: #2f5496"><strong>One</strong></span></p>')
})

test('tracked changes can be read as rejected', async ({ page }) => {
  const body = p(r('kept ') + '<w:ins w:id="1" w:author="a">' + r('added ') + '</w:ins>' + '<w:del w:id="2" w:author="a"><w:r><w:delText xml:space="preserve">removed </w:delText></w:r></w:del>' + r('end'))
  expect(await html(page, body)).toBe('<p>kept added end</p>')
  expect(await html(page, body, {}, { changes: 'reject' })).toBe('<p>kept removed end</p>')
})

test('text in a symbol font, and a link that leads nowhere keeps none of a link\'s look', async ({ page }) => {
  const body = p(r('area = ') + r('p', '<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>') + r('r') + '<w:r><w:sym w:font="Symbol" w:char="F0B3"/></w:r><w:r><w:sym w:font="Wingdings" w:char="F0E0"/></w:r>') +
    p('<w:hyperlink w:anchor="_Toc1">' + r('inside', '<w:rStyle w:val="Hyperlink"/>') + '</w:hyperlink>')
  expect(await html(page, body, {}, { styles: 'keep' })).toBe('<p><span style="font-size: 11pt; font-family: Calibri">area = </span><span style="font-size: 11pt">π</span><span style="font-size: 11pt; font-family: Calibri">r</span><span style="font-size: 11pt">≥→</span></p><p><span style="font-size: 11pt; font-family: Calibri">inside</span></p>')
})
