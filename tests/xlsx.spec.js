// What the reader makes of an .xlsx file. The files are built here from the
// XML a workbook has inside.
import { test, expect } from '@playwright/test'
import { open, xlsx, xlsxHTML, c, row, docx, p, r, expectSafe } from './helpers.js'

test.beforeEach(async ({ page }) => { await open(page) })
const td = (text, attrs = '', align = '') => '<td' + attrs + '><p' + (align ? ' style="text-align: ' + align + '"' : '') + '>' + text + '</p></td>'
const table = (...rows) => '<table><tbody>' + rows.map((cells) => '<tr>' + cells.join('') + '</tr>').join('') + '</tbody></table>'

test('text, numbers, booleans, errors and formulas, each shown as Excel shows it', async ({ page }) => {
  const data = row(1, c('A1', 0, 's') + c('B1', 'inline', 'inlineStr') + c('C1', 'from a formula', 'str') + c('D1', 1, 'b') + c('E1', '#DIV/0!', 'e')) +
    row(2, c('A2', 42) + c('B2', 1234.5, '', 2) + c('C2', 1234567, '', 3) + c('D2', 0.256, '', 5) + '<c r="E2"><f>A2*2</f><v>84</v></c>') +
    row(3, c('A3', '0.30000000000000004') + c('B3', -5, '', 14) + c('C3', 5, '', 14) + c('D3', 1, 's', 15) + c('E3', 7, '', 15))
  expect(await xlsxHTML(page, xlsx([{ name: 'Sheet1', data }], { strings: ['Name &amp; &lt;tag&gt;', 'text'] }))).toBe(table(
    [td('Name &amp; &lt;tag&gt;'), td('inline'), td('from a formula'), td('TRUE', '', 'center'), td('#DIV/0!', '', 'center')],
    [td('42', '', 'right'), td('1234.50', '', 'right'), td('1,234,567', '', 'right'), td('26%', '', 'right'), td('84', '', 'right')],
    [td('0.3', '', 'right'), td('($5.00)', '', 'right'), td('$5.00', '', 'right'), td('text'), td('7', '', 'right')]))
})

test('dates and times, in the 1900 and the 1904 way of counting', async ({ page }) => {
  const data = row(1, c('A1', 45292, '', 4) + c('B1', 45292.75, '', 9) + c('C1', 1.5, '', 11) + c('D1', '2024-03-05T00:00:00', 'd', 4) + c('E1', 60, '', 9))
  expect(await xlsxHTML(page, xlsx([{ name: 'S', data }]))).toBe(table([td('1/1/2024', '', 'right'), td('2024-01-01', '', 'right'), td('36:00', '', 'right'), td('3/5/2024', '', 'right'), td('1900-02-29', '', 'right')]))
  expect(await xlsxHTML(page, xlsx([{ name: 'S', data: row(1, c('A1', 43830, '', 4)) }], { date1904: true }))).toBe(table([td('1/1/2024', '', 'right')]))
})

// (The last cell has the theme's first accent colour, 40% lighter: the blue
// Excel's palette shows as #8EAADB.)
test('the look of cells: bold, italic, colour, fill, alignment, and text in several styles', async ({ page }) => {
  const rich = '<r><t xml:space="preserve">plain </t></r><r><rPr><b/><color rgb="FF0000FF"/></rPr><t>blue bold</t></r><r><rPr><i/><vertAlign val="superscript"/></rPr><t>up</t></r>'
  const data = row(1, c('A1', 0, 's', 1) + c('B1', 0, 's', 8) + c('C1', 0, 's', 6) + c('D1', 0, 's', 7) + c('E1', 1, 's', 1) + c('F1', 0, 's', 13) + c('G1', 5, '', 12) + c('H1', 0, 's', 10))
  const sheet = xlsx([{ name: 'S', data }], { strings: ['x', rich] })
  expect(await xlsxHTML(page, sheet)).toBe(table([
    td('<strong>x</strong>'), td('<span style="color: #ff0000"><em>x</em></span>'), td('x'), td('x', '', 'center'),
    td('<strong>plain </strong><span style="color: #0000ff"><strong>blue bold</strong></span><em><sup>up</sup></em>'), td('<u><s>x</s></u>'), td('5', '', 'right'), td('<span style="color: #8eaadb">x</span>')]))
  expect(await xlsxHTML(page, xlsx([{ name: 'S', data: row(1, c('A1', 0, 's', 6) + c('B1', null, '', 6) + c('C1', 0, 's')) }], { strings: ['x'] }), { styles: ['cellBackground'] })).toBe(
    table([td('x', ' style="background-color: #ffff00"'), td('', ' style="background-color: #ffff00"'), td('x')]))
})

test('a colour of the workbook\'s theme', async ({ page }) => {
  const theme = '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="x"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="112233"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2><a:accent1><a:srgbClr val="FF8800"/></a:accent1><a:accent2><a:srgbClr val="00AA00"/></a:accent2></a:clrScheme></a:themeElements></a:theme>'
  const styles = '<fonts count="4"><font/><font><color theme="4"/></font><font><color theme="3"/></font><font><color theme="4" tint="-0.5"/></font></fonts><fills count="1"><fill/></fills><cellXfs count="4"><xf fontId="0"/><xf fontId="1"/><xf fontId="2"/><xf fontId="3"/></cellXfs>'
  const data = row(1, c('A1', 0, 's', 1) + c('B1', 0, 's', 2) + c('C1', 0, 's', 3))
  expect(await xlsxHTML(page, xlsx([{ name: 'S', data }], { strings: ['x'], theme, styles }))).toBe(table([td('<span style="color: #ff8800">x</span>'), td('<span style="color: #112233">x</span>'), td('<span style="color: #7f4400">x</span>')]))
})

test('merged cells, line breaks in a cell, and links', async ({ page }) => {
  const data = row(1, c('A1', 0, 's') + c('C1', 1, 's')) + row(2, c('A2', 2, 's') + c('B2', 3, 's') + c('C2', 4, 's')) + row(3, c('A3', 5, 's') + c('C3', 6, 's'))
  const extra = '<mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="C2:C3"/></mergeCells><hyperlinks><hyperlink ref="A2" r:id="rId1"/><hyperlink ref="B2" r:id="rId2"/><hyperlink ref="A3" location="Sheet2!A1"/></hyperlinks>'
  const rels = [{ id: 'rId1', type: 'hyperlink', target: 'https://example.com/', external: true }, { id: 'rId2', type: 'hyperlink', target: 'javascript:alert(1)', external: true }]
  const out = await xlsxHTML(page, xlsx([{ name: 'S', data, extra, rels }], { strings: ['wide', 'c1', 'link', 'bad', 'tall', 'two\nlines', 'hidden under the merge'] }))
  expect(out).toBe(table(
    [td('wide', ' colspan="2"'), td('c1')],
    [td('<a href="https://example.com/">link</a>'), td('bad'), td('tall', ' rowspan="2"')],
    [td('two<br>lines'), td('')]))
  expectSafe(out)
})

test('only what holds something is pasted: the rows and columns around it are left off, the empty ones inside kept', async ({ page }) => {
  const data = row(3, c('C3', 1) + c('E3', 2)) + row(5, c('D5', 3)) + row(9, c('H9', null, '', 6))
  expect(await xlsxHTML(page, xlsx([{ name: 'S', data }]))).toBe(table(
    [td('1', '', 'right'), td(''), td('2', '', 'right')],
    [td(''), td(''), td('')],
    [td(''), td('3', '', 'right'), td('')]))
  // Cells without a name are counted from the one before.
  expect(await xlsxHTML(page, xlsx([{ name: 'S', data: '<row><c><v>1</v></c><c><v>2</v></c></row><row><c><v>3</v></c></row>' }]))).toBe(table([td('1', '', 'right'), td('2', '', 'right')], [td('3', '', 'right'), td('')]))
})

test('hidden rows, columns and sheets are left out, as on the screen', async ({ page }) => {
  const data = row(1, c('A1', 1) + c('B1', 2) + c('C1', 3)) + row(2, c('A2', 4) + c('B2', 5) + c('C2', 6), 'hidden="1"') + row(3, c('A3', 7) + c('B3', 8) + c('C3', 9))
  const sheets = [{ name: 'Shown', data, before: '<cols><col min="2" max="2" hidden="1"/></cols>' }, { name: 'Hidden', data: row(1, c('A1', 99)), state: 'hidden' }, { name: 'Very', data: row(1, c('A1', 98)), state: 'veryHidden' }]
  expect(await xlsxHTML(page, xlsx(sheets))).toBe(table([td('1', '', 'right'), td('3', '', 'right')], [td('7', '', 'right'), td('9', '', 'right')]))
})

test('several sheets go under their names; one can be chosen', async ({ page }) => {
  const sheets = [{ name: 'First', data: row(1, c('A1', 1)) }, { name: 'Empty', data: '' }, { name: 'Chart', data: row(1, c('A1', 5)), chart: true }, { name: 'Third &amp; last', data: row(1, c('A1', 3)) }]
  const one = (n) => table([td(String(n), '', 'right')])
  expect(await xlsxHTML(page, xlsx(sheets))).toBe('<h2>First</h2>' + one(1) + '<h2>Third &amp; last</h2>' + one(3))
  expect(await xlsxHTML(page, xlsx(sheets), { sheets: 'first' })).toBe(one(1))
  expect(await xlsxHTML(page, xlsx(sheets, { active: 3 }), { sheets: 'active' })).toBe(one(3))
  expect(await xlsxHTML(page, xlsx([{ name: 'Empty', data: '' }]))).toBe('')
})

test('a sheet larger than can be pasted is cut, and says so', async ({ page }) => {
  let data = ''
  for (let i = 1; i <= 50; i++) data += row(i, c('A' + i, i) + c('B' + i, i * 2) + c('C' + i, i * 3))
  const out = await xlsxHTML(page, xlsx([{ name: 'S', data }]), { maxCells: 30, withWarnings: true })
  expect(out.html.match(/<tr>/g).length).toBe(10)
  expect(out.warnings).toEqual(['The sheet has more rows than can be pasted; the first ones were kept.'])
  const whole = await xlsxHTML(page, xlsx([{ name: 'S', data }]), { withWarnings: true })
  expect(whole.html.match(/<tr>/g).length).toBe(50)
  expect(whole.warnings).toEqual([])
})

test('a small file that is a great deal of text is cut, not pasted whole', async ({ page }) => {
  // One string of a million characters, named by every cell.
  let data = ''
  for (let i = 1; i <= 400; i++) data += row(i, c('A' + i, 0, 's') + c('B' + i, 0, 's') + c('C' + i, 0, 's') + c('D' + i, 0, 's') + c('E' + i, 0, 's'))
  const file = xlsx([{ name: 'S', data }], { strings: ['x'.repeat(1000000)] })
  expect(Buffer.from(file, 'base64').length).toBeLessThan(40000)
  const started = Date.now()
  const out = await xlsxHTML(page, file, { withWarnings: true })
  expect(Date.now() - started).toBeLessThan(5000)
  // A cell holds what Excel lets it hold, and the whole is bounded.
  expect(out.html.length).toBeLessThan(6000000)
  expect(out.html.length).toBeGreaterThan(32767)
  expect(out.warnings.length).toBe(1)
})

test('what is not a workbook is refused', async ({ page }) => {
  const failure = (b64) => page.evaluate(async (b64) => {
    const mod = await window.office.xlsx()
    try { mod.xlsxToHTML(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))); return 'read' } catch (e) { return (e instanceof mod.OfficeFileError ? 'refused: ' : 'threw: ') + e.message }
  }, b64)
  expect(await failure(Buffer.from('PK not really').toString('base64'))).toMatch(/^refused: /)
  expect(await failure(docx(p(r('a document'))))).toMatch(/^refused: .*Excel/)
})

test('text that looks like markup stays text', async ({ page }) => {
  const out = await xlsxHTML(page, xlsx([{ name: '&lt;img src=x onerror=alert(1)&gt;', data: row(1, c('A1', 0, 's') + c('B1', '&lt;b&gt;x&lt;/b&gt;', 'str')) }, { name: 'Two', data: row(1, c('A1', 1)) }], { strings: ['&lt;script&gt;alert(1)&lt;/script&gt;'] }))
  expect(out).toContain('<h2>&lt;img src=x onerror=alert(1)&gt;</h2>')
  expect(out).toContain('&lt;script&gt;alert(1)&lt;/script&gt;')
  expect(out).not.toMatch(/<script|<img|<b>/)
})

test('the widths of the columns, and numbers and dates in the reader\'s language', async ({ page }) => {
  const data = row(1, c('A1', 1234.5, '', 2) + c('B1', 45292, '', 4) + c('C1', 0.5))
  const before = '<cols><col min="1" max="1" width="20" customWidth="1"/><col min="3" max="3" width="5.5" customWidth="1"/></cols>'
  expect(await xlsxHTML(page, xlsx([{ name: 'S', data, before }]), { styles: ['columnWidth'] })).toBe(table([td('1234.50', ' colwidth="145"'), td('1/1/2024', ' colwidth="64"'), td('0.5', ' colwidth="44"')]))
  expect(await xlsxHTML(page, xlsx([{ name: 'S', data }]), { styles: ['columnWidth'] })).toBe(table([td('1234.50'), td('1/1/2024'), td('0.5')]))
  expect(await xlsxHTML(page, xlsx([{ name: 'S', data }]), { locale: 'de-DE', styles: [] })).toBe(table([td('1234,50'), td('1.1.2024'), td('0,5')]))
})
