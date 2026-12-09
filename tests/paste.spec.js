// The extension in a Tiptap editor: pasting what Word and Excel put on the
// clipboard, and pasting and dropping .docx and .xlsx files.
import { test, expect } from '@playwright/test'
import { open, paste, drop, editorHTML, settled, word, li, excel, docx, xlsx, p, r, styled, item, tc, tr, tbl, c, row, picture, PNG, PNG_URL } from './helpers.js'

const P = (inner) => '<p class=MsoNormal>' + inner + '<o:p></o:p></p>'
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
const json = (page) => page.evaluate(() => window.editor.getJSON())
// The kinds of the nodes of the document, nested: ['paragraph', ['bulletList', [...]]].
const shape = (page) => page.evaluate(() => {
  const walk = (node) => node.content && node.type !== 'paragraph' && node.type !== 'heading' ? [node.type, node.content.map(walk)] : node.type
  return window.editor.getJSON().content.map(walk)
})
const setContent = (page, html, caret) => page.evaluate(({ html, caret }) => {
  window.editor.commands.setContent(html)
  if (caret != null) window.editor.commands.setTextSelection(caret)
}, { html, caret })

test('content copied in Word goes in clean', async ({ page }) => {
  await open(page)
  await paste(page, {
    'text/plain': 'ignored',
    'text/html': word('<h1>Title<o:p></o:p></h1>' + P("some <b>bold</b>, <i>italic</i> and <span style='color:red'>red</span> text, <span style='background:yellow;mso-highlight:yellow'>marked</span>, <a href=\"https://example.com/\">a link</a>") +
      li('l0', 1, '·', 'first') + li('l0', 1, '·', 'second') + li('l1', 2, 'a)', 'nested') + "<p class=MsoNormal align=center style='text-align:center'>centred<o:p></o:p></p>")
  })
  const html = await editorHTML(page)
  expect(html).toBe(
    '<h1>Title</h1><p>some <strong>bold</strong>, <em>italic</em> and <span style="color: rgb(255, 0, 0);">red</span> text, <mark data-color="#ffff00" style="background-color: rgb(255, 255, 0); color: inherit;">marked</mark>, <a target="_blank" rel="noopener noreferrer nofollow" href="https://example.com/">a link</a></p>' +
    '<ul><li><p>first</p></li><li><p>second</p><ol type="a"><li><p>nested</p></li></ol></li></ul><p style="text-align: center;">centred</p>')
  expect(html).not.toMatch(/mso|Mso|o:p|class=/)
  expect(page.errors).toEqual([])
})

test('a few words from Word go into the line the caret is in', async ({ page }) => {
  await open(page)
  await setContent(page, '<p>before after</p>', 8)
  await paste(page, { 'text/html': word(P('<b>bold</b> words ')) })
  expect(await editorHTML(page)).toBe('<p>before <strong>bold</strong> wordsafter</p>')
})

test('a table from Word, with its merged cells', async ({ page }) => {
  await open(page)
  const cell = (inner, attrs = '') => '<td ' + attrs + " style='border:solid windowtext 1.0pt'>" + P(inner) + '</td>'
  await paste(page, { 'text/html': word('<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0><thead><tr>' + cell('H1') + cell('H2') + cell('H3') + '</tr></thead><tr>' + cell('wide', 'colspan=2') + cell('tall', 'rowspan=2') + '</tr><tr>' + cell('a') + cell('b') + '</tr></table>') })
  const doc = await json(page)
  const table = doc.content.find((n) => n.type === 'table')
  expect(table.content.map((row) => row.content.map((cell) => [cell.type, cell.attrs.colspan, cell.attrs.rowspan, cell.content[0].content[0].text]))).toEqual([
    [['tableHeader', 1, 1, 'H1'], ['tableHeader', 1, 1, 'H2'], ['tableHeader', 1, 1, 'H3']],
    [['tableCell', 2, 1, 'wide'], ['tableCell', 1, 2, 'tall']],
    [['tableCell', 1, 1, 'a'], ['tableCell', 1, 1, 'b']]])
})

test('pictures copied in Word come from the RTF beside the HTML', async ({ page }) => {
  await open(page)
  const rtf = '{\\rtf1 {\\*\\shppict{\\pict\\picwgoal150\\pichgoal150\\pngblip ' + PNG.toString('hex') + '}}{\\nonshppict{\\pict\\wmetafile8 0100}}}'
  await paste(page, { 'text/html': word(P('see <img width=10 height=10 src="file:///C:/Users/x/AppData/Local/Temp/msohtmlclip1/01/clip_image001.png" alt="dot"> here')), 'text/rtf': rtf })
  const html = await editorHTML(page)
  expect(html).toContain('<img src="' + PNG_URL + '" alt="dot"')
  expect(html).not.toContain('file:')
  // The RTF of one paste is not used for the next.
  await setContent(page, '<p></p>')
  await paste(page, { 'text/html': word(P('again <img width=10 height=10 src="file:///C:/x/clip_image001.png"> none')) })
  expect(await editorHTML(page)).toBe('<p>again none</p>')
})

test('cells copied in Excel become a table, though a picture of them is on the clipboard too', async ({ page }) => {
  await open(page)
  await paste(page, { 'text/plain': 'Name\tCount\nA\t1\n', 'text/html': excel('<tr><td class=xl65>Name</td><td class=xl65>Count</td></tr><tr><td>A</td><td align=right x:num>1</td></tr>') }, [{ name: 'image.png', type: 'image/png', b64: PNG.toString('base64') }])
  // (The empty paragraph the editor started with stays after the table, as
  // it does for any table pasted into an empty document.)
  expect(await shape(page)).toEqual([['table', [['tableRow', [['tableCell', ['paragraph']], ['tableCell', ['paragraph']]]], ['tableRow', [['tableCell', ['paragraph']], ['tableCell', ['paragraph']]]]]], 'paragraph'])
  const html = await editorHTML(page)
  expect(html).toContain('<p><strong>Name</strong></p>')
  expect(html).toContain('<p style="text-align: right;">1</p>')
  expect(html).not.toContain('<img')
})

test('one cell from Excel is text in the line', async ({ page }) => {
  await open(page)
  await setContent(page, '<p>total: .</p>', 8)
  await paste(page, { 'text/html': excel('<tr><td class=xl69 align=right>1,234.50</td></tr>') })
  expect(await editorHTML(page)).toBe('<p>total: 1,234.50.</p>')
})

test('what is not from Office is left to the editor', async ({ page }) => {
  await open(page)
  await paste(page, { 'text/html': '<meta charset="utf-8"><p style="color: rgb(0, 0, 255)">from <b>a web page</b></p><ul><li>item</li></ul>' })
  expect(await editorHTML(page)).toBe('<p>from <strong>a web page</strong></p><ul><li><p>item</p></li></ul><p></p>')
  await setContent(page, '<p></p>')
  await paste(page, { 'text/plain': 'just text' })
  expect(await editorHTML(page)).toBe('<p>just text</p>')
})

test('a .docx file that is pasted goes in as its content', async ({ page }) => {
  await open(page)
  const file = docx(p(r('Report'), styled('Heading1')) + p(r('Some ') + r('bold', '<w:b/>') + r(' text.')) + p(r('one'), item(2)) + p(r('two'), item(2)) + tbl(tr(tc(p(r('a'))) + tc(p(r('b'))))) + p(picture('rIdP')), { rels: [{ id: 'rIdP', type: 'image', target: 'media/image1.png' }] })
  await setContent(page, '<p>before</p><p></p><p>after</p>', 9)
  await paste(page, { 'text/plain': 'report.docx' }, [{ name: 'report.docx', type: DOCX, b64: file }])
  await settled(page)
  expect(await shape(page)).toEqual(['paragraph', 'heading', 'paragraph', ['orderedList', [['listItem', ['paragraph']], ['listItem', ['paragraph']]]], ['table', [['tableRow', [['tableCell', ['paragraph']], ['tableCell', ['paragraph']]]]]], 'image', 'paragraph'])
  const html = await editorHTML(page)
  expect(html).toContain('<p>before</p><h1>Report</h1><p>Some <strong>bold</strong> text.</p><ol><li><p>one</p></li><li><p>two</p></li></ol>')
  expect(html).toContain('<img src="' + PNG_URL + '"')
  expect(html.endsWith('<p>after</p>')).toBe(true)
  // One step back takes all of it out.
  await page.evaluate(() => window.editor.commands.undo())
  expect(await editorHTML(page)).toBe('<p>before</p><p></p><p>after</p>')
  expect(page.errors).toEqual([])
})

test('an .xlsx file that is pasted goes in as a table, by its name when the browser gives it no type', async ({ page }) => {
  await open(page)
  const file = xlsx([{ name: 'Sheet1', data: row(1, c('A1', 0, 's', 1) + c('B1', 1, 's', 1)) + row(2, c('A2', 2, 's') + c('B2', 1234.5, '', 2)) }], { strings: ['Item', 'Price', 'Tea'] })
  await paste(page, {}, [{ name: 'Prices.XLSX', type: '', b64: file }])
  await settled(page)
  const html = await editorHTML(page)
  expect(html).toContain('<p><strong>Item</strong></p>')
  expect(html).toContain('<p style="text-align: right;">1234.50</p>')
  expect((html.match(/<tr>/g) || []).length).toBe(2)
})

test('files that are dropped go in where they are dropped', async ({ page }) => {
  await open(page)
  await setContent(page, '<p>first</p><p>second</p>', 1)
  await drop(page, [{ name: 'a.docx', type: DOCX, b64: docx(p(r('dropped one'))) }, { name: 'b.docx', type: DOCX, b64: docx(p(r('dropped two'))) }])
  await settled(page)
  const html = await editorHTML(page)
  expect(html).toContain('dropped one')
  expect(html).toContain('dropped two')
  expect(html.indexOf('first')).toBeLessThan(html.indexOf('dropped one'))
  expect(html.indexOf('dropped one')).toBeLessThan(html.indexOf('dropped two'))
})

test('the document can change while a file is read: the content goes where the caret was', async ({ page }) => {
  await open(page)
  await setContent(page, '<p>one</p><p>two</p>', 4)
  const b64 = docx(p(r('SLOW'), styled('Heading1')))
  await page.evaluate((b64) => {
    const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))
    const slow = { name: 'slow.docx', size: bytes.length, type: '', arrayBuffer: () => new Promise((resolve) => setTimeout(() => resolve(bytes.buffer), 400)) }
    window.editor.storage.officePaste.insert([slow], { from: 4, to: 4 })
  }, b64)
  // Typed in front of that place and after it, before the file is in.
  await page.evaluate(() => {
    window.editor.commands.insertContentAt(1, 'zero ')
    window.editor.commands.insertContentAt(window.editor.state.doc.content.size - 1, ' three')
  })
  expect(await page.evaluate(() => window.editor.storage.officePaste.pending)).toBe(1)
  await settled(page)
  expect(await editorHTML(page)).toBe('<p>zero one</p><h1>SLOW</h1><p>two three</p>')
})

test('a file that can not be read puts nothing in and says so', async ({ page }) => {
  await open(page)
  await setContent(page, '<p>kept</p>', 5)
  await paste(page, {}, [{ name: 'broken.docx', type: DOCX, b64: Buffer.from('not a zip').toString('base64') }, { name: 'fine.docx', type: DOCX, b64: docx(p(r('fine'))) }])
  await settled(page)
  expect(await editorHTML(page)).toBe('<p>kept</p><p>fine</p>')
  expect(await page.evaluate(() => window.errors)).toEqual(['The file is not a Word or Excel file that can be read'])
  // A workbook under a document's name.
  await paste(page, {}, [{ name: 'really-a-sheet.docx', type: DOCX, b64: xlsx([{ name: 'S', data: row(1, c('A1', 1)) }]) }])
  await settled(page)
  expect(await page.evaluate(() => window.errors.length)).toBe(2)
  expect(await editorHTML(page)).toBe('<p>kept</p><p>fine</p>')
  expect(page.errors).toEqual([])
})

test('other files are not taken', async ({ page }) => {
  await open(page)
  const handled = await page.evaluate((b64) => {
    const file = new File([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], 'picture.png', { type: 'image/png' })
    const event = new Event('paste', { bubbles: true, cancelable: true })
    Object.defineProperty(event, 'clipboardData', { value: { types: ['Files'], getData: () => '', files: [file], items: [] } })
    window.editor.view.dom.dispatchEvent(event)
    return { pending: window.editor.storage.officePaste.pending, kind: window.editor.storage.officePaste.insert.length }
  }, PNG.toString('base64'))
  expect(handled.pending).toBe(0)
  expect(await editorHTML(page)).toBe('<p></p>')
})

test('the command puts a file in', async ({ page }) => {
  await open(page)
  await setContent(page, '<p>here:</p>', 6)
  const ran = await page.evaluate((b64) => {
    const file = new File([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], 'x.docx')
    const other = new File(['x'], 'x.txt', { type: 'text/plain' })
    return [window.editor.commands.insertOfficeFile(file), window.editor.commands.insertOfficeFile(other)]
  }, docx(p(r('by command'))))
  expect(ran).toEqual([true, false])
  await settled(page)
  // A file is a document: its paragraphs go in as paragraphs.
  expect(await editorHTML(page)).toBe('<p>here:</p><p>by command</p>')
})

test('an editor without tables, pictures or colours takes what it can hold', async ({ page }) => {
  await open(page, 'plain')
  await paste(page, { 'text/html': word('<h2>Head<o:p></o:p></h2>' + P("<span style='color:red'>red</span> <b>bold</b> <img src=\"https://example.com/a.png\">") + li('l0', 1, '·', 'item') + '<table class=MsoTableGrid border=1><tr><td>' + P('cell one') + '</td><td>' + P('cell two') + '</td></tr></table>') })
  expect(await editorHTML(page)).toBe('<h2>Head</h2><p>red <strong>bold</strong></p><ul><li><p>item</p></li></ul><p>cell one</p><p>cell two</p>')
  await setContent(page, '<p></p>')
  await paste(page, {}, [{ name: 's.xlsx', type: XLSX, b64: xlsx([{ name: 'S', data: row(1, c('A1', 1) + c('B1', 2)) }]) }])
  await settled(page)
  expect(await editorHTML(page)).toBe('<p>1</p><p>2</p>')
  expect(page.errors).toEqual([])
})

test('the options: which looks are kept, no pictures, one sheet', async ({ page }) => {
  await open(page, 'styles=fontSize,fontFamily&noimages&sheets=first')
  await paste(page, { 'text/html': word(P("<span style='color:red;font-size:20.0pt;font-family:\"Georgia\",serif'>big</span> <img src=\"https://example.com/a.png\">")) })
  expect(await editorHTML(page)).toBe('<p><span style="font-family: Georgia; font-size: 20pt;">big</span></p>')
  await setContent(page, '<p></p>')
  await paste(page, {}, [{ name: 's.xlsx', type: XLSX, b64: xlsx([{ name: 'One', data: row(1, c('A1', 1)) }, { name: 'Two', data: row(1, c('A1', 2)) }]) }])
  await settled(page)
  const html = await editorHTML(page)
  expect(html).toContain('>1</span></p>')
  expect(html).not.toMatch(/<h2>|>2</)
})

const RTF = '{\\rtf1 {\\*\\shppict{\\pict\\picwgoal150\\pichgoal150\\pngblip ' + PNG.toString('hex') + '}}}'
const withPicture = word(P('see <img width=10 height=10 src="file:///C:/x/clip_image001.png"> here'))
const styledWord = word(P("<span style='color:red;font-size:20.0pt'>big red</span> and <b>bold</b>"))

test('the application can be asked how a paste is to go in', async ({ page }) => {
  await open(page, 'choose=keep')
  await paste(page, { 'text/html': styledWord, 'text/plain': 'big red and bold' })
  // (Every look: the font and size Word's style gives the paragraph too.)
  expect(await editorHTML(page)).toBe('<p><span style="color: rgb(255, 0, 0); font-family: Calibri; font-size: 20pt;">big red</span><span style="font-family: Calibri; font-size: 11pt;"> and <strong>bold</strong></span></p>')
  expect(await page.evaluate(() => window.asked)).toEqual(['word'])

  await open(page, 'choose=clean')
  await paste(page, { 'text/html': styledWord, 'text/plain': 'big red and bold' })
  expect(await editorHTML(page)).toBe('<p>big red and <strong>bold</strong></p>')

  await open(page, 'choose=text')
  await paste(page, { 'text/html': styledWord, 'text/plain': 'big red and bold' })
  expect(await editorHTML(page)).toBe('<p>big red and bold</p>')

  await open(page, 'choose=none')
  await paste(page, { 'text/html': styledWord, 'text/plain': 'big red and bold' })
  expect(await editorHTML(page)).toBe('<p></p>')
  // What is not from a program this reads is not asked about.
  await paste(page, { 'text/html': '<p>from the web</p>' })
  expect(await editorHTML(page)).toBe('<p>from the web</p>')
  expect(await page.evaluate(() => window.asked)).toEqual(['word'])
})

test('the answer can come later: the paste goes where the caret was', async ({ page }) => {
  await open(page, 'choose=later-clean')
  await setContent(page, '<p>one</p><p>two</p>', 4)
  await paste(page, { 'text/html': styledWord, 'text/plain': 'x' }, [{ name: 'image.png', type: 'image/png', b64: PNG.toString('base64') }])
  await page.evaluate(() => window.editor.commands.insertContentAt(1, 'zero '))
  expect(await editorHTML(page)).toBe('<p>zero one</p><p>two</p>')
  await settled(page)
  await expect.poll(() => editorHTML(page)).toBe('<p>zero onebig red and <strong>bold</strong></p><p>two</p>')
})

test('files are asked about too', async ({ page }) => {
  await open(page, 'choose=text')
  await paste(page, {}, [{ name: 'a.docx', type: DOCX, b64: docx(p(r('Title'), styled('Heading1')) + p(r('bold', '<w:b/>') + r(' text'))) }])
  await settled(page)
  expect(await editorHTML(page)).toBe('<p>Title</p><p>bold text</p>')
  expect(await page.evaluate(() => window.asked)).toEqual(['docx'])
  await open(page, 'choose=none')
  await paste(page, {}, [{ name: 'a.docx', type: DOCX, b64: docx(p(r('never'))) }])
  await settled(page)
  expect(await editorHTML(page)).toBe('<p></p>')
})

test('pictures can be handed to the application to keep, and get the address it gives them', async ({ page }) => {
  await open(page, 'upload')
  await paste(page, { 'text/html': withPicture, 'text/rtf': RTF })
  // The picture is there at once, and has its new address a moment later.
  expect(await editorHTML(page)).toContain('<img src="' + PNG_URL + '"')
  await settled(page)
  const html = await editorHTML(page)
  expect(html).toContain('<img src="https://uploads.example/1.png"')
  expect(html).not.toContain('data:')
  expect(await page.evaluate(() => window.uploads)).toEqual([{ size: PNG.length, type: 'image/png', source: 'word' }])

  // From a file as well.
  await setContent(page, '<p></p>')
  await paste(page, {}, [{ name: 'a.docx', type: DOCX, b64: docx(p(picture('rIdP')) + p(picture('rIdP')), { rels: [{ id: 'rIdP', type: 'image', target: 'media/image1.png' }] }) }])
  await settled(page)
  expect((await editorHTML(page)).match(/<img src="https:\/\/uploads\.example\/2\.png"/g).length).toBe(2)
  expect(await page.evaluate(() => window.uploads.length)).toBe(2)

  // One that can not be kept stays as it came, and the application is told.
  await open(page, 'upload=fail')
  await paste(page, { 'text/html': withPicture, 'text/rtf': RTF })
  await settled(page)
  expect(await editorHTML(page)).toContain('<img src="' + PNG_URL + '"')
  expect(await page.evaluate(() => window.errors)).toEqual(['The upload failed'])
})

test('pictures Safari hands over as addresses of its own are fetched while they last', async ({ page }) => {
  await open(page)
  const url = await page.evaluate((b64) => URL.createObjectURL(new Blob([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], { type: 'image/png' })), PNG.toString('base64'))
  expect(url).toMatch(/^blob:http/)
  await paste(page, { 'text/html': word(P('see <img width=48 height=48 src="' + url + '" v:shapes="P1"> here')) })
  await settled(page)
  await expect.poll(() => editorHTML(page)).toContain('<img src="' + PNG_URL + '"')
  // One that is gone leaves no broken picture.
  await setContent(page, '<p></p>')
  const gone = await page.evaluate(() => { const u = URL.createObjectURL(new Blob(['x'], { type: 'image/png' })); URL.revokeObjectURL(u); return u })
  await paste(page, { 'text/html': word(P('none <img width=48 height=48 src="' + gone + '"> left')) })
  await settled(page)
  await expect.poll(() => editorHTML(page)).not.toContain('<img')
  expect(await editorHTML(page)).toContain('none')
})

test('only the programs that are asked for are read', async ({ page }) => {
  await open(page, 'sources=word')
  // Excel's cells go to the editor as Excel wrote them: with the colspan it
  // gives a cell whose text runs over its neighbours and does not mean.
  const cells = excel("<tr><td colspan=2 style='mso-ignore:colspan'>long text</td><td>x</td></tr>")
  await paste(page, { 'text/html': cells })
  expect(await editorHTML(page)).toContain('colspan="2"')
  await open(page)
  await paste(page, { 'text/html': cells })
  expect(await editorHTML(page)).not.toContain('colspan="2"')
  await open(page, 'sources=word')
  await setContent(page, '<p></p>')
  await paste(page, { 'text/html': word(li('l0', 1, '·', 'item')) })
  expect(await editorHTML(page)).toContain('<ul><li><p>item</p></li></ul>')
})

test('content dragged in from Word', async ({ page }) => {
  await open(page)
  await setContent(page, '<p>first</p><p>second</p>', 1)
  await drop(page, [], '.tiptap p', { 'text/html': withPicture, 'text/rtf': RTF, 'text/plain': 'see here' })
  const html = await editorHTML(page)
  expect(html).toContain('see')
  expect(html).toContain('<img src="' + PNG_URL + '"')
  expect(html).not.toMatch(/mso|file:/)
})

test('content from Google Docs, with a list of things to tick off', async ({ page }) => {
  await open(page)
  const span = (text, css = '') => `<span style="font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:400;font-style:normal;text-decoration:none;vertical-align:baseline;white-space:pre-wrap;${css}">${text}</span>`
  const html = '<meta charset="utf-8"><b style="font-weight:normal;" id="docs-internal-guid-1234"><p dir="ltr" style="line-height:1.38;">' + span('not bold, ') + span('bold', 'font-weight:700;') + '</p>' +
    '<ul><li dir="ltr" style="list-style-type:none;" role="checkbox" aria-checked="true"><p dir="ltr" role="presentation">' + span('done') + '</p></li><li dir="ltr" style="list-style-type:none;" role="checkbox" aria-checked="false"><p dir="ltr" role="presentation">' + span('to do') + '</p></li></ul></b>'
  await paste(page, { 'text/html': html })
  const doc = await json(page)
  expect(doc.content[0].content.map((n) => [n.text, (n.marks || []).map((m) => m.type)])).toEqual([['not bold, ', []], ['bold', ['bold']]])
  expect(doc.content[1].type).toBe('taskList')
  expect(doc.content[1].content.map((item) => [item.type, item.attrs.checked, item.content[0].content[0].text])).toEqual([['taskItem', true, 'done'], ['taskItem', false, 'to do']])
})

test('all the formatting is kept when asked, with the attributes to hold it', async ({ page }) => {
  await open(page, 'styles=keep&formatting')
  await paste(page, { 'text/html': word('<h2>Head<o:p></o:p></h2>' + "<p class=MsoNormal style='margin-left:36.0pt;line-height:150%'>indented<o:p></o:p></p>" + li('l0', 1, '§', 'square') +
    "<table class=MsoTableGrid border=1 cellspacing=0 cellpadding=0><tr><td width=200 style='background:#DDDDDD'>" + P('grey') + '</td><td width=100>' + P('plain') + '</td></tr></table>') })
  const html = await editorHTML(page)
  expect(html).toContain('<p style="margin-left: 48px; line-height: 1.5;">')
  expect(html).toContain('<ul style="list-style-type: square;">')
  // (The browsers write the two attributes in different orders.)
  expect(html).toMatch(/<td (colwidth="200" style="background-color: rgb\(221, 221, 221\);"|style="background-color: rgb\(221, 221, 221\);" colwidth="200")>/)
  expect(html).toContain('<col style="width: 200px;">')
})

test('numbers and dates of a workbook in the language that is asked for', async ({ page }) => {
  await open(page, 'locale=de-DE')
  await paste(page, {}, [{ name: 's.xlsx', type: XLSX, b64: xlsx([{ name: 'S', data: row(1, c('A1', 1234.5, '', 2) + c('B1', 45292, '', 4)) }]) }])
  await settled(page)
  const html = await editorHTML(page)
  expect(html).toContain('1234,50')
  expect(html).toContain('1.1.2024')
})
