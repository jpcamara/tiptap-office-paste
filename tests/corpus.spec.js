// The readers against files and clipboard content that Word and Excel
// themselves made, and against two other readers of the same files.
//
// The samples are other projects' test data and are not kept in this
// repository: `node tests/tools/corpus.mjs` fetches them into tests/corpus
// (about 150 MB). Without them these tests are skipped.
//   • Apache POI's test documents and workbooks (hundreds of real files, and
//     files made to break readers)
//   • mammoth.js's test documents
//   • CKEditor 5's paste-from-office samples: what Word put on the clipboard
//     for a document, beside the document itself
//   • CKEditor 4's: more than a thousand samples of what Word, Excel, Google
//     Docs and LibreOffice put on the clipboard, in several versions and
//     through several browsers, many of them documents from bug reports
import { test, expect } from '@playwright/test'
import { readFileSync, readdirSync, statSync, existsSync } from 'node:fs'
import { join } from 'node:path'
import { createRequire } from 'node:module'
import { open, expectSafe } from './helpers.js'
import { sameHTML, sameCell } from './tools/normal.mjs'

const require = createRequire(import.meta.url)
const ROOT = 'tests/corpus'
const SAMPLES = join(ROOT, 'ckeditor5/packages/ckeditor5-paste-from-office/tests/_data')
const SAMPLES4 = join(ROOT, 'ckeditor4/tests/plugins')
const have = existsSync(join(ROOT, 'poi')) && existsSync(join(ROOT, 'mammoth')) && existsSync(SAMPLES) && existsSync(SAMPLES4)

const files = (dir, pattern) => {
  const out = []
  const walk = (d) => { for (const n of readdirSync(d)) { const p = join(d, n); if (statSync(p).isDirectory()) walk(p); else if (pattern.test(n)) out.push(p) } }
  if (existsSync(dir)) walk(dir)
  return out.sort()
}
const short = (path) => path.replace(ROOT + '/', '').replace('ckeditor5/packages/ckeditor5-paste-from-office/tests/_data/', 'samples/').replace('ckeditor4/tests/plugins/', 'samples4/').replace('pastefromword/generated/_fixtures/', '').replace('poi/test-data/', 'poi/').replace('mammoth/test/test-data/', 'mammoth/')

test.describe('real files', () => {
  test.skip(({ browserName }) => browserName !== 'chromium', 'the readers are the same code in every browser; the other tests run it in each')
  test.skip(!have, 'the samples are not there: node tests/tools/corpus.mjs fetches them')
  test.describe.configure({ mode: 'serial', timeout: 600000 })
  test.beforeEach(async ({ page }) => { await open(page) })

  const read = (page, kind, buf, what) => page.evaluate(async ({ b64, kind, what }) => {
    const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))
    const started = performance.now()
    try {
      const mod = await window.office[kind]()
      let out
      if (what === 'cells') out = mod.xlsxCells(bytes)
      else {
        const blocks = kind === 'docx' ? mod.docxToModel(bytes) : mod.xlsxToModel(bytes)
        out = what === 'text' ? window.office.toText(blocks).join(' ') : window.office.toHTML(blocks, { styles: ['color', 'highlight', 'align', 'fontSize', 'fontFamily', 'cellBackground'] })
      }
      return { out, ms: performance.now() - started }
    } catch (e) {
      return { error: e.message, refused: e.name === 'OfficeFileError', ms: performance.now() - started }
    }
  }, { b64: buf.toString('base64'), kind, what })

  // Every file is read or refused in good time, and what is written of it has
  // nothing in it that runs. Among them are files made to break readers:
  // zips that unpack to a great deal, XML with entities that grow, parts that
  // are missing or damaged.
  for (const kind of ['docx', 'xlsx']) {
    test('every .' + kind + ' sample is read or refused, and none takes the page down', async ({ page }) => {
      const list = files(ROOT, new RegExp('\\.' + kind + '$', 'i')).filter((f) => statSync(f).size < 6 * 1024 * 1024)
      expect(list.length).toBeGreaterThan(150)
      const slow = []
      const threw = []
      let done = 0
      for (const path of list) {
        const res = await read(page, kind, readFileSync(path), 'html')
        if (res.error !== undefined) { if (!res.refused) threw.push(short(path) + ': ' + res.error) } else {
          expectSafe(res.out.replace(/src="data:image\/[a-z]+;base64,[A-Za-z0-9+/=]*"/g, 'src=""'))
          done++
        }
        if (res.ms > 8000) slow.push(short(path) + ' ' + Math.round(res.ms) + 'ms')
      }
      expect(threw).toEqual([])
      expect(slow).toEqual([])
      expect(done).toBeGreaterThan(list.length * 0.85)
      expect(page.errors).toEqual([])
    })
  }

  // The text of every document is what mammoth.js reads from it, but for the
  // documents named here, where this reader takes more:
  const MORE = {
    'samples/list/heading1/heading1.docx': 'the number of a numbered heading',
    'samples/list/heading7/heading7.docx': 'the number of a numbered heading',
    'mammoth/endnotes.docx': 'the notes themselves',
    'mammoth/footnote-hyperlink.docx': 'the notes themselves',
    'mammoth/footnotes.docx': 'the notes themselves',
    'poi/document/52288.docx': 'text set in capitals is written in capitals',
    'poi/document/52449.docx': 'the result of a field',
    'poi/document/65099.docx': 'the number of a numbered heading',
    'poi/document/Bug54849.docx': 'the number of a note',
    'poi/document/FldSimple.docx': 'the result of a field',
    'poi/document/bug59058.docx': 'hidden text is left out',
    'poi/document/bug65649.docx': 'the number of a note',
    'poi/document/capitalized.docx': 'text set in capitals is written in capitals',
    'poi/document/drawing.docx': 'soft hyphens are left out',
    'poi/document/endnotes.docx': 'the number of a note',
    'poi/document/footnotes.docx': 'the notes themselves',
    'poi/document/form_footnotes.docx': 'the number of a note',
    'poi/document/shapes-with-text.docx': 'the text of a second shape',
    'poi/document/table_footnotes.docx': 'the notes themselves',
    'poi/document/unicode-path.docx': 'a zip with two parts of one name, read the other way',
    'samples4/Tickets/11987sample1/11987sample1.docx': 'an arrow of a symbol font, written as an arrow every font has',
    'samples4/Tickets/12740WSGCN-3550_Test_document_minimal/12740WSGCN-3550 Test document minimal.docx': 'the number of a numbered heading',
    'samples4/Tickets/16833Numbered_lists/16833Numbered.and.Bulleted.Lists.with.Headings.docx': 'the number of a numbered heading',
    'samples4/Tickets/7269Test_with_footnote/7269Test with footnote.docx': 'the notes themselves',
    'samples4/Tickets/9424CK_Sample_word_document/9424CK_Sample word document.docx': 'the number of a note',
    'samples4/Tickets/9426CK_Sample_word_document/9426CK_Sample_word_document.docx': 'the number of a note'
  }
  test('the text of every document is the text mammoth.js reads', async ({ page }) => {
    const mammoth = require('mammoth')
    const squash = (s) => s.replace(/[\s\u00a0]+/g, '')
    const differ = []
    let same = 0
    for (const path of files(ROOT, /\.docx$/i)) {
      const buf = readFileSync(path)
      if (buf.length > 4 * 1024 * 1024) continue
      let theirs
      try { theirs = (await mammoth.extractRawText({ buffer: buf })).value } catch (e) { continue }
      const ours = await read(page, 'docx', buf, 'text')
      if (ours.error !== undefined) { differ.push(short(path) + ' (refused: ' + ours.error + ')'); continue }
      if (squash(ours.out) === squash(theirs)) same++
      else differ.push(short(path))
    }
    expect(differ.sort()).toEqual(Object.keys(MORE).sort())
    expect(same).toBeGreaterThan(300)
  })

  // The text of every cell is what SheetJS writes for it, with these known
  // differences left aside: the system's short date has four digits for the
  // year here; a number that ends in a five is rounded away from zero, as in
  // Excel (1.005 as 0.00 is 1.01), and keeps its sign when it rounds to
  // nothing. And but for the workbooks named here:
  const OTHER = {
    'poi/spreadsheet/64508.xlsx': 'a format in capital letters (DD.MM.YYYY), which this reader takes',
    'poi/spreadsheet/FormulaEvalTestData_Copy.xlsx': 'the fifteen digits Excel keeps, where the other writes seventeen',
    'poi/spreadsheet/InlineString.xlsx': 'a character outside the first plane of Unicode, kept here',
    'poi/spreadsheet/bug60858.xlsx': 'a negative number as a date: the number here, nothing there',
    'poi/spreadsheet/clusterfuzz-testcase-minimized-POIXSSFFuzzer-5937385319563264.xlsx': 'a cell with a name no sheet has',
    'poi/spreadsheet/duplicate-filename-case-insensitive.xlsx': 'a zip with two parts of one name',
    'poi/spreadsheet/duplicate-filename.xlsx': 'a zip with two parts of one name',
    'poi/spreadsheet/invalid_cell_reference.xlsx': 'a cell with a name no sheet has',
    'poi/spreadsheet/sample-beta.xlsx': 'a file of the format as it was before it was a standard'
  }
  const near = (a, b) => {
    const number = (s) => /^[-$(]?[\d,]*\.?\d+%?\)?$/.test(s) ? parseFloat(s.replace(/[,$()%]/g, '')) : NaN
    const x = number(a); const y = number(b)
    if (isNaN(x) || isNaN(y)) return false
    const decimals = ((a.split('.')[1] || '').match(/\d/g) || []).length
    return Math.abs(x - y) <= 1.0000001 * Math.pow(10, -decimals)
  }
  test('the text of every cell is the text SheetJS writes', async ({ page }) => {
    const XLSX = require('xlsx')
    const quiet = console.error
    console.error = () => {}
    const differ = []
    let same = 0
    let cells = 0
    for (const path of files(ROOT, /\.xlsx$/i)) {
      const buf = readFileSync(path)
      // (The files made to break readers are tried above; SheetJS does not
      // survive all of them.)
      if (buf.length > 4 * 1024 * 1024 || /poc-/.test(path)) continue
      let wb
      try { wb = XLSX.read(buf, { cellNF: true }) } catch (e) { continue }
      const ours = await read(page, 'xlsx', buf, 'cells')
      if (ours.error !== undefined) { if (!ours.refused) differ.push(short(path) + ' (threw: ' + ours.error + ')'); continue }
      let bad = 0
      wb.SheetNames.forEach((name) => {
        const mine = ours.out[name]
        // A sheet that is a chart has no cells here, and a hidden one is not read.
        if (!mine) return
        const ws = wb.Sheets[name]
        const refs = new Set(Object.keys(mine))
        for (const ref of Object.keys(ws)) if (ref[0] !== '!') refs.add(ref)
        for (const ref of refs) {
          const cell = ws[ref]
          const b = sameCell(cell ? (cell.w !== undefined ? String(cell.w) : cell.v !== undefined ? String(cell.v) : '') : '')
          const a = sameCell(mine[ref] || '')
          cells++
          if (a !== b && !near(a, b)) bad++
        }
      })
      if (bad) differ.push(short(path))
      else same++
    }
    console.error = quiet
    expect(differ.sort()).toEqual(Object.keys(OTHER).sort())
    expect(same).toBeGreaterThan(300)
    expect(cells).toBeGreaterThan(100000)
  })

  // What Word put on the clipboard for a document, and the document itself,
  // read by the two readers, are the same HTML. Safari hands over the
  // clipboard without its pictures and (in these samples) with some spaces
  // lost, so its samples are counted and not held to that.
  const APART = {
    'samples/bookmark/image [word]': 'the sample has no RTF, so the clipboard has no pictures',
    'samples/image/shapes-online-offline [word2016]': 'the clipboard has a picture of a drawn shape, which the file reader does not draw'
  }
  test('the clipboard and the file of one document read the same', async ({ page }) => {
    const dirs = [...new Set(files(SAMPLES, /\.docx$/).map((f) => f.replace(/\/[^/]+$/, '')))]
    const differ = []
    let same = 0
    let safari = 0
    for (const dir of dirs) {
      const names = readdirSync(dir)
      // (With the looks that are kept by default. Sizes and fonts are said
      // differently in the two: by every run on the clipboard, by styles in
      // the file.)
      const fromFile = await page.evaluate(async (b64) => (await window.office.docx()).docxToHTML(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))), readFileSync(join(dir, names.find((n) => /\.docx$/.test(n)))).toString('base64'))
      for (const input of names.filter((n) => /^input.*\.html$/.test(n))) {
        const rtfName = names.find((n) => /^input.*chrome.*\.rtf$/.test(n)) || names.find((n) => /^input.*\.rtf$/.test(n))
        const isSafari = /safari/.test(input)
        const rtf = rtfName && !isSafari ? readFileSync(join(dir, rtfName), 'latin1') : ''
        const fromClipboard = await page.evaluate(({ html, rtf }) => window.office.officeToHTML(html, { rtf }), { html: readFileSync(join(dir, input), 'utf8'), rtf })
        const equal = sameHTML(fromClipboard) === sameHTML(fromFile)
        if (isSafari) { if (equal) safari++ } else if (equal) same++
        else differ.push(short(dir) + ' [' + input.replace(/^input\.?|\.html$/g, '') + ']')
      }
    }
    expect(differ.sort()).toEqual(Object.keys(APART).sort())
    expect(same).toBeGreaterThan(45)
    expect(safari).toBeGreaterThan(15)
  })

  // What Excel put on the clipboard for the cells of a workbook, and the
  // workbook itself, read by the two readers, are the same table. (One cell
  // alone is text from the clipboard and a table of one cell from the file.)
  test('the clipboard and the file of one workbook read the same', async ({ page }) => {
    const dirs = [...new Set(files(SAMPLES4, /\.xlsx$/).map((f) => f.replace(/\/[^/]+$/, '')))].filter((d) => /_fixtures/.test(d))
    const styles = ['color', 'highlight', 'align', 'cellBackground']
    const one = (html) => html.replace(/^<table><tbody><tr><td>(.*)<\/td><\/tr><\/tbody><\/table>$/, (all, inner) => /<td|<tr/.test(inner) ? all : inner)
    let same = 0
    for (const dir of dirs) {
      const fromFile = (await page.evaluate(async ({ b64, styles }) => (await window.office.xlsx()).xlsxToHTML(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)), { styles }), { b64: readFileSync(files(dir, /\.xlsx$/)[0]).toString('base64'), styles }))
      for (const input of files(dir, /^(chrome|firefox|safari|datatransfer)\.html$/)) {
        const fromClipboard = await page.evaluate(({ html, styles }) => window.office.officeToHTML(html, { styles }), { html: readFileSync(input, 'utf8'), styles })
        expect(one(fromClipboard), short(input)).toBe(one(fromFile))
        same++
      }
    }
    expect(same).toBeGreaterThanOrEqual(5)
  })

  test('every clipboard sample comes out clean', async ({ page }) => {
    const inputs = files(SAMPLES, /^input.*\.html$/).concat(files(SAMPLES4, /\.html$/).filter((f) => !/\/(expected|model|normalized)[^/]*$|\/manual\/|\/_helpers\//.test(f)))
    expect(inputs.length).toBeGreaterThan(1000)
    const sources = {}
    for (const path of inputs) {
      const html = readFileSync(path, 'utf8')
      const res = await page.evaluate((html) => ({ source: window.office.officeSource(html), out: window.office.officeToHTML(html, { styles: 'keep' }) }), html)
      sources[res.source] = (sources[res.source] || 0) + 1
      expectSafe(res.out)
      expect(res.out, short(path)).not.toMatch(/mso-|class=|<o:p|<!--|<font|<div|<b>|<i>|file:\/\//)
    }
    // Word, Excel, Google Docs and LibreOffice are all among them.
    expect(sources.word).toBeGreaterThan(800)
    expect(sources.excel).toBeGreaterThanOrEqual(5)
    expect(sources['google-docs']).toBeGreaterThan(20)
    expect(sources.libreoffice).toBeGreaterThan(50)
    expect(page.errors).toEqual([])
  })
})
