import { zipSync, strToU8 } from 'fflate'
import { expect } from '@playwright/test'

export async function open (page, query = '') {
  const errors = []
  page.on('pageerror', (e) => errors.push(e.message))
  await page.goto('/' + (query ? '?' + query : ''))
  await page.waitForFunction(() => window.editor && window.office)
  page.errors = errors
  return page
}

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
const relsXml = (list) => head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  list.map((r) => '<Relationship Id="' + r.id + '" Type="' + (r.fullType || REL + '/' + r.type) + '" Target="' + r.target + '"' + (r.external ? ' TargetMode="External"' : '') + '/>').join('') + '</Relationships>'

// A one-pixel PNG.
export const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')
export const PNG_URL = 'data:image/png;base64,' + PNG.toString('base64')

// The styles most tests want: headings, a title, a quote, a list paragraph, a
// link style, and Normal.
export const STYLES = `
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:color w:val="2F5496"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Heading7"><w:name w:val="heading 7"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="6"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="56"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Chapter"><w:name w:val="Chapter"/><w:basedOn w:val="Heading2"/></w:style>
<w:style w:type="paragraph" w:styleId="Outlined"><w:name w:val="Outlined"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:rPr><w:i/><w:color w:val="404040"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Strong"><w:name w:val="Strong para"/><w:basedOn w:val="Normal"/><w:rPr><w:b/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Centered"><w:name w:val="Centered"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr></w:style>
<w:style w:type="paragraph" w:styleId="ListNumber"><w:name w:val="List Number"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr></w:style>
<w:style w:type="character" w:styleId="Emph"><w:name w:val="Emph"/><w:rPr><w:b/><w:i/></w:rPr></w:style>
<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>`

// Three lists: 1 bullets, 2 numbers (1. a. i.), 3 numbers from 5 with legal
// numbering (1.1), and 4 the second one started again.
export const NUMBERING = `
<w:abstractNum w:abstractNumId="0">
  <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>
  <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/></w:lvl>
  <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="§"/></w:lvl>
</w:abstractNum>
<w:abstractNum w:abstractNumId="1">
  <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>
  <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/></w:lvl>
  <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%3."/></w:lvl>
</w:abstractNum>
<w:abstractNum w:abstractNumId="2">
  <w:lvl w:ilvl="0"><w:start w:val="5"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:lvlText w:val="%1"/></w:lvl>
  <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading2"/><w:lvlText w:val="%1.%2"/></w:lvl>
  <w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%3)"/></w:lvl>
</w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
<w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>
<w:num w:numId="4"><w:abstractNumId w:val="1"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>`

// A .docx as a base64 string. `body` is the inside of <w:body>.
export function docx (body, parts = {}) {
  const rels = [
    { id: 'rIdStyles', type: 'styles', target: 'styles.xml' },
    { id: 'rIdNumbering', type: 'numbering', target: 'numbering.xml' },
    { id: 'rIdFootnotes', type: 'footnotes', target: 'footnotes.xml' },
    { id: 'rIdEndnotes', type: 'endnotes', target: 'endnotes.xml' },
    ...(parts.rels || [])
  ]
  const ns = parts.namespace || W
  const files = {
    '[Content_Types].xml': strToU8(head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
    '_rels/.rels': strToU8(relsXml([{ id: 'rId1', type: 'officeDocument', target: 'word/document.xml', fullType: parts.mainType }])),
    'word/document.xml': strToU8(head + (parts.doctype || '') + '<w:document ' + ns + '><w:body>' + body + '<w:sectPr/></w:body></w:document>'),
    'word/_rels/document.xml.rels': strToU8(relsXml(rels)),
    'word/styles.xml': strToU8(head + '<w:styles ' + ns + '>' + (parts.styles === undefined ? STYLES : parts.styles) + '</w:styles>'),
    'word/numbering.xml': strToU8(head + '<w:numbering ' + ns + '>' + (parts.numbering === undefined ? NUMBERING : parts.numbering) + '</w:numbering>'),
    'word/footnotes.xml': strToU8(head + '<w:footnotes ' + ns + '>' + (parts.footnotes || '') + '</w:footnotes>'),
    'word/endnotes.xml': strToU8(head + '<w:endnotes ' + ns + '>' + (parts.endnotes || '') + '</w:endnotes>'),
    'word/media/image1.png': new Uint8Array(PNG),
    'word/media/image2.emf': new Uint8Array([1, 0, 0, 0, 1, 2, 3, 4]),
    ...(parts.files || {})
  }
  return Buffer.from(zipSync(files)).toString('base64')
}

// Shorthands for the body of a document.
export const p = (inner, pPr = '') => '<w:p>' + (pPr ? '<w:pPr>' + pPr + '</w:pPr>' : '') + inner + '</w:p>'
export const r = (text, rPr = '') => '<w:r>' + (rPr ? '<w:rPr>' + rPr + '</w:rPr>' : '') + '<w:t xml:space="preserve">' + text + '</w:t></w:r>'
export const styled = (id) => '<w:pStyle w:val="' + id + '"/>'
export const item = (numId, ilvl = 0) => '<w:numPr><w:ilvl w:val="' + ilvl + '"/><w:numId w:val="' + numId + '"/></w:numPr>'
export const tc = (inner, tcPr = '') => '<w:tc>' + (tcPr ? '<w:tcPr>' + tcPr + '</w:tcPr>' : '') + inner + '</w:tc>'
export const tr = (inner, trPr = '') => '<w:tr>' + (trPr ? '<w:trPr>' + trPr + '</w:trPr>' : '') + inner + '</w:tr>'
export const tbl = (inner) => '<w:tbl><w:tblPr/><w:tblGrid/>' + inner + '</w:tbl>'
export const picture = (rel, { cx = 952500, cy = 476250, descr = '', link = '', kind = 'embed' } = {}) => '<w:r><w:drawing><wp:inline><wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:docPr id="1" name="Picture 1"' + (descr ? ' descr="' + descr + '"' : '') + '>' + (link ? '<a:hlinkClick r:id="' + link + '"/>' : '') + '</wp:docPr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:' + kind + '="' + rel + '"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'

const S = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
// The cell styles most tests want, by index:
//  0 plain  1 bold  2 '0.00'  3 '#,##0'  4 date (14)  5 '0%'  6 yellow fill
//  7 centred  8 red italic  9 custom 'yyyy-mm-dd'  10 theme colour, tinted
//  11 '[h]:mm'  12 right  13 underline strike  14 '$#,##0.00;[Red]($#,##0.00)'
//  15 '@'
export const CELL_STYLES = `
<numFmts count="3"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/><numFmt numFmtId="165" formatCode="[h]:mm"/><numFmt numFmtId="166" formatCode="&quot;$&quot;#,##0.00;[Red](&quot;$&quot;#,##0.00)"/></numFmts>
<fonts count="5"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><i/><color rgb="FFFF0000"/></font><font><color theme="4" tint="0.39997558519241921"/></font><font><u/><strike/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border/></borders>
<cellXfs count="16">
<xf numFmtId="0" fontId="0" fillId="0"/><xf numFmtId="0" fontId="1" fillId="0"/><xf numFmtId="2" fontId="0" fillId="0"/><xf numFmtId="3" fontId="0" fillId="0"/>
<xf numFmtId="14" fontId="0" fillId="0"/><xf numFmtId="9" fontId="0" fillId="0"/><xf numFmtId="0" fontId="0" fillId="2"/>
<xf numFmtId="0" fontId="0" fillId="0"><alignment horizontal="center"/></xf><xf numFmtId="0" fontId="2" fillId="0"/><xf numFmtId="164" fontId="0" fillId="0"/>
<xf numFmtId="0" fontId="3" fillId="0"/><xf numFmtId="165" fontId="0" fillId="0"/><xf numFmtId="0" fontId="0" fillId="0"><alignment horizontal="right"/></xf>
<xf numFmtId="0" fontId="4" fillId="0"/><xf numFmtId="166" fontId="0" fillId="0"/><xf numFmtId="49" fontId="0" fillId="0"/>
</cellXfs>`

// An .xlsx as a base64 string. `sheets` is a list of { name, data (the inside
// of <sheetData>), extra (what follows it), before (what comes before it),
// state, rels }; `strings` the shared strings (text, or the inside of <si>).
export function xlsx (sheets, parts = {}) {
  const files = {
    '[Content_Types].xml': strToU8(head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>'),
    '_rels/.rels': strToU8(relsXml([{ id: 'rId1', type: 'officeDocument', target: 'xl/workbook.xml' }])),
    'xl/workbook.xml': strToU8(head + '<workbook ' + S + '>' + (parts.date1904 ? '<workbookPr date1904="1"/>' : '') + (parts.active !== undefined ? '<bookViews><workbookView activeTab="' + parts.active + '"/></bookViews>' : '') + '<sheets>' +
      sheets.map((s, i) => '<sheet name="' + s.name + '" sheetId="' + (i + 1) + '"' + (s.state ? ' state="' + s.state + '"' : '') + ' r:id="rId' + (i + 1) + '"/>').join('') + '</sheets></workbook>'),
    'xl/_rels/workbook.xml.rels': strToU8(relsXml([
      ...sheets.map((s, i) => ({ id: 'rId' + (i + 1), type: s.chart ? 'chartsheet' : 'worksheet', target: 'worksheets/sheet' + (i + 1) + '.xml' })),
      { id: 'rIdStyles', type: 'styles', target: 'styles.xml' },
      { id: 'rIdStrings', type: 'sharedStrings', target: 'sharedStrings.xml' },
      ...(parts.theme ? [{ id: 'rIdTheme', type: 'theme', target: 'theme/theme1.xml' }] : [])
    ])),
    'xl/styles.xml': strToU8(head + '<styleSheet ' + S + '>' + (parts.styles === undefined ? CELL_STYLES : parts.styles) + '</styleSheet>'),
    'xl/sharedStrings.xml': strToU8(head + '<sst ' + S + '>' + (parts.strings || []).map((s) => '<si>' + (s[0] === '<' ? s : '<t xml:space="preserve">' + s + '</t>') + '</si>').join('') + '</sst>'),
    ...(parts.theme ? { 'xl/theme/theme1.xml': strToU8(head + parts.theme) } : {}),
    ...(parts.files || {})
  }
  sheets.forEach((s, i) => {
    files['xl/worksheets/sheet' + (i + 1) + '.xml'] = strToU8(head + '<worksheet ' + S + '>' + (s.before || '') + '<sheetData>' + (s.data || '') + '</sheetData>' + (s.extra || '') + '</worksheet>')
    if (s.rels) files['xl/worksheets/_rels/sheet' + (i + 1) + '.xml.rels'] = strToU8(relsXml(s.rels))
  })
  return Buffer.from(zipSync(files)).toString('base64')
}
// Shorthands for the rows of a sheet: c('A1', 5), c('B1', 0, 's') for the
// first shared string, c('C1', 'text', 'str'), with a style index last.
export const c = (ref, value, type = '', style = 0) => '<c r="' + ref + '"' + (type ? ' t="' + type + '"' : '') + (style ? ' s="' + style + '"' : '') + '>' + (value === null ? '' : type === 'inlineStr' ? '<is><t>' + value + '</t></is>' : '<v>' + value + '</v>') + '</c>'
export const row = (n, cells, attrs = '') => '<row r="' + n + '"' + (attrs ? ' ' + attrs : '') + '>' + cells + '</row>'

// What this package makes of a file, in the page.
export const docxHTML = (page, b64, options) => page.evaluate(async ({ b64, options }) => {
  const mod = await window.office.docx()
  return mod.docxToHTML(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)), options)
}, { b64, options })
export const xlsxHTML = (page, b64, options) => page.evaluate(async ({ b64, options }) => {
  const mod = await window.office.xlsx()
  const warnings = []
  const html = mod.xlsxToHTML(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)), { ...options, onWarning: (w) => warnings.push(w) })
  return options && options.withWarnings ? { html, warnings } : html
}, { b64, options })
export const clipHTML = (page, html, options) => page.evaluate(({ html, options }) => window.office.officeToHTML(html, options), { html, options })

// Pastes into the editor as a browser would: a paste event with a clipboard
// that holds `data` (by type) and `files` ({ name, type, b64 }).
export async function paste (page, data = {}, files = []) {
  await page.evaluate(({ data, files }) => {
    const list = files.map((f) => new File([Uint8Array.from(atob(f.b64), (c) => c.charCodeAt(0))], f.name, { type: f.type || '' }))
    const clipboardData = { types: Object.keys(data).concat(list.length ? ['Files'] : []), getData: (t) => data[t] || '', files: list, items: [] }
    const event = new Event('paste', { bubbles: true, cancelable: true })
    Object.defineProperty(event, 'clipboardData', { value: clipboardData })
    window.editor.view.dom.dispatchEvent(event)
  }, { data, files })
}
export async function drop (page, files, selector = '.tiptap p', data = {}) {
  await page.evaluate(({ files, selector, data }) => {
    const list = files.map((f) => new File([Uint8Array.from(atob(f.b64), (c) => c.charCodeAt(0))], f.name, { type: f.type || '' }))
    const box = (document.querySelectorAll(selector)[document.querySelectorAll(selector).length - 1]).getBoundingClientRect()
    const event = new Event('drop', { bubbles: true, cancelable: true })
    Object.defineProperty(event, 'dataTransfer', { value: { types: Object.keys(data).concat(list.length ? ['Files'] : []), getData: (t) => data[t] || '', files: list, items: [] } })
    Object.defineProperty(event, 'clientX', { value: box.left + 5 })
    Object.defineProperty(event, 'clientY', { value: box.top + box.height / 2 })
    window.editor.view.dom.dispatchEvent(event)
  }, { files, selector, data })
}
export const editorHTML = (page) => page.evaluate(() => window.editor.getHTML())
export const settled = (page) => expect.poll(() => page.evaluate(() => window.editor.storage.officePaste.pending)).toBe(0)

// Nothing that runs may be in HTML this package writes.
export function expectSafe (html) {
  expect(html).not.toMatch(/<script|<iframe|<object|<embed|<style|<link|<meta|<form|<svg|<math/i)
  expect(html).not.toMatch(/\son[a-z]+\s*=/i)
  expect(html).not.toMatch(/(href|src)\s*=\s*["']?\s*(javascript|vbscript|data:text|file):/i)
  expect(html).not.toMatch(/expression\s*\(|url\s*\(/i)
}

// The Word clipboard's wrapping around a fragment.
export const word = (fragment, css = '') => `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta http-equiv=Content-Type content="text/html; charset=utf-8"><meta name=ProgId content=Word.Document><meta name=Generator content="Microsoft Word 15">
<style><!--
p.MsoNormal, li.MsoNormal, div.MsoNormal {margin:0cm; font-size:11.0pt; font-family:"Calibri",sans-serif;}
p.MsoTitle {font-size:28.0pt; font-family:"Calibri Light",sans-serif;}
p.MsoQuote {font-style:italic; color:#404040;}
p.MsoListParagraph {margin-left:36.0pt;}
span.MsoHyperlink {color:#0563C1; text-decoration:underline;}
a:link {color:#0563C1; text-decoration:underline;}
@list l0 {mso-list-id:1; mso-list-template-ids:1;}
@list l0:level1 {mso-level-number-format:bullet; mso-level-text:\\F0B7; font-family:Symbol;}
@list l0:level2 {mso-level-number-format:bullet; mso-level-text:o; font-family:"Courier New";}
@list l0:level3 {mso-level-number-format:bullet; mso-level-text:\\F0A7; font-family:Wingdings;}
@list l1 {mso-list-id:2;}
@list l1:level1 {mso-level-tab-stop:none; mso-level-number-position:left;}
@list l1:level2 {mso-level-number-format:alpha-lower; mso-level-text:"%2\\)";}
@list l1:level3 {mso-level-number-format:roman-lower;}
@list l2 {mso-list-id:3;}
@list l2:level1 {mso-level-number-format:alpha-upper; mso-level-start-at:3;}
${css}
--></style></head>
<body lang=EN-US style='tab-interval:36.0pt'>
<!--StartFragment-->${fragment}<!--EndFragment-->
</body></html>`
// A list paragraph the way Word writes one.
export const li = (list, level, marker, inner, cls = 'MsoListParagraph') => `<p class=${cls} style='text-indent:-18.0pt;mso-list:${list} level${level} lfo1'><![if !supportLists]><span style='font-family:Symbol'><span style='mso-list:Ignore'>${marker}<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp;&nbsp;&nbsp; </span></span></span><![endif]>${inner}<o:p></o:p></p>`

// The Excel clipboard's wrapping around the rows of a table.
export const excel = (rows, css = '') => `<html xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns="http://www.w3.org/TR/REC-html40">
<head><meta http-equiv=Content-Type content="text/html; charset=utf-8"><meta name=ProgId content=Excel.Sheet><meta name=Generator content="Microsoft Excel 15">
<style><!--table {mso-displayed-decimal-separator:"\\."; mso-displayed-thousand-separator:"\\,";}
tr {mso-height-source:auto;}
col {mso-width-source:auto;}
td {padding-top:1px; padding-right:1px; padding-left:1px; mso-ignore:padding; color:black; font-size:11.0pt; font-weight:400; font-style:normal; text-decoration:none; font-family:Calibri, sans-serif; mso-font-charset:0; text-align:general; vertical-align:bottom; border:none; white-space:nowrap; mso-rotate:0;}
.xl65 {font-weight:700;}
.xl66 {background:yellow; mso-pattern:black none;}
.xl67 {text-align:center;}
.xl68 {color:red; font-style:italic;}
.xl69 {mso-number-format:"0\\.00";}
.font5 {color:red; font-weight:700;}
${css}
--></style></head>
<body link="#0563C1" vlink="#954F72">
<table border=0 cellpadding=0 cellspacing=0 width=192 style='border-collapse:collapse;width:144pt'>
<col width=64 span=3 style='width:48pt'>
<!--StartFragment-->${rows}<!--EndFragment-->
</table></body></html>`
