// An .xlsx file as the blocks of ../model.js: a table for each sheet that has
// something in it, under the sheet's name when there is more than one.
//
// What is read: the cells from the first to the last one that holds something,
// each drawn as its number format says (see numfmt.js), merged cells, bold,
// italic, underline, strikethrough, text colour and fill, alignment, text in
// more than one style within a cell, line breaks and links. Hidden sheets,
// rows and columns are left out, as they are on the screen. Charts, pictures,
// comments, conditional formats and the bands of a table style are not read.

import { Package, OfficeFileError, kids, kid, attr } from './package.js'
import { format, builtinFormat, isDateFormat } from './numfmt.js'
import { toHTML } from '../model.js'

const INDEXED = ['000000', 'ffffff', 'ff0000', '00ff00', '0000ff', 'ffff00', 'ff00ff', '00ffff', '000000', 'ffffff', 'ff0000', '00ff00', '0000ff', 'ffff00', 'ff00ff', '00ffff', '800000', '008000', '000080', '808000', '800080', '008080', 'c0c0c0', '808080', '9999ff', '993366', 'ffffcc', 'ccffff', '660066', 'ff8080', '0066cc', 'ccccff', '000080', 'ff00ff', 'ffff00', '00ffff', '800080', '800000', '008080', '0000ff', '00ccff', 'ccffff', 'ccffcc', 'ffff99', '99ccff', 'ff99cc', 'cc99ff', 'ffcc99', '3366ff', '33cccc', '99cc00', 'ffcc00', 'ff9900', 'ff6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333']
// The colours of the theme a new workbook has, for a file without one.
const THEME = ['ffffff', '000000', 'e7e6e6', '44546a', '4472c4', 'ed7d31', 'a5a5a5', 'ffc000', '5b9bd5', '70ad47', '0563c1', '954f72']

// A colour made lighter (tint above 0) or darker (below), the way Excel does
// it: on the lightness of the colour alone.
function tinted (hex, tint) {
  if (!tint) return hex
  let r = parseInt(hex.slice(0, 2), 16) / 255
  let g = parseInt(hex.slice(2, 4), 16) / 255
  let b = parseInt(hex.slice(4, 6), 16) / 255
  const max = Math.max(r, g, b); const min = Math.min(r, g, b)
  let h = 0; let s = 0
  let l = (max + min) / 2
  if (max !== min) {
    const d = max - min
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4
    h /= 6
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint
  const hue = (p, q, t) => {
    if (t < 0) t += 1
    if (t > 1) t -= 1
    return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p
  }
  if (s === 0) r = g = b = l
  else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s
    const p = 2 * l - q
    r = hue(p, q, h + 1 / 3); g = hue(p, q, h); b = hue(p, q, h - 1 / 3)
  }
  // Cut off, not rounded: that gives the colours Excel's own palette shows
  // for the lighter and darker kinds of a theme colour (for five of thirty
  // that were checked, one of the three parts is one step of 255 off).
  return [r, g, b].map((v) => Math.max(0, Math.min(255, Math.floor(v * 255 + 1e-7))).toString(16).padStart(2, '0')).join('')
}

const flag = (el) => { if (!el) return false; const v = attr(el, 'val'); return !(v === '0' || v === 'false' || v === 'none') }
// Characters a string can not hold in XML are written _x000D_.
const unescape = (s) => s.indexOf('_x') < 0 ? s : s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h) => { const c = parseInt(h, 16); return c === 13 ? '' : String.fromCharCode(c) })

const column = (letters) => { let n = 0; for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) & 31); return n }
// A sheet has 1,048,576 rows and 16,384 columns; a name beyond them is no
// cell's.
const ROWS = 1048576
const COLS = 16384
const cellRef = (ref) => {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(ref || '')
  if (!m) return null
  const at = { c: column(m[1]), r: +m[2] }
  return at.r >= 1 && at.r <= ROWS && at.c <= COLS ? at : null
}
const rangeRef = (ref) => {
  const [a, b] = String(ref || '').split(':')
  const from = cellRef(a); const to = b ? cellRef(b) : from
  return from && to ? { r1: Math.min(from.r, to.r), c1: Math.min(from.c, to.c), r2: Math.max(from.r, to.r), c2: Math.max(from.c, to.c) } : null
}

class Workbook {
  constructor (pkg, options) {
    this.pkg = pkg
    this.options = options
    this.main = pkg.main() || 'xl/workbook.xml'
    const root = pkg.xml(this.main)
    if (!root || root.localName !== 'workbook') throw new OfficeFileError('The file is not an Excel workbook that can be read')
    this.root = root
    this.rels = pkg.rels(this.main)
    const part = (type) => { for (const r of this.rels.values()) if (r.type === type && !r.external) return r.target; return null }
    this.date1904 = /^(1|true)$/.test(attr(kid(root, 'workbookPr'), 'date1904') || '')
    this.fmt = { date1904: this.date1904, locale: options.locale }
    this.theme = this.readTheme(pkg.xml(part('theme') || 'xl/theme/theme1.xml'))
    this.readStyles(pkg.xml(part('styles') || 'xl/styles.xml'))
    this.strings = kids(pkg.xml(part('sharedStrings') || 'xl/sharedStrings.xml'), 'si')
    this.stringRuns = new Map()
    // How much text is still taken. One long string can be named by every
    // cell of a sheet, and a small file be a great deal of text.
    this.room = options.maxChars > 0 ? options.maxChars : 5000000
    this.full = false
  }

  readTheme (root) {
    const scheme = kid(kid(root, 'themeElements'), 'clrScheme')
    if (!scheme) return THEME
    const named = {}
    for (const c of kids(scheme)) {
      const v = kid(c, 'srgbClr') ? attr(kid(c, 'srgbClr'), 'val') : attr(kid(c, 'sysClr'), 'lastClr')
      if (v) named[c.localName] = v.toLowerCase()
    }
    // The sheet counts the two light and dark pairs the other way round.
    const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']
    return order.map((n, i) => named[n] || THEME[i])
  }

  color (el) {
    if (!el) return null
    const rgb = attr(el, 'rgb')
    if (rgb && /^[0-9a-f]{6,8}$/i.test(rgb)) return tinted(rgb.slice(-6).toLowerCase(), +attr(el, 'tint') || 0)
    const theme = attr(el, 'theme')
    if (theme != null && this.theme[+theme]) return tinted(this.theme[+theme], +attr(el, 'tint') || 0)
    const indexed = attr(el, 'indexed')
    if (indexed != null && INDEXED[+indexed]) return INDEXED[+indexed]
    return null
  }

  font (el) {
    const f = {}
    if (!el) return f
    for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
      switch (c.localName) {
        case 'b': if (flag(c)) f.b = true; break
        case 'i': if (flag(c)) f.i = true; break
        case 'u': if (flag(c)) f.u = true; break
        case 'strike': if (flag(c)) f.s = true; break
        case 'color': { const v = this.color(c); if (v) f.color = v; break }
        case 'sz': { const v = parseFloat(attr(c, 'val')); if (v > 0) f.size = v; break }
        case 'name': case 'rFont': { const v = attr(c, 'val'); if (v) f.font = v; break }
        case 'vertAlign': { const v = attr(c, 'val'); if (v === 'superscript') f.va = 'sup'; else if (v === 'subscript') f.va = 'sub'; break }
      }
    }
    return f
  }

  readStyles (root) {
    this.xfs = []
    if (!root) return
    const formats = new Map()
    for (const n of kids(kid(root, 'numFmts'), 'numFmt')) formats.set(attr(n, 'numFmtId'), attr(n, 'formatCode') || 'General')
    const fonts = kids(kid(root, 'fonts'), 'font').map((f) => this.font(f))
    const fills = kids(kid(root, 'fills'), 'fill').map((f) => {
      const p = kid(f, 'patternFill')
      return p && attr(p, 'patternType') === 'solid' ? this.color(kid(p, 'fgColor')) : null
    })
    this.xfs = kids(kid(root, 'cellXfs'), 'xf').map((x) => {
      const id = attr(x, 'numFmtId') || '0'
      const align = kid(x, 'alignment')
      return { code: formats.has(id) ? formats.get(id) : builtinFormat(+id, this.options.locale), font: fonts[+attr(x, 'fontId')] || {}, fill: fills[+attr(x, 'fillId')] || null, align: attr(align, 'horizontal') }
    })
  }

  // The text of a string, as runs: one, or one for each piece of its own look.
  richText (el, font) {
    const runs = []
    if (!el) return runs
    const rich = kids(el, 'r')
    if (!rich.length) {
      const text = unescape(kids(el, 't').map((t) => t.textContent).join(''))
      if (text) runs.push({ ...font, text })
      return runs
    }
    for (const r of rich) {
      const text = unescape(kids(r, 't').map((t) => t.textContent).join(''))
      if (!text) continue
      const rPr = kid(r, 'rPr')
      runs.push({ ...(rPr ? this.font(rPr) : font), text })
    }
    return runs
  }

  shared (index, font) {
    const el = this.strings[index]
    if (!el) return []
    // A string in one style takes the cell's; the pieces of one in several
    // have their own.
    if (!kid(el, 'r')) {
      let text = this.stringRuns.get(index)
      if (text === undefined) { const r = this.richText(el, {}); text = r.length ? r[0].text : ''; this.stringRuns.set(index, text) }
      return text ? [{ ...font, text }] : []
    }
    return this.richText(el, font)
  }

  sheets () {
    const active = parseInt(attr(kid(kid(this.root, 'bookViews'), 'workbookView'), 'activeTab'), 10) || 0
    const out = []
    kids(kid(this.root, 'sheets'), 'sheet').forEach((s, i) => {
      const rel = this.rels.get(attr(s, 'id'))
      if (!rel || rel.external || rel.type !== 'worksheet') return
      out.push({ name: attr(s, 'name') || '', path: rel.target, hidden: /hidden/i.test(attr(s, 'state') || ''), active: i === active })
    })
    return out
  }

  // The table of a sheet, or null when the sheet shows nothing.
  table (path, warn) {
    const root = this.pkg.xml(path)
    if (!root) return null
    const hiddenCols = []
    for (const c of kids(kid(root, 'cols'), 'col')) if (/^(1|true)$/.test(attr(c, 'hidden') || '')) hiddenCols.push([+attr(c, 'min'), +attr(c, 'max')])
    const colHidden = (c) => hiddenCols.some(([a, b]) => c >= a && c <= b)
    // The widths of the columns that were given one, in characters.
    const colWidths = []
    for (const c of kids(kid(root, 'cols'), 'col')) { const w = parseFloat(attr(c, 'width')); if (w > 0) colWidths.push([+attr(c, 'min'), +attr(c, 'max'), w]) }
    const fallback = parseFloat(attr(kid(root, 'sheetFormatPr'), 'defaultColWidth')) || 8.43
    const colWidth = (c) => { for (const [a, b, w] of colWidths) if (c >= a && c <= b) return w; return fallback }
    const links = []
    const rels = this.pkg.rels(path)
    for (const h of kids(kid(root, 'hyperlinks'), 'hyperlink')) {
      const rel = rels.get(attr(h, 'id'))
      const range = rangeRef(attr(h, 'ref'))
      if (rel && rel.external && range) links.push({ ...range, href: rel.target + (attr(h, 'location') ? '#' + attr(h, 'location') : '') })
    }
    const linkAt = (r, c) => { for (const l of links) if (r >= l.r1 && r <= l.r2 && c >= l.c1 && c <= l.c2) return l.href; return undefined }

    const cells = new Map()   // row → Map(column → cell)
    const hiddenRows = new Set()
    let r1 = Infinity; let r2 = 0; let c1 = Infinity; let c2 = 0
    let rowAt = 0
    for (const row of kids(kid(root, 'sheetData'), 'row')) {
      if (this.full) { warn('rows'); break }
      rowAt = parseInt(attr(row, 'r'), 10) || rowAt + 1
      if (rowAt > ROWS) break
      if (/^(1|true)$/.test(attr(row, 'hidden') || '')) { hiddenRows.add(rowAt); continue }
      let colAt = 0
      let line = null
      for (const c of kids(row, 'c')) {
        const ref = cellRef(attr(c, 'r'))
        colAt = ref ? ref.c : colAt + 1
        if (colAt > COLS) break
        if (colHidden(colAt)) continue
        const cell = this.cell(c, linkAt(rowAt, colAt))
        if (!cell) continue
        if (!line) cells.set(rowAt, line = new Map())
        line.set(colAt, cell)
        if (cell.runs.length) {
          if (colAt < c1) c1 = colAt
          if (colAt > c2) c2 = colAt
          if (rowAt < r1) r1 = rowAt
          if (rowAt > r2) r2 = rowAt
        }
      }
    }
    if (!r2) return null

    const most = Math.max(1, this.options.maxCells || 25000)
    if (c2 - c1 + 1 > most) { c2 = c1 + most - 1; warn('columns') }
    const cols = []
    for (let c = c1; c <= c2; c++) if (!colHidden(c)) cols.push(c)
    const rows = []
    const fit = Math.max(1, Math.floor(most / Math.max(1, cols.length)))
    for (let r = r1; r <= r2 && rows.length <= fit; r++) if (!hiddenRows.has(r)) rows.push(r)
    if (rows.length > fit) {
      rows.length = fit
      warn('rows')
      // (Not a tail of empty rows where the cut fell between far-apart cells.)
      const holds = (r) => { const line = cells.get(r); if (line) for (const cell of line.values()) if (cell.runs.length) return true; return false }
      while (rows.length > 1 && !holds(rows[rows.length - 1])) rows.pop()
    }
    if (!cols.length || !rows.length) return null
    const rowIndex = new Map(rows.map((r, i) => [r, i]))
    const colIndex = new Map(cols.map((c, i) => [c, i]))

    // Merged cells: the first one spans the rest, which are not written.
    const spans = new Map()
    const covered = new Set()
    for (const m of kids(kid(root, 'mergeCells'), 'mergeCell')) {
      const range = rangeRef(attr(m, 'ref'))
      if (!range || !rowIndex.has(range.r1) || !colIndex.has(range.c1)) continue
      let rs = 0; let cs = 0
      for (let r = range.r1; r <= range.r2 && r <= rows[rows.length - 1]; r++) if (rowIndex.has(r)) rs++
      for (let c = range.c1; c <= range.c2 && c <= cols[cols.length - 1]; c++) if (colIndex.has(c)) cs++
      if (rs * cs > 200000) continue
      spans.set(range.r1 + ',' + range.c1, { rs, cs })
      for (let r = range.r1; r <= range.r2 && r <= rows[rows.length - 1]; r++) {
        for (let c = range.c1; c <= range.c2 && c <= cols[cols.length - 1]; c++) if (r !== range.r1 || c !== range.c1) covered.add(r + ',' + c)
      }
    }

    const out = []
    for (const r of rows) {
      const line = cells.get(r)
      const row = []
      for (const c of cols) {
        if (covered.has(r + ',' + c)) continue
        const cell = line && line.get(c)
        const span = spans.get(r + ',' + c)
        row.push({ colspan: span ? span.cs : 1, rowspan: span ? span.rs : 1, bg: cell ? cell.bg : undefined, blocks: [{ t: 'p', runs: cell ? cell.runs : [], align: cell ? cell.align : undefined }] })
      }
      out.push({ cells: row })
    }
    // (A character is about seven pixels wide, and a cell has five around it.)
    return { t: 'table', rows: out, widths: colWidths.length ? cols.map((c) => Math.round(colWidth(c) * 7 + 5)) : undefined }
  }

  cell (c, href) {
    const xf = this.xfs[+attr(c, 's') || 0] || { code: 'General', font: {}, fill: null }
    const type = attr(c, 't') || 'n'
    const raw = kid(c, 'v') ? kid(c, 'v').textContent : null
    const font = href ? { ...xf.font, href } : xf.font
    let runs = []
    let natural = 'left'
    if (type === 'inlineStr') runs = this.richText(kid(c, 'is'), font)
    else if (raw != null && raw !== '') {
      if (type === 's') runs = this.shared(+raw, font)
      else {
        let text
        if (type === 'str') text = format(unescape(raw), xf.code, this.fmt)
        else if (type === 'b') { text = raw === '1' || raw === 'true' ? 'TRUE' : 'FALSE'; natural = 'center' } else if (type === 'e') { text = raw; natural = 'center' } else if (type === 'd') {
          const t = Date.parse(/[zZ]|[+-]\d\d:\d\d$/.test(raw) ? raw : raw + 'Z')
          const serial = isNaN(t) ? null : (t - Date.UTC(1899, 11, 30)) / 86400000 - (this.date1904 ? 1462 : 0)
          text = serial == null ? raw : format(serial, isDateFormat(xf.code) ? xf.code : 'yyyy-mm-dd', this.fmt)
          natural = 'right'
        } else {
          const n = Number(raw)
          text = isNaN(n) ? raw : format(n, xf.code, this.fmt)
          natural = 'right'
        }
        if (text) runs = [{ ...font, text }]
      }
    }
    if (!runs.length && !xf.fill) return null
    if (runs.length) {
      let size = 0
      for (const r of runs) {
        // A cell of Excel's holds 32,767 characters and no more.
        if (r.text.length > 32767) r.text = r.text.slice(0, 32767)
        size += r.text.length
      }
      if (size > this.room) { this.full = true; return null }
      this.room -= size
    }
    // A line break inside a cell.
    if (runs.some((r) => r.text.indexOf('\n') >= 0)) {
      const split = []
      for (const r of runs) r.text.split(/\r?\n/).forEach((part, i) => { if (i) split.push({ br: true }); if (part) split.push({ ...r, text: part }) })
      runs = split
    }
    const h = xf.align
    const align = h === 'center' || h === 'centerContinuous' ? 'center' : h === 'right' ? 'right' : h === 'justify' || h === 'distributed' ? 'justify' : h === 'left' ? undefined : natural === 'left' ? undefined : natural
    return { runs, bg: xf.fill || undefined, align }
  }

  read () {
    const which = this.options.sheets || 'all'
    let list = this.sheets().filter((s) => !s.hidden)
    if (which === 'active') list = list.filter((s) => s.active).concat(list).slice(0, 1)
    const out = []
    const warned = new Set()
    for (const s of list) {
      const table = this.table(s.path, (what) => {
        if (warned.has(what)) return
        warned.add(what)
        if (this.options.onWarning) this.options.onWarning(what === 'rows' ? 'The sheet has more rows than can be pasted; the first ones were kept.' : 'The sheet has more columns than can be pasted; the first ones were kept.')
      })
      if (!table) continue
      out.push({ name: s.name, table })
      if (which !== 'all') break
    }
    const blocks = []
    for (const s of out) {
      if (out.length > 1) blocks.push({ t: 'h', level: 2, runs: [{ text: s.name }] })
      blocks.push(s.table)
    }
    return blocks
  }
}

// The text of every cell that shows some, by sheet name and cell name
// ({ Sheet1: { A1: 'Total', B1: '1,234.50' } }), hidden rows and columns
// included. For checking this reader against others.
export function xlsxCells (data, options = {}) {
  const wb = new Workbook(new Package(data), options)
  const out = {}
  const letters = (n) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s }
  for (const sheet of wb.sheets()) {
    if (sheet.hidden) continue
    const cells = {}
    let rowAt = 0
    for (const row of kids(kid(wb.pkg.xml(sheet.path), 'sheetData'), 'row')) {
      if (wb.full) break
      rowAt = parseInt(attr(row, 'r'), 10) || rowAt + 1
      if (rowAt > ROWS) break
      let colAt = 0
      for (const c of kids(row, 'c')) {
        const ref = cellRef(attr(c, 'r'))
        colAt = ref ? ref.c : colAt + 1
        if (colAt > COLS) break
        const cell = wb.cell(c)
        const text = cell ? cell.runs.map((r) => r.br ? '\n' : r.text).join('') : ''
        if (text) cells[letters(colAt) + rowAt] = text
      }
    }
    out[sheet.name] = cells
  }
  return out
}

// The blocks of an .xlsx file given as an ArrayBuffer or a Uint8Array.
// Options: `sheets` ('all', 'first' or 'active'), `maxCells`, `onWarning`.
export function xlsxToModel (data, options = {}) {
  return new Workbook(new Package(data), options).read()
}

export function xlsxToHTML (data, options = {}) {
  return toHTML(xlsxToModel(data, options), options)
}

export { OfficeFileError }
