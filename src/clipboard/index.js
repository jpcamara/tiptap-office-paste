// Content copied in Word or Excel, as the clean HTML an editor wants.
//
// What these programs put on the clipboard is a whole HTML document made for
// showing the content the way it looked: a style sheet, a class on every
// paragraph, Office's own elements and properties, list items as plain
// paragraphs with the bullet typed out as text, pictures named by files on
// the other one's disk. This reads it for what it means (paragraphs, headings,
// lists, tables, bold and the like, links, pictures) and writes that and
// nothing else.

import { declarations, sheet } from './css.js'
import { rtfPictures } from './rtf.js'
import { toHTML, toInlineHTML } from '../model.js'
import { isSymbolFont, symbolText } from '../symbols.js'

// Which program some HTML from the clipboard came from: 'word', 'excel',
// 'office' (another of them, or one of the web versions), or null.
export function officeSource (html) {
  if (!html) return null
  const head = html.slice(0, 6000)
  if (/<meta\s[^>]*content=["']?Excel\.Sheet/i.test(head) || /xmlns:x=["']urn:schemas-microsoft-com:office:excel/i.test(head)) return 'excel'
  if (/<meta\s[^>]*content=["']?(Word\.Document|Microsoft Word)/i.test(head) || /xmlns:w=["']urn:schemas-microsoft-com:office:word/i.test(head)) return 'word'
  if (/urn:schemas-microsoft-com:office|<meta\s[^>]*content=["']?(Microsoft |PowerPoint\.|OneNote\.)/i.test(head)) return 'office'
  if (/class=["']?Mso[A-Z]|mso-list:\s*l\d|<o:p>/.test(html)) return 'word'
  // Word and Excel in the browser.
  if (/class=["'][^"']*\b(?:OutlineElement|TextRun|NormalTextRun|ListContainerWrapper|TableCellContent)\b/.test(html)) return 'office'
  if (/<google-sheets-html-origin|\sdata-sheets-(?:value|root|userformat|formula)=/i.test(head)) return 'google-sheets'
  if (/\sid=["']?docs-internal-guid-/i.test(head)) return 'google-docs'
  if (/<meta\s[^>]*content=["']?(?:LibreOffice|OpenOffice|Apache OpenOffice|NeoOffice)/i.test(head)) return 'libreoffice'
  // Pages, Numbers, Notes, TextEdit and Mail on a Mac.
  if (/<meta\s[^>]*content=["']?Cocoa HTML Writer/i.test(head)) return 'apple'
  return null
}
export const isOfficeHTML = (html) => officeSource(html) !== null

const BLOCKS = new Set(['p', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'li', 'table', 'thead', 'tbody', 'tfoot', 'tr', 'td', 'th', 'caption', 'blockquote', 'pre', 'hr', 'center', 'section', 'article', 'header', 'footer', 'main', 'aside', 'nav', 'dl', 'dt', 'dd', 'address', 'figure', 'figcaption', 'form', 'fieldset', 'body'])
const SKIP = new Set(['script', 'style', 'head', 'meta', 'link', 'title', 'base', 'xml', 'object', 'embed', 'iframe', 'frame', 'frameset', 'noscript', 'template', 'svg', 'math', 'canvas', 'video', 'audio', 'select', 'textarea', 'button', 'input', 'colgroup', 'col', 'del'])

// Where the blocks of a container go. Text that stands in a container with no
// paragraph around it gets one.
class Sink {
  constructor () { this.blocks = []; this.cur = null; this.state = null }
  open (block) { this.blocks.push(block); this.cur = block; this.state = { space: true, fields: [], marker: false, markerText: '' } }
  close () { this.cur = null }
  runs (marks) {
    if (!this.cur) this.open({ t: 'p', runs: [], align: marks.align })
    return this.cur.runs
  }
}

function styleOf (el, ctx) {
  let s = ctx.styles.get(el)
  if (s) return s
  s = {}
  const cls = el.getAttribute('class')
  if (cls && ctx.classes.size) {
    for (const c of cls.split(/\s+/)) {
      const d = ctx.classes.get(c.toLowerCase())
      if (d) Object.assign(s, d)
    }
  }
  const own = el.getAttribute('style')
  if (own) Object.assign(s, declarations(own))
  ctx.styles.set(el, s)
  return s
}

const hidden = (st) => /^none$/i.test(st.display || '') || /^all$/i.test(st['mso-hide'] || '') || /^hidden$/i.test(st.visibility || '')
const points = (v) => {
  const m = /^([\d.]+)\s*(pt|px)$/i.exec(v || '')
  return m ? (m[2].toLowerCase() === 'px' ? +m[1] * 0.75 : +m[1]) : undefined
}
const pixels = (v) => {
  const m = /^([\d.]+)\s*(pt|px|in|cm)?$/i.exec(v || '')
  if (!m) return undefined
  const unit = (m[2] || 'px').toLowerCase()
  return Math.round(+m[1] * (unit === 'pt' ? 4 / 3 : unit === 'in' ? 96 : unit === 'cm' ? 96 / 2.54 : 1))
}
const alignOf = (el, st) => {
  const a = (st['text-align'] || el.getAttribute('align') || '').toLowerCase()
  return a === 'center' || a === 'right' || a === 'justify' || a === 'left' ? a : a === 'end' ? 'right' : undefined
}

// The marks an element gives the text inside it, on top of those it is in.
function marksOf (el, tag, st, marks) {
  let m = marks
  const set = (k, v) => { if (m[k] !== v) { if (m === marks) m = { ...marks }; m[k] = v } }
  if (tag === 'b' || tag === 'strong') set('b', true)
  else if (tag === 'i' || tag === 'em') set('i', true)
  else if (tag === 'u' || tag === 'ins') set('u', true)
  else if (tag === 's' || tag === 'strike') set('s', true)
  else if (tag === 'sup') set('va', 'sup')
  else if (tag === 'sub') set('va', 'sub')
  else if (tag === 'mark') set('bg', '#ffff00')
  else if (tag === 'font') {
    if (el.getAttribute('color')) set('color', el.getAttribute('color'))
    if (el.getAttribute('face')) set('font', el.getAttribute('face').split(',')[0].replace(/["']/g, '').trim())
  } else if (tag === 'center') set('align', 'center')
  let v
  if ((v = st['font-weight'])) set('b', /^bold/i.test(v) || parseInt(v, 10) >= 600)
  if ((v = st['font-style'])) set('i', /italic|oblique/i.test(v))
  if ((v = st['text-decoration'] || st['text-decoration-line'])) {
    if (/\bnone\b/i.test(v)) { set('u', false); set('s', false) } else {
      if (/underline/i.test(v)) set('u', true)
      if (/line-through/i.test(v)) set('s', true)
    }
  }
  if ((v = st['vertical-align'])) { if (/^super/i.test(v)) set('va', 'sup'); else if (/^sub/i.test(v)) set('va', 'sub'); else if (/^baseline/i.test(v)) set('va', undefined) }
  if ((v = st.color)) set('color', v)
  // (The size and the family in one, as Apple's programs write them.)
  if ((v = st.font)) { const f = /(\d+(?:\.\d+)?(?:pt|px))(?:\/\S+)?\s+(.+)$/i.exec(v); if (f) { if (points(f[1])) set('size', points(f[1])); set('font', f[2].split(',')[0].replace(/["']/g, '').trim()) } }
  if ((v = st['font-size']) && points(v)) set('size', points(v))
  if ((v = st['font-family'])) set('font', v.split(',')[0].replace(/["']/g, '').trim())
  if ((v = st['text-transform'])) set('upper', /uppercase/i.test(v))
  if ((v = el.getAttribute('dir') || st.direction) && BLOCKS.has(tag)) set('dir', /^rtl$/i.test(v) ? 'rtl' : undefined)
  if (!BLOCKS.has(tag)) {
    // A background on text is a highlight; on a block it is the block's.
    if ((v = st['mso-highlight'] || st['background-color'] || st.background)) set('bg', v.split(/\s+(?![^(]*\))/)[0])
  } else if (tag === 'td' || tag === 'th' || tag === 'p' || /^h\d$/.test(tag)) {
    const a = alignOf(el, st)
    if (a) set('align', a)
  } else if (st['text-align']) set('align', alignOf(el, st))
  return m
}

function text (node, marks, ctx, sink) {
  const state = sink.cur ? sink.state : null
  let data = node.data
  if (state && state.marker) { state.markerText += data; return }
  if (state && state.fields.includes('code')) return
  data = data.replace(/[ \t\r\n\f]+/g, ' ')
  if (!sink.cur && data === ' ') return
  const runs = sink.runs(marks)
  const st = sink.state
  if (st.space && data[0] === ' ') data = data.slice(1)
  if (!data) return
  st.space = data[data.length - 1] === ' '
  // Text in a symbol font is written as the characters it looks like.
  if (isSymbolFont(marks.font)) {
    data = symbolText(data, marks.font)
    if (data) runs.push({ ...marks, font: undefined, text: data })
    return
  }
  runs.push({ ...marks, text: marks.upper ? data.toUpperCase() : data })
}

// Text that is kept as it is: spaces that Word marked as meant.
function hard (data, marks, sink) {
  sink.runs(marks).push({ ...marks, text: data })
  sink.state.space = true
}

function addPicture (src, alt, width, height, marks, ctx, sink) {
  src = (src || '').trim()
  // (Safari hands Word's pictures over as addresses of its own, blob:, which
  // are kept for whoever can fetch them.)
  if (!/^(https?:|data:|blob:)/i.test(src)) {
    // A file on the disk of whoever copied: the RTF has it.
    const p = ctx.pictures[ctx.picture++]
    if (!p) return
    src = 'data:' + p.type + ';base64,' + p.base64
    width = width || p.width
    height = height || p.height
  }
  sink.runs(marks).push({ img: { src, alt: alt || undefined, width, height }, href: marks.href })
  sink.state.space = false
}

function picture (el, st, marks, ctx, sink) {
  addPicture(el.getAttribute('src'), el.getAttribute('alt'), +el.getAttribute('width') || pixels(st.width), +el.getAttribute('height') || pixels(st.height), marks, ctx, sink)
}

// A picture Word wrote in its own drawing language and nothing else (most
// often it writes an img beside it, and this inside a comment).
function drawing (el, marks, ctx, sink) {
  for (const data of Array.from(el.getElementsByTagName('v:imagedata'))) {
    const st = declarations(data.parentNode.getAttribute && data.parentNode.getAttribute('style'))
    addPicture(data.getAttribute('src'), data.getAttribute('o:title') || data.parentNode.getAttribute('alt'), pixels(st.width), pixels(st.height), marks, ctx, sink)
  }
}

const ROMAN = { i: 1, v: 5, x: 10, l: 50, c: 100, d: 500, m: 1000 }
function roman (s) {
  let n = 0
  for (let i = 0; i < s.length; i++) {
    const a = ROMAN[s[i]]; const b = ROMAN[s[i + 1]] || 0
    n += a < b ? -a : a
  }
  return n
}
// The number a list marker stands for ('3.', 'c)', 'iv.', '2.1.4').
function markerNumber (marker, kind) {
  const m = /([0-9]+|[a-z]+)[.)\]]?\s*$/i.exec(marker.replace(/\u00a0/g, ' ').trim())
  if (!m) return undefined
  if (/^\d+$/.test(m[1])) return +m[1]
  const s = m[1].toLowerCase()
  if (kind === 'i' || kind === 'I') return /^[ivxlcdm]+$/.test(s) ? roman(s) : undefined
  if (kind === 'a' || kind === 'A') return s.length === 1 ? s.charCodeAt(0) - 96 : undefined
  return undefined
}

const FORMATS = { 'alpha-lower': 'a', 'alpha-upper': 'A', 'roman-lower': 'i', 'roman-upper': 'I' }
// What list a paragraph with mso-list belongs to, or null.
function listOf (st, markerText, ctx) {
  const m = /\b(l\d+)\s+level(\d+)(?:\s+(lfo\d+))?/i.exec(st['mso-list'] || '')
  if (!m) return null
  const def = ctx.lists.get((m[1] + ':level' + m[2]).toLowerCase())
  const marker = markerText.replace(/\u00a0/g, ' ').trim()
  let ordered, kind
  if (def) {
    const f = (def['mso-level-number-format'] || 'arabic').toLowerCase()
    if (f === 'none' && !marker) return null
    ordered = f !== 'bullet' && f !== 'image' && f !== 'none'
    kind = FORMATS[f]
  } else {
    ordered = /^\(?(\d+|[a-z]{1,4})[.)]?([\d.]*)$/i.test(marker) && !/^[o\-–—]$/i.test(marker)
    if (ordered && /^\(?[ivx]+[.)]$/.test(marker)) kind = 'i'
    else if (ordered && /^\(?[IVX]+[.)]$/.test(marker)) kind = 'I'
    else if (ordered && /^\(?[a-z][.)]$/.test(marker)) kind = 'a'
    else if (ordered && /^\(?[A-Z][.)]$/.test(marker)) kind = 'A'
  }
  let start
  if (ordered) start = markerNumber(marker, kind) || +(def && def['mso-level-start-at']) || 1
  return { id: (m[1] + ' ' + (m[3] || '')).toLowerCase(), level: Math.max(0, +m[2] - 1), ordered, kind, start, marker, bullet: ordered ? undefined : bulletOf(marker || (def && def['mso-level-text']) || '') }
}

// Which of the three bullets HTML has a marker is closest to. Word's are
// characters of its symbol fonts.
function bulletOf (marker) {
  const c = marker.replace(/["\s\u00a0]/g, '')
  if (/^(o|\u25cb|\u25e6|\\?f06f)$/i.test(c)) return 'circle'
  if (/^(\u00a7|\u25aa|\u25a0|\u25ab|\uf0a7|\\?f0a7)$/i.test(c)) return 'square'
  if (/^(\u00b7|\u2022|\u25cf|\uf0b7|\\?f0b7)$/i.test(c)) return 'disc'
  return undefined
}
const LIST_STYLES = { disc: 'disc', circle: 'circle', square: 'square' }
// How far in a paragraph stands, how far apart its lines are, which way its
// text runs.
function layout (block, el, st) {
  const indent = pixels(st['margin-left'])
  if (indent > 0) block.indent = indent
  const lh = /^(\d+(?:\.\d+)?)(%?)$/.exec(st['line-height'] || '')
  if (lh) block.lineHeight = lh[2] ? +lh[1] / 100 : +lh[1]
  if (/^rtl$/i.test(el.getAttribute('dir') || st.direction || '')) block.dir = 'rtl'
}

function paragraph (el, tag, st, marks, ctx, sink) {
  sink.close()
  const cls = el.getAttribute('class') || ''
  // Headings 7 to 9 have no element in HTML; Word writes them as paragraphs.
  const h = /^h([1-6])$/.exec(tag) || (/^MsoHeading[7-9]$/i.test(cls) ? [0, 6] : null)
  const title = !h && /^MsoTitle/i.test(cls)
  const quote = !h && /^Mso(Intense)?Quote/i.test(cls)
  // What a heading or a quote looks like comes with being one.
  const own = h || title || quote ? declarations(el.getAttribute('style')) : st
  const m = marksOf(el, tag, own, marks)
  const block = h || title ? { t: 'h', level: h ? +h[1] : 1, runs: [] } : { t: 'p', runs: [] }
  block.align = alignOf(el, own) || marks.align
  if (marks.dir) block.dir = marks.dir
  const before = sink.blocks[sink.blocks.length - 1]
  sink.open(block)
  children(el, m, ctx, sink)
  const state = sink.state
  sink.close()
  const list = listOf(st, state.markerText, ctx)
  layout(block, el, list ? {} : own)
  if (list && block.t === 'p') block.list = list
  else if (list && list.ordered && list.marker) block.runs.unshift({ text: list.marker + ' ' })
  else if (!list && block.t === 'p' && /^MsoListParagraph/i.test(cls) && before && before.t === 'p' && (before.list || before.cont)) block.cont = true
  if (quote) {
    sink.blocks.pop()
    const last = sink.blocks[sink.blocks.length - 1]
    if (last && last.t === 'quote' && last.word) last.blocks.push(block)
    else sink.blocks.push({ t: 'quote', word: true, blocks: [block] })
  }
}

function table (el, marks, ctx) {
  const rows = []
  const inherited = { ...marks, href: undefined, align: undefined }
  const row = (tr, head) => {
    const cells = []
    for (const td of tr.children) {
      const tag = td.localName
      if (tag !== 'td' && tag !== 'th') continue
      const st = styleOf(td, ctx)
      if (hidden(st)) continue
      const m = marksOf(td, tag, st, inherited)
      const inner = new Sink()
      children(td, m, ctx, inner)
      let colspan = Math.max(1, parseInt(td.getAttribute('colspan'), 10) || 1)
      const rowspan = Math.max(1, parseInt(td.getAttribute('rowspan'), 10) || 1)
      // Excel gives a cell whose text runs over its empty neighbours a
      // colspan it does not mean.
      let extra = 0
      if (/colspan/i.test(st['mso-ignore'] || '')) { extra = colspan - 1; colspan = 1 }
      const bg = (st['background-color'] || st.background || td.getAttribute('bgcolor') || '').split(/\s+(?![^(]*\))/)[0] || undefined
      cells.push({ header: tag === 'th' || head, colspan, rowspan, bg, blocks: inner.blocks })
      for (let i = 0; i < extra; i++) cells.push({ header: tag === 'th' || head, colspan: 1, rowspan: 1, blocks: [] })
    }
    rows.push({ cells })
  }
  const visit = (parent, head) => {
    for (const child of parent.children) {
      const tag = child.localName
      if (tag === 'tr') row(child, head)
      else if (tag === 'thead') visit(child, true)
      else if (tag === 'tbody' || tag === 'tfoot') visit(child, false)
    }
  }
  visit(el, false)
  // The widths of the columns: from the <col>s, or from a row whose cells
  // each fill one column.
  let widths = []
  for (const col of el.querySelectorAll(':scope > col, :scope > colgroup > col, :scope > colgroup:not(:has(col))')) {
    const w = pixels(col.getAttribute('width') || '') || pixels(styleOf(col, ctx).width)
    const span = Math.min(1000, Math.max(1, parseInt(col.getAttribute('span'), 10) || 1))
    for (let i = 0; i < span; i++) widths.push(w)
  }
  if (!widths.length) {
    for (const tr of el.rows || []) {
      const cells = Array.from(tr.cells)
      if (!cells.length || cells.some((c) => c.colSpan > 1)) continue
      widths = cells.map((c) => pixels(c.getAttribute('width') || '') || pixels(styleOf(c, ctx).width))
      break
    }
  }
  return { t: 'table', rows, widths: widths.length && widths.every((w) => w > 0) ? widths : undefined }
}

const TYPES = { 'lower-alpha': 'a', 'lower-latin': 'a', 'upper-alpha': 'A', 'upper-latin': 'A', 'lower-roman': 'i', 'upper-roman': 'I' }
const kindOf = (el, st) => { const type = el.getAttribute('type'); return /^[aAiI]$/.test(type || '') ? type : TYPES[(st['list-style-type'] || '').toLowerCase()] }

// A list whose items say themselves which list and level they are of: Word
// writes some items of a list as paragraphs and some as a list in a list, and
// Word in the browser writes a list of its own for every item. The items go
// out as paragraphs marked as items, to be gathered with their neighbours.
function flatList (el, tag, depth, marks, ctx, sink) {
  const st = styleOf(el, ctx)
  const ordered = tag === 'ol'
  const kind = ordered ? kindOf(el, st) : undefined
  const start = ordered ? parseInt(el.getAttribute('start'), 10) || 1 : undefined
  for (const child of Array.from(el.children)) {
    const name = child.localName
    if (name === 'ul' || name === 'ol') { flatList(child, name, depth + 1, marks, ctx, sink); continue }
    if (name !== 'li') continue
    const own = styleOf(child, ctx)
    if (hidden(own)) continue
    const inner = new Sink()
    children(child, marksOf(child, 'li', own, marks), ctx, inner)
    const web = child.hasAttribute('data-aria-level')
    const type = (own['list-style-type'] || st['list-style-type'] || '').toLowerCase()
    const item = listOf(own, '', ctx) || {
      id: web ? 'web ' + (child.getAttribute('data-listid') || '') : 'list',
      level: web ? Math.max(0, (parseInt(child.getAttribute('data-aria-level'), 10) || 1) - 1) : depth,
      ordered,
      kind: ordered ? kind || TYPES[type] : undefined,
      start,
      bullet: ordered ? undefined : LIST_STYLES[type]
    }
    if (child.getAttribute('role') === 'checkbox') item.checked = child.getAttribute('aria-checked') === 'true'
    let first = true
    for (const b of inner.blocks) {
      if (b.t === 'p' && !b.list && first) { b.list = item; first = false } else if (b.t === 'p' && !b.list) b.cont = true
      sink.blocks.push(b)
    }
    if (first) sink.blocks.push({ t: 'p', runs: [], list: item })
  }
}

function list (el, tag, st, marks, ctx, sink) {
  sink.close()
  // Lists whose items say their level themselves, and lists with a list
  // straight inside them (Google Docs writes them so), go item by item.
  if (el.querySelector('li[data-aria-level], li[style*="mso-list"], :scope > ul, :scope > ol')) return flatList(el, tag, 0, marks, ctx, sink)
  const ordered = tag === 'ol'
  const first = el.querySelector(':scope > li')
  const type = (st['list-style-type'] || (first && styleOf(first, ctx)['list-style-type']) || '').toLowerCase()
  const block = { t: 'list', ordered, kind: ordered ? kindOf(el, st) || TYPES[type] : undefined, start: ordered ? parseInt(el.getAttribute('start'), 10) || 1 : undefined, marker: ordered ? undefined : LIST_STYLES[type], items: [] }
  for (const child of Array.from(el.children)) {
    const inner = new Sink()
    if (child.localName === 'li') {
      children(child, marksOf(child, 'li', styleOf(child, ctx), marks), ctx, inner)
      if (child.getAttribute('role') === 'checkbox') { inner.blocks.checked = child.getAttribute('aria-checked') === 'true'; block.task = true }
      block.items.push(inner.blocks)
    } else {
      // A list straight inside a list belongs to the item before it.
      node(child, marks, ctx, inner)
      if (block.items.length) block.items[block.items.length - 1].push(...inner.blocks)
      else if (inner.blocks.length) block.items.push(inner.blocks)
    }
  }
  if (block.items.length) sink.blocks.push(block)
}

function comment (data, sink) {
  if (!sink.cur) return
  if (/^\[if !supportLists\]/i.test(data)) sink.state.marker = true
  else if (/^\[endif\]/i.test(data)) sink.state.marker = false
}

function children (parent, marks, ctx, sink) {
  for (let n = parent.firstChild; n; n = n.nextSibling) node(n, marks, ctx, sink)
}

function node (n, marks, ctx, sink) {
  if (n.nodeType === 3) return text(n, marks, ctx, sink)
  if (n.nodeType === 8) return comment(n.data, sink)
  if (n.nodeType !== 1) return
  const tag = n.localName.toLowerCase()
  // Office's own elements hold drawings and settings; a content control
  // (w:sdt) holds text.
  if (tag === 'v:shape' || tag === 'v:group' || tag === 'v:rect' || tag === 'v:imagedata') return drawing(tag === 'v:imagedata' ? n.parentNode : n, marks, ctx, sink)
  if (SKIP.has(tag) || (/^(v|w|x|m):/.test(tag) && tag !== 'w:sdt')) return
  const st = styleOf(n, ctx)
  if (hidden(st)) return
  const special = (st['mso-element'] || '').toLowerCase()
  if (special === 'comment-list' || /comment/i.test(st['mso-special-character'] || '') || /^msocom/i.test(n.getAttribute('class') || '')) return
  if (special.startsWith('field-') && sink.cur) {
    const fields = sink.state.fields
    if (special === 'field-begin') fields.push('code')
    else if (special === 'field-separator' && fields.length) fields[fields.length - 1] = 'result'
    else if (special === 'field-end') fields.pop()
    return
  }
  if (/vglayout/i.test(st['mso-ignore'] || '')) {
    // A table Word makes to put a picture or a shape in its place on the
    // page. Only the pictures in it are content.
    for (const img of n.querySelectorAll('img')) picture(img, styleOf(img, ctx), marks, ctx, sink)
    return
  }
  if (/^ignore$/i.test(st['mso-list'] || '')) {
    if (sink.cur) sink.state.markerText += n.textContent
    return
  }
  switch (tag) {
    case 'p': case 'h1': case 'h2': case 'h3': case 'h4': case 'h5': case 'h6':
      return paragraph(n, tag, st, marks, ctx, sink)
    case 'table': {
      const t = table(n, marks, ctx)
      // A table with no borders, no room in its cells and no text is one
      // Word made to put pictures in their place on the page.
      const texts = (blocks) => blocks.some((b) => b.t === 'table' || b.t === 'list' || (b.runs && b.runs.some((r) => r.text && r.text.trim())))
      if (n.getAttribute('cellpadding') === '0' && n.getAttribute('cellspacing') === '0' && !n.hasAttribute('border') && !/^Mso/i.test(n.getAttribute('class') || '') && !t.rows.some((r) => r.cells.some((c) => texts(c.blocks)))) {
        for (const img of n.querySelectorAll('img')) picture(img, styleOf(img, ctx), marks, ctx, sink)
        return
      }
      sink.close()
      sink.blocks.push(t)
      return
    }
    case 'ul': case 'ol':
      return list(n, tag, st, marks, ctx, sink)
    case 'blockquote': {
      sink.close()
      const inner = new Sink()
      children(n, marks, ctx, inner)
      sink.blocks.push({ t: 'quote', blocks: inner.blocks })
      return
    }
    case 'hr':
      sink.close()
      sink.blocks.push({ t: 'hr' })
      return
    case 'pre':
      sink.close()
      sink.blocks.push({ t: 'pre', text: n.textContent.replace(/\r\n?/g, '\n').replace(/^\n|\n$/g, '') })
      return
    case 'br':
      // A page break is not a line break.
      if (st['page-break-before'] || st['break-before'] || /page-break/i.test(st['mso-special-character'] || '')) return
      if (sink.cur && sink.state.marker) return
      sink.runs(marks).push({ br: true })
      sink.state.space = true
      return
    case 'img':
      // (Not the picture of a box that stands for one to tick.)
      if (n.getAttribute('role') === 'checkbox') return
      return picture(n, st, marks, ctx, sink)
  }
  // A footnote: where it is named in the text there is its number, and the
  // notes themselves are a list at the end.
  if (st['mso-footnote-id'] || st['mso-endnote-id']) {
    if (ctx.inNote) return
    const number = n.textContent.replace(/[^\p{L}\p{N}*]/gu, '')
    if (number) { sink.runs(marks).push({ text: number, va: 'sup' }); sink.state.space = false }
    return
  }
  if (special === 'footnote-list' || special === 'endnote-list') {
    sink.close()
    const items = []
    ctx.inNote = true
    for (const note of n.querySelectorAll('div')) {
      if (!/^(footnote|endnote)$/i.test(styleOf(note, ctx)['mso-element'] || '')) continue
      const inner = new Sink()
      children(note, marks, ctx, inner)
      items.push(inner.blocks.length ? inner.blocks : [{ t: 'p', runs: [] }])
    }
    ctx.inNote = false
    if (items.length) sink.blocks.push({ t: 'hr' }, { t: 'list', ordered: true, start: 1, kind: special === 'endnote-list' ? 'i' : undefined, items })
    return
  }
  if (BLOCKS.has(tag)) {
    sink.close()
    const from = sink.blocks.length
    children(n, marksOf(n, tag, st, marks), ctx, sink)
    sink.close()
    // An empty paragraph with a line under or over it is a rule across the
    // page. Word writes the line as the border of a block around it.
    if (special === 'para-border-div' && sink.blocks.length > from && sink.blocks.slice(from).every((b) => b.t === 'p' && !b.list && !b.runs.some((r) => r.img || (r.text && r.text.replace(/\u00a0/g, ' ').trim())))) {
      const line = (v) => !!v && !/^(none|0)/i.test(v)
      if ((line(st['border-bottom']) || line(st['border-top'])) && !line(st.border) && !line(st['border-left']) && !line(st['border-right'])) sink.blocks.splice(from, sink.blocks.length - from, { t: 'hr' })
    }
    return
  }
  let m = marksOf(n, tag, st, marks)
  if (tag === 'a') {
    const href = (n.getAttribute('href') || '').trim()
    if (href && !/^(#|file:)/i.test(href)) m = { ...m, href }
  }
  if (sink.cur && !sink.state.marker && !sink.state.fields.includes('code')) {
    const tabs = parseInt(st['mso-tab-count'], 10)
    if (tabs > 0) return hard('\t'.repeat(Math.min(tabs, 20)), m, sink)
    if (/^yes$/i.test(st['mso-spacerun'] || '') && !n.firstElementChild) {
      // Each character in it is one space of the document: Word writes
      // them as no-break spaces with an ordinary one where a line may end.
      const count = n.textContent.replace(/\r\n/g, '\n').length
      if (count) hard(' '.repeat(Math.min(count, 200)), m, sink)
      return
    }
  }
  children(n, m, ctx, sink)
}

// A table of one cell is that cell's content.
function oneCell (blocks) {
  const real = blocks.filter((b) => !(b.t === 'p' && !b.runs.length))
  if (real.length === 1 && real[0].t === 'table' && real[0].rows.length === 1 && real[0].rows[0].cells.length === 1) return real[0].rows[0].cells[0].blocks
  return blocks
}

// The blocks (see ../model.js) of some HTML copied in Word or Excel. `rtf` is
// the RTF from the same clipboard, which has the pictures.
export function officeToModel (html, options = {}) {
  const doc = new DOMParser().parseFromString(html, 'text/html')
  let css = ''
  for (const s of doc.querySelectorAll('style')) css += s.textContent + '\n'
  const { classes, lists } = sheet(css)
  let pictures = []
  if (options.images !== false && options.rtf) { try { pictures = rtfPictures(options.rtf) } catch (e) {} }
  const ctx = { classes, lists, pictures, picture: 0, styles: new WeakMap() }
  const sink = new Sink()
  children(doc.body, {}, ctx, sink)
  // One cell of a sheet is its text, not a table.
  return /^(excel|google-sheets|libreoffice)$/.test(officeSource(html)) ? oneCell(sink.blocks) : sink.blocks
}

// The same as HTML. Options: `rtf`, `styles` (which of 'color', 'highlight',
// 'align', 'fontSize', 'fontFamily', 'cellBackground' to keep; the first
// three by default), `images` (false leaves pictures out).
export function officeToHTML (html, options = {}) {
  return toHTML(officeToModel(html, options), options)
}

export { toHTML, toInlineHTML, rtfPictures }
