// What every reader in this package produces, and the one writer that turns it
// into HTML for the editor.
//
// A document is a list of blocks:
//   { t: 'p', runs, align, list, cont }     a paragraph; `list` marks it as an
//                                           item ({ id, level, ordered, kind,
//                                           start }), `cont` as a further
//                                           paragraph of the item before it
//   { t: 'h', level, runs, align }
//   { t: 'list', ordered, kind, start, items: [blocks] }
//   { t: 'table', rows: [{ cells: [{ header, colspan, rowspan, bg, blocks }] }] }
//   { t: 'quote', blocks }
//   { t: 'pre', text }                      text kept as it is written
//   { t: 'hr' }
// A paragraph or heading can also say `indent` (pixels), `lineHeight` (as a
// multiple) and `dir: 'rtl'`; a list item `bullet` ('disc', 'circle',
// 'square') or `checked` (it is a thing to tick off); a table `widths` (the
// pixels of each column).
// and a run is one of
//   { text, b, i, u, s, va: 'sup' | 'sub', color, bg, size, font, href }
//   { img: { src, alt, width, height }, href }
//   { br: true }
//
// The writer only ever writes the tags and attributes named in this file, with
// text and attribute values escaped and addresses checked, so what a document
// says can not become markup.

export const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
export const escAttr = (s) => esc(s).replace(/"/g, '&quot;')

const LINK = /^(https?:|mailto:|tel:|ftp:)/i
const PICTURE = /^(https?:|data:image\/(png|jpe?g|gif|webp|bmp);base64,[a-z0-9+/=\s]*$)/i
// Control characters and spaces a browser skips inside a scheme.
// eslint-disable-next-line no-control-regex
const tidyUrl = (url) => String(url == null ? '' : url).replace(/[\u0000-\u0020\u007f-\u009f\u200b\u2028\u2029\ufeff]/g, (c) => c === ' ' ? '%20' : '').trim()
export const safeLink = (url) => { const u = tidyUrl(url); return LINK.test(u) ? u : null }
export const safePicture = (url) => { const u = tidyUrl(url); return PICTURE.test(u) ? u : null }

// A colour as #rrggbb, or null. `value` is six or eight hex digits (as the
// files have them, the eight with alpha first) or anything CSS takes.
const NAMES = { black: '000000', white: 'ffffff', red: 'ff0000', lime: '00ff00', green: '008000', blue: '0000ff', yellow: 'ffff00', aqua: '00ffff', cyan: '00ffff', fuchsia: 'ff00ff', magenta: 'ff00ff', silver: 'c0c0c0', gray: '808080', grey: '808080', maroon: '800000', olive: '808000', navy: '000080', purple: '800080', teal: '008080', orange: 'ffa500' }
let canvas
const cssColors = new Map()
export function color (value) {
  if (value == null) return null
  let v = String(value).trim().toLowerCase()
  if (!v || v === 'auto' || v === 'windowtext' || v === 'window' || v === 'transparent' || v === 'inherit' || v === 'initial' || v === 'none' || v === 'currentcolor') return null
  let m
  if ((m = /^#?([0-9a-f]{6})$/.exec(v))) return '#' + m[1]
  if ((m = /^#?[0-9a-f]{2}([0-9a-f]{6})$/.exec(v))) return '#' + m[1]
  if ((m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(v))) return '#' + m[1] + m[1] + m[2] + m[2] + m[3] + m[3]
  if (NAMES[v]) return '#' + NAMES[v]
  if ((m = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)\s*(?:[,/]\s*([\d.]+%?)\s*)?\)$/.exec(v))) {
    if (m[4] !== undefined && parseFloat(m[4]) === 0) return null
    return '#' + [m[1], m[2], m[3]].map((n) => Math.min(255, +n).toString(16).padStart(2, '0')).join('')
  }
  if (!/^[a-z]+$/.test(v) && !/^(hsl|hwb|lab|lch|oklab|oklch|color)\(/.test(v)) return null
  // Any other colour CSS knows: a canvas gives it back as #rrggbb.
  if (cssColors.has(v)) return cssColors.get(v)
  let out = null
  try {
    if (canvas === undefined) canvas = typeof document !== 'undefined' ? document.createElement('canvas').getContext('2d') : null
    if (canvas) {
      canvas.fillStyle = '#010203'
      canvas.fillStyle = v
      const got = canvas.fillStyle
      if (/^#[0-9a-f]{6}$/.test(got) && got !== '#010203') out = got
    }
  } catch (e) {}
  cssColors.set(v, out)
  return out
}

// The looks of a document that can be kept. By default the ones that are part
// of what the text says; 'keep' keeps them all and 'clean' none, so that only
// the structure and bold, italic and the like remain.
export const STYLES = ['color', 'highlight', 'align', 'direction', 'fontSize', 'fontFamily', 'cellBackground', 'columnWidth', 'indent', 'lineHeight', 'listStyle']
const KEEP = ['color', 'highlight', 'align', 'direction']
export const settings = (options = {}) => {
  const given = options.styles
  const styles = new Set(given === 'keep' ? STYLES : given === 'clean' ? [] : Array.isArray(given) ? given : KEEP)
  // (`blobs` lets through pictures the browser holds for this page alone,
  // which Safari gives for Word's; the extension asks for them and puts what
  // they hold in their place.)
  const set = { images: options.images !== false, blobs: options.blobs === true }
  for (const name of STYLES) set[name] = styles.has(name)
  return set
}

const isSpace = (text) => /^[ \t\n\r\u00a0]*$/.test(text)
// (A picture that will not be written leaves nothing behind.)
const emptyRuns = (runs, set) => runs.every((r) => r.text !== undefined ? isSpace(r.text) : r.img ? !(set && set.images && safePicture(r.img.src)) : !!r.br)
const emptyBlock = (b, set) => (b.t === 'p' && !b.list && emptyRuns(b.runs, set))

// The marks of a run that the settings keep, as a string to compare runs by.
function look (run, set, heading) {
  const m = {}
  // A heading is bold as it is, and a link is underlined and coloured by the
  // editor: Word's own look for the two is not something the writer chose.
  if (run.b && !heading) m.b = 1
  if (run.i) m.i = 1
  if (run.u && !run.href) m.u = 1
  if (run.s) m.s = 1
  if (run.va === 'sup' || run.va === 'sub') m.va = run.va
  if (set.color && !run.href) { const c = color(run.color); if (c && c !== '#000000') m.color = c }
  if (set.highlight) { const c = color(run.bg); if (c && c !== '#ffffff') m.bg = c }
  if (set.fontSize && run.size > 0 && !heading) m.size = Math.round(run.size * 2) / 2
  // A font's name is letters, digits and spaces; nothing CSS reads as more.
  if (set.fontFamily && run.font) { const f = String(run.font).replace(/[^\p{L}\p{N} _.-]/gu, '').trim().slice(0, 100); if (f) m.font = f }
  return m
}

// Runs made ready to write: pictures checked, text joined where the marks are
// the same, spaces at the ends of the block taken off (HTML would drop them)
// and a row of spaces kept as one would see it.
function tidy (runs, set, heading) {
  const out = []
  for (const run of runs) {
    const href = safeLink(run.href) || undefined
    if (run.img) {
      const src = set.images && (safePicture(run.img.src) || (set.blobs && /^blob:https?:\/\/[^\s"'<>]+$/i.test(run.img.src) ? run.img.src : null))
      if (src) out.push({ img: { ...run.img, src }, href })
    } else if (run.br) {
      out.push({ br: true })
    } else if (run.text) {
      const m = look(run, set, heading)
      const key = JSON.stringify(m) + (href || '')
      const last = out[out.length - 1]
      if (last && last.key === key) last.text += run.text
      else out.push({ text: run.text, m, href, key })
    }
  }
  while (out.length && out[out.length - 1].br) out.pop()
  const first = out.find((r) => r.text !== undefined)
  if (first && out.indexOf(first) === 0) first.text = first.text.replace(/^[ \t\n\r]+/, '')
  const last = out[out.length - 1]
  // (A no-break space at the very end is the mark some writers put where a
  // paragraph ends.)
  if (last && last.text !== undefined) last.text = last.text.replace(/[ \t\n\r\u00a0]+$/, '')
  for (const r of out) {
    if (r.text === undefined) continue
    r.text = r.text.replace(/[\n\r]+/g, ' ').replace(/ {2,}/g, (s) => ' ' + '\u00a0'.repeat(s.length - 1))
  }
  const kept = out.filter((r) => r.text !== '')
  // Nothing but spaces is an empty paragraph.
  return kept.every((r) => r.text !== undefined && isSpace(r.text)) ? [] : kept
}

function writeRun (r) {
  if (r.br) return '<br>'
  if (r.img) {
    const i = r.img
    let html = '<img src="' + escAttr(i.src) + '"'
    if (i.alt) html += ' alt="' + escAttr(i.alt) + '"'
    if (i.width > 0) html += ' width="' + Math.round(i.width) + '"'
    if (i.height > 0) html += ' height="' + Math.round(i.height) + '"'
    return html + '>'
  }
  const m = r.m
  let html = esc(r.text)
  if (m.va) html = '<' + m.va + '>' + html + '</' + m.va + '>'
  if (m.s) html = '<s>' + html + '</s>'
  if (m.u) html = '<u>' + html + '</u>'
  if (m.i) html = '<em>' + html + '</em>'
  if (m.b) html = '<strong>' + html + '</strong>'
  if (m.bg) html = '<mark data-color="' + m.bg + '" style="background-color: ' + m.bg + '">' + html + '</mark>'
  const css = []
  if (m.color) css.push('color: ' + m.color)
  if (m.size) css.push('font-size: ' + m.size + 'pt')
  if (m.font) css.push('font-family: ' + (/^[a-z-]+$/i.test(m.font) ? m.font : "'" + m.font + "'"))
  if (css.length) html = '<span style="' + escAttr(css.join('; ')) + '">' + html + '</span>'
  return html
}

const writeRuns = (runs, set, heading) => writeTidy(tidy(runs, set, heading))

function writeTidy (list) {
  let html = ''
  for (let i = 0; i < list.length;) {
    const href = list[i].href
    let j = i
    let part = ''
    while (j < list.length && list[j].href === href) part += writeRun(list[j++])
    html += href ? '<a href="' + escAttr(href) + '">' + part + '</a>' : part
    i = j
  }
  return html
}

const ALIGN = { center: 'center', right: 'right', justify: 'justify' }
// The attributes of a paragraph or heading: how it is aligned, how far in it
// stands, how far apart its lines are, which way its text runs.
function blockAttrs (b, set) {
  const css = []
  if (set.align && ALIGN[b.align]) css.push('text-align: ' + ALIGN[b.align])
  if (set.indent && b.indent >= 8 && b.indent <= 2000) css.push('margin-left: ' + Math.round(b.indent) + 'px')
  if (set.lineHeight && b.lineHeight >= 0.5 && b.lineHeight <= 5 && Math.abs(b.lineHeight - 1) > 0.005) css.push('line-height: ' + Math.round(b.lineHeight * 100) / 100)
  return (set.direction && b.dir === 'rtl' ? ' dir="rtl"' : '') + (css.length ? ' style="' + css.join('; ') + '"' : '')
}
const KINDS = { a: 'a', A: 'A', i: 'i', I: 'I' }
const MARKERS = { disc: 'disc', circle: 'circle', square: 'square' }
const plain = (b) => ({ t: 'p', runs: b.runs, align: b.align, dir: b.dir, lineHeight: b.lineHeight })

// Paragraphs marked as list items, gathered into lists. An item can be one
// level deeper than the item before it and no more: a level that is skipped
// has no item to hang from.
export function nestLists (blocks) {
  const out = []
  let open = []   // the lists open now, outermost first: { list, id }
  for (const b of blocks) {
    if (b.t === 'p' && b.cont && open.length && !b.list) {
      const list = open[open.length - 1].list
      list.items[list.items.length - 1].push(plain(b))
      continue
    }
    if (!(b.t === 'p' && b.list)) { open = []; out.push(b); continue }
    const want = Math.max(0, Math.min(b.list.level | 0, open.length))
    open.length = Math.min(open.length, want + 1)
    const at = open[want]
    const task = typeof b.list.checked === 'boolean'
    if (at && (at.list.ordered !== !!b.list.ordered || at.id !== b.list.id || at.list.kind !== (b.list.kind || undefined) || !!at.list.task !== task)) {
      // Another list starts at this level.
      open.length = want
    }
    if (!open[want]) {
      const list = { t: 'list', ordered: !!b.list.ordered, kind: b.list.kind || undefined, start: b.list.start, marker: b.list.bullet, task, items: [] }
      if (want === 0) out.push(list)
      else { const up = open[want - 1].list; up.items[up.items.length - 1].push(list) }
      open[want] = { list, id: b.list.id }
    }
    const item = [plain(b)]
    if (task) item.checked = b.list.checked
    open[want].list.items.push(item)
  }
  return out
}

// The colwidth of each cell, from the widths of the table's columns: where
// the cell stands is counted from the cells before it and the ones that
// reach down from the rows above.
function cellWidths (table) {
  const widths = table.widths
  const out = new Map()
  if (!widths || !widths.length || widths.some((w) => !(w > 0))) return out
  const taken = []   // by column: how many more rows a cell from above covers
  for (const row of table.rows) {
    let col = 0
    for (const c of row.cells) {
      while (taken[col] > 0) col++
      const span = Math.max(1, c.colspan | 0)
      if (col + span <= widths.length) out.set(c, widths.slice(col, col + span).map((w) => Math.max(10, Math.min(2000, Math.round(w)))).join(','))
      for (let i = 0; i < span; i++) taken[col + i] = Math.max(1, c.rowspan | 0)
      col += span
    }
    for (let i = 0; i < taken.length; i++) if (taken[i] > 0) taken[i]--
  }
  return out
}

function writeBlocks (blocks, set) {
  let html = ''
  for (const b of nestLists(blocks)) {
    if (b.t === 'p') {
      const runs = tidy(b.runs, set)
      // Pictures alone in a paragraph are written without one. An editor
      // whose pictures are blocks would be left with an empty paragraph
      // beside them, and one whose pictures stand in a line of text puts
      // the paragraph around them itself.
      if (runs.length && runs.every((r) => r.img)) html += writeTidy(runs)
      else html += '<p' + blockAttrs(b, set) + '>' + writeTidy(runs) + '</p>'
    } else if (b.t === 'h') {
      const n = Math.max(1, Math.min(6, b.level | 0))
      // A heading holds text and nothing else: its pictures follow it in a
      // paragraph of their own.
      const inner = writeRuns(b.runs.filter((r) => !r.img), set, true)
      const pictures = writeRuns(b.runs.filter((r) => r.img), set)
      if (inner) html += '<h' + n + blockAttrs(b, set) + '>' + inner + '</h' + n + '>'
      if (pictures) html += pictures
      else if (!inner) html += '<p></p>'
    } else if (b.t === 'list') {
      const tag = b.ordered ? 'ol' : 'ul'
      // A list of things to tick off, the way Tiptap's task list reads it.
      const task = b.task && b.items.every((item) => typeof item.checked === 'boolean')
      let open = '<' + tag
      if (task) open += ' data-type="taskList"'
      if (b.ordered && b.start > 1) open += ' start="' + (b.start | 0) + '"'
      if (b.ordered && KINDS[b.kind]) open += ' type="' + KINDS[b.kind] + '"'
      if (!b.ordered && !task && set.listStyle && MARKERS[b.marker]) open += ' style="list-style-type: ' + MARKERS[b.marker] + '"'
      html += open + '>'
      for (const item of b.items) {
        // An item starts with a paragraph.
        const inner = item.length && item[0].t === 'p' ? item : [{ t: 'p', runs: [] }, ...item]
        html += (task ? '<li data-type="taskItem" data-checked="' + (item.checked ? 'true' : 'false') + '">' : '<li>') + writeBlocks(inner, set) + '</li>'
      }
      html += '</' + tag + '>'
    } else if (b.t === 'table') {
      const rows = b.rows.filter((r) => r.cells.length)
      if (!rows.length) continue
      const widths = set.columnWidth ? cellWidths(b) : new Map()
      html += '<table><tbody>'
      for (const row of rows) {
        html += '<tr>'
        for (const c of row.cells) {
          const tag = c.header ? 'th' : 'td'
          let open = '<' + tag
          if (c.colspan > 1) open += ' colspan="' + (c.colspan | 0) + '"'
          if (c.rowspan > 1) open += ' rowspan="' + (c.rowspan | 0) + '"'
          if (widths.has(c)) open += ' colwidth="' + widths.get(c) + '"'
          const bg = set.cellBackground && color(c.bg)
          if (bg && bg !== '#ffffff') open += ' style="background-color: ' + bg + '"'
          const inner = c.blocks && c.blocks.length ? c.blocks : [{ t: 'p', runs: [] }]
          html += open + '>' + writeBlocks(inner, set) + '</' + tag + '>'
        }
        html += '</tr>'
      }
      html += '</tbody></table>'
    } else if (b.t === 'quote') {
      html += '<blockquote>' + (writeBlocks(b.blocks, set) || '<p></p>') + '</blockquote>'
    } else if (b.t === 'pre') {
      html += '<pre><code>' + esc(b.text) + '</code></pre>'
    } else if (b.t === 'hr') html += '<hr>'
  }
  return html
}

// The HTML for a document. Empty paragraphs at its two ends are left off.
export function toHTML (blocks, options = {}) {
  const set = settings(options)
  let list = blocks.slice()
  while (list.length && emptyBlock(list[0], set)) list.shift()
  while (list.length && emptyBlock(list[list.length - 1], set)) list.pop()
  return writeBlocks(list, set)
}

// A document that is one line of text and no more (one cell of a sheet, a few
// words of a paragraph) goes in as text where the caret is.
export function toInlineHTML (blocks, options = {}) {
  const set = settings(options)
  const list = blocks.filter((b) => !emptyBlock(b, set))
  if (list.length === 1 && list[0].t === 'p' && !list[0].list) return writeRuns(list[0].runs, set)
  return null
}

// The text of a document, a line for each paragraph and a tab between cells.
// The tests compare readers with it.
export function toText (blocks) {
  const lines = []
  const walk = (list) => {
    for (const b of list) {
      if (b.t === 'p' || b.t === 'h') lines.push(b.runs.map((r) => r.text !== undefined ? r.text : r.br ? '\n' : '').join(''))
      else if (b.t === 'list') b.items.forEach(walk)
      else if (b.t === 'table') b.rows.forEach((r) => r.cells.forEach((c) => walk(c.blocks)))
      else if (b.t === 'quote') walk(b.blocks)
      else if (b.t === 'pre') lines.push(...b.text.split('\n'))
    }
  }
  walk(blocks)
  return lines
}
