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
//   { t: 'hr' }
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

const KEEP = ['color', 'highlight', 'align']
export const settings = (options = {}) => {
  const styles = new Set(options.styles || KEEP)
  return {
    color: styles.has('color'),
    highlight: styles.has('highlight'),
    align: styles.has('align'),
    fontSize: styles.has('fontSize'),
    fontFamily: styles.has('fontFamily'),
    cellBackground: styles.has('cellBackground'),
    images: options.images !== false
  }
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
      const src = set.images && safePicture(run.img.src)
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
const alignAttr = (b, set) => set.align && ALIGN[b.align] ? ' style="text-align: ' + ALIGN[b.align] + '"' : ''
const KINDS = { a: 'a', A: 'A', i: 'i', I: 'I' }

// Paragraphs marked as list items, gathered into lists. An item can be one
// level deeper than the item before it and no more: a level that is skipped
// has no item to hang from.
export function nestLists (blocks) {
  const out = []
  let open = []   // the lists open now, outermost first: { list, id }
  for (const b of blocks) {
    if (b.t === 'p' && b.cont && open.length && !b.list) {
      const list = open[open.length - 1].list
      list.items[list.items.length - 1].push({ t: 'p', runs: b.runs, align: b.align })
      continue
    }
    if (!(b.t === 'p' && b.list)) { open = []; out.push(b); continue }
    const want = Math.max(0, Math.min(b.list.level | 0, open.length))
    open.length = Math.min(open.length, want + 1)
    const at = open[want]
    if (at && (at.list.ordered !== !!b.list.ordered || at.id !== b.list.id || at.list.kind !== (b.list.kind || undefined))) {
      // Another list starts at this level.
      open.length = want
    }
    if (!open[want]) {
      const list = { t: 'list', ordered: !!b.list.ordered, kind: b.list.kind || undefined, start: b.list.start, items: [] }
      if (want === 0) out.push(list)
      else { const up = open[want - 1].list; up.items[up.items.length - 1].push(list) }
      open[want] = { list, id: b.list.id }
    }
    open[want].list.items.push([{ t: 'p', runs: b.runs, align: b.align }])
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
      else html += '<p' + alignAttr(b, set) + '>' + writeTidy(runs) + '</p>'
    }
    else if (b.t === 'h') {
      const n = Math.max(1, Math.min(6, b.level | 0))
      // A heading holds text and nothing else: its pictures follow it in a
      // paragraph of their own.
      const inner = writeRuns(b.runs.filter((r) => !r.img), set, true)
      const pictures = writeRuns(b.runs.filter((r) => r.img), set)
      if (inner) html += '<h' + n + alignAttr(b, set) + '>' + inner + '</h' + n + '>'
      if (pictures) html += pictures
      else if (!inner) html += '<p></p>'
    } else if (b.t === 'list') {
      const tag = b.ordered ? 'ol' : 'ul'
      let open = '<' + tag
      if (b.ordered && b.start > 1) open += ' start="' + (b.start | 0) + '"'
      if (b.ordered && KINDS[b.kind]) open += ' type="' + KINDS[b.kind] + '"'
      html += open + '>'
      for (const item of b.items) {
        // An item starts with a paragraph.
        const inner = item.length && item[0].t === 'p' ? item : [{ t: 'p', runs: [] }, ...item]
        html += '<li>' + writeBlocks(inner, set) + '</li>'
      }
      html += '</' + tag + '>'
    } else if (b.t === 'table') {
      const rows = b.rows.filter((r) => r.cells.length)
      if (!rows.length) continue
      html += '<table><tbody>'
      for (const row of rows) {
        html += '<tr>'
        for (const c of row.cells) {
          const tag = c.header ? 'th' : 'td'
          let open = '<' + tag
          if (c.colspan > 1) open += ' colspan="' + (c.colspan | 0) + '"'
          if (c.rowspan > 1) open += ' rowspan="' + (c.rowspan | 0) + '"'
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
    }
  }
  walk(blocks)
  return lines
}
