// A .docx file as the blocks of ../model.js.
//
// What is read: paragraphs and headings (by the style's name or outline
// level), bold, italic, underline, strikethrough, super- and subscript, text
// and highlight colour, size and font, alignment, links (the element and the
// field), lists with their nesting, kind and first number, tables with merged
// cells and header rows, pictures (as data: addresses), footnotes and
// endnotes, text boxes, and what a tracked change leaves when accepted.
// Headers, footers, comments, page layout and drawn shapes are not.

import { Package, OfficeFileError, kids, kid, attr, all, pictureData } from './package.js'
import { toHTML } from '../model.js'
import { isSymbolFont, symbolText } from '../symbols.js'

const HIGHLIGHT = { yellow: 'ffff00', green: '00ff00', cyan: '00ffff', magenta: 'ff00ff', blue: '0000ff', red: 'ff0000', darkBlue: '000080', darkCyan: '008080', darkGreen: '008000', darkMagenta: '800080', darkRed: '800000', darkYellow: '808000', darkGray: '808080', lightGray: 'c0c0c0', black: '000000', white: 'ffffff' }
const TOGGLES = ['b', 'i', 's', 'caps', 'vanish']
const WRAPPERS = new Set(['sdtContent', 'customXml', 'smartTag', 'bdo', 'dir'])
// A tracked change: what was put in and what was taken out. Read as accepted,
// the first kind is content and the second is not; as rejected, the other way.
const ADDED = new Set(['ins', 'moveTo'])
const REMOVED = new Set(['del', 'moveFrom'])

// <w:b/> is on, <w:b w:val="0"/> is off, no element says nothing.
const on = (el) => {
  if (!el) return undefined
  const v = attr(el, 'val')
  return !(v === '0' || v === 'false' || v === 'off' || v === 'none')
}
const num = (el, name = 'val') => { const v = parseInt(attr(el, name), 10); return isNaN(v) ? undefined : v }

// The children of an element with the wrappers that mean nothing here taken
// away: content controls, accepted insertions, the choice between a new and
// an old way to say the same thing.
function * inside (el, reject = false) {
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
    const name = c.localName
    if (name === 'sdt') { const content = kid(c, 'sdtContent'); if (content) yield * inside(content, reject) } else if (WRAPPERS.has(name)) yield * inside(c, reject)
    else if (ADDED.has(name)) { if (!reject) yield * inside(c, reject) } else if (REMOVED.has(name)) { if (reject) yield * inside(c, reject) } else if (name === 'AlternateContent') {
      const pick = kid(c, 'Fallback') || kid(c, 'Choice')
      if (pick) yield * inside(pick, reject)
    } else yield c
  }
}

function runProps (rPr) {
  const p = {}
  if (!rPr) return p
  for (let c = rPr.firstElementChild; c; c = c.nextElementSibling) {
    switch (c.localName) {
      case 'b': p.b = on(c); break
      case 'i': p.i = on(c); break
      case 'strike': case 'dstrike': p.s = on(c) || p.s; break
      case 'caps': p.caps = on(c); break
      case 'vanish': p.vanish = on(c); break
      case 'u': p.u = (attr(c, 'val') || 'single') !== 'none'; break
      case 'vertAlign': { const v = attr(c, 'val'); p.va = v === 'superscript' ? 'sup' : v === 'subscript' ? 'sub' : null; break }
      case 'color': { const v = attr(c, 'val'); p.color = v && v !== 'auto' ? v : null; break }
      case 'highlight': p.hl = HIGHLIGHT[attr(c, 'val')] || null; break
      case 'shd': { const v = attr(c, 'fill'); p.shd = v && v !== 'auto' ? v : null; break }
      case 'sz': { const v = num(c); if (v) p.size = v / 2; break }
      case 'rFonts': { const v = attr(c, 'ascii') || attr(c, 'hAnsi'); if (v) p.font = v; break }
      case 'rStyle': p.rStyle = attr(c, 'val'); break
    }
  }
  return p
}

class Styles {
  constructor (root) {
    this.styles = new Map()
    this.defaultPara = null
    this.base = {}
    this.paras = new Map()
    this.chars = new Map()
    this.tables = new Map()
    if (!root) return
    const defaults = kid(root, 'docDefaults')
    this.base = runProps(kid(kid(defaults, 'rPrDefault'), 'rPr'))
    for (const s of kids(root, 'style')) {
      const id = attr(s, 'styleId')
      if (id == null) continue
      const type = attr(s, 'type') || 'paragraph'
      this.styles.set(id, { id, type, el: s, name: (attr(kid(s, 'name'), 'val') || '').toLowerCase(), basedOn: attr(kid(s, 'basedOn'), 'val'), pPr: kid(s, 'pPr'), rPr: kid(s, 'rPr') })
      if (type === 'paragraph' && /^(1|true|on)$/.test(attr(s, 'default') || '') && !this.defaultPara) this.defaultPara = id
    }
  }

  // A style and what it is based on, the base first.
  chain (id) {
    const out = []
    const seen = new Set()
    while (id != null && this.styles.has(id) && !seen.has(id) && out.length < 30) {
      seen.add(id)
      const s = this.styles.get(id)
      out.unshift(s)
      id = s.basedOn
    }
    return out
  }

  // What a paragraph style says about a paragraph and the text in it.
  para (id) {
    if (this.paras.has(id)) return this.paras.get(id)
    const info = { heading: 0, quote: false, pre: false, listPara: false, jc: undefined, numId: undefined, ilvl: undefined, indent: undefined, line: undefined, rtl: undefined, ids: [], names: [], run: {} }
    for (const s of this.chain(id)) {
      info.ids.push(s.id)
      const h = /^heading ([1-9])$/.exec(s.name)
      if (h) info.heading = +h[1]
      else if (s.name === 'title') info.heading = 1
      info.names.push(s.name)
      if (/^(intense )?quote$/.test(s.name)) info.quote = true
      if (/^(html preformatted|macro text|plain text|code|source code|code block)$/.test(s.name)) info.pre = true
      if (s.name === 'list paragraph') info.listPara = true
      Object.assign(info, paraLayout(s.pPr, info))
      const outline = kid(s.pPr, 'outlineLvl')
      if (outline && !h) { const v = num(outline); info.heading = v >= 0 && v < 9 ? v + 1 : 0 }
      const jc = attr(kid(s.pPr, 'jc'), 'val')
      if (jc) info.jc = jc
      const numPr = kid(s.pPr, 'numPr')
      if (numPr) {
        const n = attr(kid(numPr, 'numId'), 'val')
        if (n != null) info.numId = n
        const l = num(kid(numPr, 'ilvl'))
        if (l !== undefined) info.ilvl = l
      }
      Object.assign(info.run, runProps(s.rPr))
    }
    this.paras.set(id, info)
    return info
  }

  char (id) {
    if (this.chars.has(id)) return this.chars.get(id)
    const p = {}
    // (The style Word gives links is their colour and underline, which are
    // the editor's to give, also where a link leads nowhere and is left out.)
    for (const s of this.chain(id)) if (!/hyperlink/.test(s.name)) Object.assign(p, runProps(s.rPr))
    this.chars.set(id, p)
    return p
  }

  // What a table style says: for the whole table, and for its first and last
  // rows and columns, its bands and its corners, each the look of the text
  // and the fill of the cells.
  table (id) {
    if (this.tables.has(id)) return this.tables.get(id)
    const out = { parts: {}, rowBand: 1, colBand: 1 }
    const add = (name, rPr, tcPr) => {
      const part = out.parts[name] || (out.parts[name] = { run: {}, fill: undefined })
      Object.assign(part.run, runProps(rPr))
      const fill = attr(kid(tcPr, 'shd'), 'fill')
      if (fill) part.fill = fill === 'auto' ? undefined : fill
    }
    for (const s of this.chain(id)) {
      if (s.type !== 'table') continue
      const tblPr = kid(s.el, 'tblPr')
      out.rowBand = num(kid(tblPr, 'tblStyleRowBandSize')) || out.rowBand
      out.colBand = num(kid(tblPr, 'tblStyleColBandSize')) || out.colBand
      add('wholeTable', s.rPr, kid(s.el, 'tcPr'))
      for (const part of kids(s.el, 'tblStylePr')) add(attr(part, 'type'), kid(part, 'rPr'), kid(part, 'tcPr'))
    }
    this.tables.set(id, out)
    return out
  }

  // The marks of a run: what the document says for all text, the table's
  // style, the paragraph's style, the run's style and the run's own, each
  // over the one before. Bold and its kind turn each other off when two
  // styles both set them.
  marks (rPr, para, heading, table) {
    const own = runProps(rPr)
    // A heading's look is the heading's, not the text's.
    const p = heading ? {} : para.run
    const c = own.rStyle != null ? this.char(own.rStyle) : {}
    const t = table || {}
    const out = {}
    for (const k of TOGGLES) {
      if (own[k] !== undefined) out[k] = own[k]
      else if (p[k] !== undefined || c[k] !== undefined || t[k] !== undefined) out[k] = (!!t[k] !== !!p[k]) !== !!c[k]
      else out[k] = !!this.base[k]
    }
    const pick = (k) => own[k] !== undefined ? own[k] : c[k] !== undefined ? c[k] : p[k] !== undefined ? p[k] : t[k] !== undefined ? t[k] : heading ? undefined : this.base[k]
    const marks = {}
    if (out.b) marks.b = true
    if (out.i) marks.i = true
    if (out.s) marks.s = true
    if (pick('u')) marks.u = true
    const va = pick('va'); if (va) marks.va = va
    const color = pick('color'); if (color) marks.color = color
    const hl = pick('hl'); const shd = pick('shd')
    if (hl || shd) marks.bg = hl || shd
    const size = pick('size'); if (size) marks.size = size
    const font = pick('font'); if (font) marks.font = font
    return { marks, caps: out.caps, vanish: out.vanish }
  }
}

// How far in a paragraph stands (pixels), how far apart its lines are (as a
// multiple) and whether it runs from the right, where its properties say.
function paraLayout (pPr, was = {}) {
  const out = { indent: was.indent, line: was.line, rtl: was.rtl }
  const ind = kid(pPr, 'ind')
  if (ind) { const v = parseInt(attr(ind, 'left') ?? attr(ind, 'start'), 10); if (!isNaN(v)) out.indent = v / 15 }
  const spacing = kid(pPr, 'spacing')
  if (spacing && attr(spacing, 'line') != null && (attr(spacing, 'lineRule') || 'auto') === 'auto') out.line = parseInt(attr(spacing, 'line'), 10) / 240
  const bidi = kid(pPr, 'bidi')
  if (bidi) out.rtl = on(bidi)
  return out
}

const LETTERS = 'abcdefghijklmnopqrstuvwxyz'
function letters (n) {
  // a … z, aa, bb, cc … as Word counts them.
  if (n < 1) return String(n)
  return LETTERS[(n - 1) % 26].repeat(Math.floor((n - 1) / 26) + 1)
}
function roman (n) {
  if (n < 1 || n > 3999) return String(n)
  const parts = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']]
  let s = ''
  for (const [v, r] of parts) while (n >= v) { s += r; n -= v }
  return s
}
const KIND = { lowerLetter: 'a', upperLetter: 'A', lowerRoman: 'i', upperRoman: 'I' }
function counted (n, fmt) {
  switch (fmt) {
    case 'lowerLetter': return letters(n)
    case 'upperLetter': return letters(n).toUpperCase()
    case 'lowerRoman': return roman(n)
    case 'upperRoman': return roman(n).toUpperCase()
    case 'decimalZero': return n < 10 ? '0' + n : String(n)
    case 'bullet': case 'none': return ''
    default: return String(n)
  }
}

class Numbering {
  constructor (root, styles) {
    this.styles = styles
    this.abstracts = new Map()
    this.nums = new Map()
    this.counts = new Map()
    this.started = new Set()
    if (!root) return
    const level = (l) => ({ fmt: attr(kid(l, 'numFmt'), 'val') || 'decimal', start: num(kid(l, 'start')), text: attr(kid(l, 'lvlText'), 'val') || '', pStyle: attr(kid(l, 'pStyle'), 'val'), font: attr(kid(kid(l, 'rPr'), 'rFonts'), 'ascii') || '' })
    for (const a of kids(root, 'abstractNum')) {
      const levels = new Map()
      for (const l of kids(a, 'lvl')) levels.set(num(l, 'ilvl') || 0, level(l))
      this.abstracts.set(attr(a, 'abstractNumId'), { levels, link: attr(kid(a, 'numStyleLink'), 'val') })
    }
    for (const n of kids(root, 'num')) {
      const overrides = new Map()
      for (const o of kids(n, 'lvlOverride')) {
        const l = kid(o, 'lvl')
        overrides.set(num(o, 'ilvl') || 0, { start: num(kid(o, 'startOverride')), level: l ? level(l) : null })
      }
      this.nums.set(attr(n, 'numId'), { abs: attr(kid(n, 'abstractNumId'), 'val'), overrides })
    }
  }

  // The list a number stands for, through a list style if it names one.
  abstractOf (numId, depth = 0) {
    const n = this.nums.get(numId)
    if (!n) return null
    const a = this.abstracts.get(n.abs)
    if (a && a.link && depth < 5) {
      const s = this.styles.styles.get(a.link)
      const linked = s && attr(kid(kid(s.pPr, 'numPr'), 'numId'), 'val')
      if (linked != null && linked !== numId) return this.abstractOf(linked, depth + 1) || { id: n.abs, a }
    }
    return a ? { id: n.abs, a } : null
  }

  // The level a paragraph style is tied to in a list, when the paragraph does
  // not say its level itself.
  levelFor (numId, ids) {
    const found = this.abstractOf(numId)
    if (found) for (const [ilvl, l] of found.a.levels) if (l.pStyle && ids.includes(l.pStyle)) return ilvl
    return undefined
  }

  // Counts one more item of that list at that level. Gives what kind of item
  // it is, its number, and the marker Word would draw.
  item (numId, ilvl) {
    const found = this.abstractOf(numId)
    if (!found) return null
    const n = this.nums.get(numId)
    const at = (i) => { const o = n.overrides.get(i); return (o && o.level) || found.a.levels.get(i) || null }
    const lvl = at(ilvl)
    if (!lvl || lvl.fmt === 'none') return null
    let counts = this.counts.get(found.id)
    if (!counts) this.counts.set(found.id, counts = [])
    const o = n.overrides.get(ilvl)
    if (o && o.start !== undefined && !this.started.has(numId + ' ' + ilvl)) {
      this.started.add(numId + ' ' + ilvl)
      counts[ilvl] = o.start - 1
    }
    const first = (i) => { const l = at(i); return l && l.start !== undefined ? l.start : 1 }
    if (counts[ilvl] === undefined) counts[ilvl] = first(ilvl) - 1
    counts[ilvl]++
    counts.length = ilvl + 1
    for (let i = 0; i < ilvl; i++) if (counts[i] === undefined) counts[i] = first(i)
    const ordered = lvl.fmt !== 'bullet'
    const marker = ordered ? lvl.text.replace(/%(\d)/g, (_, d) => { const l = at(d - 1); return counts[d - 1] !== undefined && l ? counted(counts[d - 1], l.fmt) : '' }) : ''
    return { id: 'num ' + numId, level: ilvl, ordered, kind: KIND[lvl.fmt], start: counts[ilvl], marker, bullet: ordered ? undefined : bulletOf(lvl.text, lvl.font) }
  }
}

// Which of HTML's three bullets a level's marker is closest to. Word's
// markers are characters of its symbol fonts.
function bulletOf (text, font) {
  const c = text.codePointAt(0) || 0
  if (text === 'o' || c === 0x25cb || c === 0x25e6) return 'circle'
  if (c === 0xf0a7 || c === 0xa7 || c === 0x25aa || c === 0x25a0 || c === 0x25ab) return 'square'
  if (c === 0xf0b7 || c === 0xb7 || c === 0x2022 || c === 0x25cf) return 'disc'
  return undefined
}

const ALIGN = { center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' }

class Reader {
  constructor (pkg, options) {
    this.pkg = pkg
    this.options = options
    this.main = pkg.main() || 'word/document.xml'
    const root = pkg.xml(this.main)
    if (!root || root.localName !== 'document') throw new OfficeFileError('The file is not a Word document that can be read')
    this.root = root
    const parts = {}
    for (const r of pkg.rels(this.main).values()) if (!r.external && !parts[r.type]) parts[r.type] = r.target
    this.parts = parts
    this.styles = new Styles(pkg.xml(parts.styles || 'word/styles.xml'))
    this.numbering = new Numbering(pkg.xml(parts.numbering || 'word/numbering.xml'), this.styles)
    this.part = this.main
    this.fields = []
    this.notes = []
    // Tracked changes are read as accepted, or as rejected when asked.
    this.reject = options.changes === 'reject'
    // Which element the paragraphs of a style become, where the caller says:
    // { 'My Quote': 'blockquote', 'Listing': 'pre', 'Chapter': 'h1' }.
    this.styleMap = new Map(Object.entries(options.styleMap || {}).map(([name, to]) => [name.toLowerCase(), String(to).toLowerCase()]))
    this.cellRun = null
  }

  mapped (info) {
    if (!this.styleMap.size) return undefined
    for (let i = info.names.length - 1; i >= 0; i--) if (this.styleMap.has(info.names[i])) return this.styleMap.get(info.names[i])
    return undefined
  }

  read () {
    const body = kid(this.root, 'body')
    const out = body ? this.blocks(body) : []
    if (this.notes.length) {
      const items = []
      // A note can itself point to a note, which is then added to the list.
      for (let i = 0; i < this.notes.length && i < 5000; i++) {
        const note = this.notes[i]
        const path = this.parts[note.kind] || 'word/' + note.kind + '.xml'
        const el = kids(this.pkg.xml(path), note.kind.slice(0, -1)).find((n) => attr(n, 'id') === note.id)
        const was = this.part
        this.part = path
        const blocks = el ? this.blocks(el) : []
        this.part = was
        items.push(blocks.length ? blocks : [{ t: 'p', runs: [] }])
      }
      out.push({ t: 'hr' }, { t: 'list', ordered: true, start: 1, items })
    }
    return out
  }

  blocks (parent) {
    const out = []
    for (const c of inside(parent, this.reject)) {
      if (c.localName === 'p') this.paragraph(c, out)
      else if (c.localName === 'tbl') out.push(this.table(c))
    }
    return out
  }

  paragraph (p, out) {
    const pPr = kid(p, 'pPr')
    const styleId = attr(kid(pPr, 'pStyle'), 'val') ?? this.styles.defaultPara
    const info = this.styles.para(styleId)
    let heading = info.heading ? Math.min(6, info.heading) : 0
    let quote = info.quote
    let pre = info.pre
    const to = this.mapped(info)
    if (to) {
      const h = /^h([1-6])$/.exec(to)
      heading = h ? +h[1] : 0
      quote = to === 'blockquote'
      pre = to === 'pre'
    }
    const runs = []
    const after = []
    this.inline(p, { href: null, para: info, heading: !!heading, after, table: this.cellRun }, runs)
    const block = heading ? { t: 'h', level: heading, runs } : { t: 'p', runs }
    block.align = ALIGN[attr(kid(pPr, 'jc'), 'val') || info.jc]
    const lay = paraLayout(pPr, info)
    if (lay.line > 0) block.lineHeight = lay.line
    if (lay.rtl) block.dir = 'rtl'

    const numPr = kid(pPr, 'numPr')
    const numId = numPr && kid(numPr, 'numId') ? attr(kid(numPr, 'numId'), 'val') : info.numId
    let item = null
    if (numId != null && numId !== '0') {
      let ilvl = numPr ? num(kid(numPr, 'ilvl')) : undefined
      if (ilvl === undefined) ilvl = this.numbering.levelFor(numId, info.ids)
      if (ilvl === undefined) ilvl = info.ilvl || 0
      item = this.numbering.item(numId, ilvl)
    }
    const before = out[out.length - 1]
    if (pre && !item && !heading) {
      // Lines of code, kept as they are written; one after another is one block.
      const text = runs.map((r) => r.br ? '\n' : r.text || '').join('')
      if (before && before.t === 'pre' && before.word) before.text += '\n' + text
      else out.push({ t: 'pre', word: true, text })
      out.push(...after)
      return
    }
    if (!item && lay.indent > 0) block.indent = lay.indent
    if (item && block.t === 'p') block.list = item
    else if (item && item.marker) runs.unshift({ text: item.marker + ' ' })
    else if (!item && block.t === 'p' && info.listPara && before && before.t === 'p' && (before.list || before.cont)) block.cont = true

    // An empty paragraph with a line under or over it, and none at its
    // sides, is a rule across the page.
    const border = kid(pPr, 'pBdr')
    const line = (side) => { const b = kid(border, side); return !!b && !/^(none|nil)$/.test(attr(b, 'val') || '') }
    const bare = !runs.some((r) => r.img || r.br || (r.text && r.text.trim()))
    if (bare && !item && border && (line('bottom') || line('top')) && !line('left') && !line('right')) out.push({ t: 'hr' })
    else if (quote && block.t === 'p' && !item) {
      if (before && before.t === 'quote' && before.word) before.blocks.push(block)
      else out.push({ t: 'quote', word: true, blocks: [block] })
    } else out.push(block)
    out.push(...after)
  }

  // The runs of a paragraph, or of something inside one.
  inline (parent, at, runs) {
    for (const c of inside(parent, this.reject)) {
      switch (c.localName) {
        case 'r': this.run(c, at, runs); break
        case 'hyperlink': {
          const id = attr(c, 'id')
          const rel = id != null ? this.pkg.rels(this.part).get(id) : null
          let href = rel && rel.external ? rel.target : null
          const anchor = attr(c, 'anchor')
          if (href && anchor) href += '#' + anchor
          this.inline(c, { ...at, href: href || at.href }, runs)
          break
        }
        case 'fldSimple': {
          const href = fieldLink(attr(c, 'instr') || '')
          this.inline(c, { ...at, href: href || at.href }, runs)
          break
        }
        case 'oMath': case 'oMathPara': {
          // An equation as the characters in it: its layout is not kept.
          const text = all(c, 't').map((t) => t.textContent).join('')
          if (text && !this.hiddenByField()) runs.push({ text })
          break
        }
      }
    }
  }

  hiddenByField () { return this.fields.some((f) => f.phase === 'code') }

  run (r, at, runs) {
    const { marks, caps, vanish } = this.styles.marks(kid(r, 'rPr'), at.para, at.heading, at.table)
    const field = this.fields.length ? this.fields.slice().reverse().find((f) => f.href) : null
    const href = (field && field.href) || at.href || undefined
    // Text in a symbol font is written as the characters it looks like.
    const symbols = isSymbolFont(marks.font) ? marks.font : null
    if (symbols) marks.font = undefined
    const text = (s, font = symbols) => {
      if (!s || vanish || this.hiddenByField()) return
      if (font) s = symbolText(s, font)
      if (s) runs.push({ ...marks, font: font ? undefined : marks.font, href, text: caps ? s.toUpperCase() : s })
    }
    for (const c of inside(r, this.reject)) {
      switch (c.localName) {
        case 't': case 'delText': text(c.textContent); break
        case 'tab': case 'ptab': text('\t'); break
        case 'noBreakHyphen': text('\u2011'); break
        case 'cr': case 'br': {
          const type = attr(c, 'type')
          if (type === 'page' || type === 'column') break
          if (!vanish && !this.hiddenByField()) runs.push({ br: true })
          break
        }
        case 'sym': {
          // A character named by its font and number. Of a symbol font that
          // has no likeness in ordinary text it is left out.
          const code = parseInt(attr(c, 'char'), 16)
          const font = attr(c, 'font') || ''
          if (!(code > 31)) break
          if (isSymbolFont(font)) text(String.fromCodePoint(code), font)
          else if (!/symbol|dings|marlett/i.test(font)) text(String.fromCodePoint(code >= 0xf000 && code < 0xf100 ? code - 0xf000 : code), null)
          break
        }
        case 'fldChar': {
          const type = attr(c, 'fldCharType')
          if (type === 'begin') this.fields.push({ phase: 'code', instr: '' })
          else if (type === 'separate' && this.fields.length) {
            const f = this.fields[this.fields.length - 1]
            f.phase = 'result'
            f.href = fieldLink(f.instr)
          } else if (type === 'end') this.fields.pop()
          break
        }
        case 'instrText':
          if (this.fields.length) this.fields[this.fields.length - 1].instr += c.textContent
          break
        case 'footnoteReference': case 'endnoteReference': {
          if (vanish || this.hiddenByField()) break
          this.notes.push({ kind: c.localName === 'footnoteReference' ? 'footnotes' : 'endnotes', id: attr(c, 'id') })
          runs.push({ text: String(this.notes.length), va: 'sup' })
          break
        }
        case 'drawing': case 'pict': case 'object':
          if (!vanish && !this.hiddenByField()) this.drawing(c, at, href, runs)
          break
      }
    }
  }

  drawing (el, at, href, runs) {
    // A text box: its paragraphs follow the one it is anchored in.
    for (const box of all(el, 'txbxContent')) at.after.push(...this.blocks(box))
    if (this.options.images === false) return
    const rels = this.pkg.rels(this.part)
    const push = (id, width, height, alt, link) => {
      const rel = id != null ? rels.get(id) : null
      if (!rel) return
      const src = rel.external ? rel.target : pictureData(this.pkg.bytes(rel.target), rel.target)
      if (src) runs.push({ img: { src, alt: alt || undefined, width, height }, href: link || href })
    }
    for (const blip of all(el, 'blip')) {
      // Not the pictures of a text box, which are in its paragraphs.
      if (within(blip, 'txbxContent', el)) continue
      const frame = closest(blip, ['inline', 'anchor'], el)
      const extent = kid(frame, 'extent')
      const doc = kid(frame, 'docPr')
      const px = (name) => { const v = parseInt(attr(extent, name), 10); return v > 0 ? Math.round(v / 9525) : undefined }
      // A picture can be a link.
      const click = kid(doc, 'hlinkClick')
      const to = click && attr(click, 'id') != null ? rels.get(attr(click, 'id')) : null
      push(attr(blip, 'embed') ?? attr(blip, 'link'), px('cx'), px('cy'), attr(doc, 'descr') || attr(doc, 'title'), to && to.external ? to.target : undefined)
    }
    for (const data of all(el, 'imagedata')) {
      if (within(data, 'txbxContent', el)) continue
      const style = attr(data.parentNode, 'style') || ''
      const px = (name) => { const m = new RegExp('(?:^|;)\\s*' + name + ':\\s*([\\d.]+)(pt|in|px)?', 'i').exec(style); return m ? Math.round(+m[1] * (m[2] === 'in' ? 96 : m[2] === 'px' ? 1 : 4 / 3)) : undefined }
      push(attr(data, 'id'), px('width'), px('height'), attr(data, 'title'))
    }
  }

  table (tbl) {
    const rows = []
    const open = []   // by column: the cell that is still growing downwards
    let top = true
    const tblPr = kid(tbl, 'tblPr')
    const widths = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => (parseInt(attr(g, 'w'), 10) || 0) / 15)
    // The look the table's style gives its rows, columns and bands.
    const styleId = attr(kid(tblPr, 'tblStyle'), 'val')
    const style = styleId != null ? this.styles.table(styleId) : null
    const look = tableLook(kid(tblPr, 'tblLook'))
    const trs = Array.from(inside(tbl, this.reject)).filter((tr) => tr.localName === 'tr')
    const styled = (r, c, span) => {
      if (!style) return null
      const lastRow = r === trs.length - 1; const lastCol = widths.length ? c + span >= widths.length : false
      const names = ['wholeTable']
      if (look.vBand) names.push(Math.floor((c - (look.firstCol ? 1 : 0)) / style.colBand) % 2 === 0 ? 'band1Vert' : 'band2Vert')
      if (look.hBand) names.push(Math.floor((r - (look.firstRow ? 1 : 0)) / style.rowBand) % 2 === 0 ? 'band1Horz' : 'band2Horz')
      if (look.lastCol && lastCol) names.push('lastCol')
      if (look.firstCol && c === 0) names.push('firstCol')
      if (look.lastRow && lastRow) names.push('lastRow')
      if (look.firstRow && r === 0) names.push('firstRow')
      const out = { run: {}, fill: undefined }
      for (const name of names) {
        const part = style.parts[name]
        // (The bands do not run through the first row and column.)
        if (!part || (/^band/.test(name) && ((look.firstRow && r === 0) || (look.firstCol && c === 0 && /Horz/.test(name) === false)))) continue
        Object.assign(out.run, part.run)
        if (part.fill) out.fill = part.fill
      }
      return out
    }
    trs.forEach((tr, r) => {
      const trPr = kid(tr, 'trPr')
      const header = top && on(kid(trPr, 'tblHeader')) === true
      if (!header) top = false
      let col = num(kid(trPr, 'gridBefore')) || 0
      const cells = []
      for (const tc of inside(tr, this.reject)) {
        if (tc.localName !== 'tc') continue
        const tcPr = kid(tc, 'tcPr')
        const span = Math.max(1, num(kid(tcPr, 'gridSpan')) || 1)
        const vm = kid(tcPr, 'vMerge')
        const merge = vm ? (attr(vm, 'val') || 'continue') : null
        if (merge === 'continue' && open[col]) {
          open[col].rowspan++
          col += span
          continue
        }
        const from = styled(r, col, span)
        const fill = attr(kid(tcPr, 'shd'), 'fill')
        const was = this.cellRun
        this.cellRun = from ? from.run : null
        const blocks = this.blocks(tc)
        this.cellRun = was
        const cell = { header, colspan: span, rowspan: 1, bg: fill ? (fill !== 'auto' ? fill : undefined) : from ? from.fill : undefined, blocks }
        cells.push(cell)
        for (let i = 0; i < span; i++) open[col + i] = i === 0 && merge ? cell : null
        col += span
      }
      rows.push({ cells })
    })
    return { t: 'table', rows, widths: widths.length && widths.every((w) => w > 0) ? widths : undefined }
  }
}

// Which parts of its style a table uses: written out one by one, or all in
// one number.
function tableLook (el) {
  const bits = el && attr(el, 'val') != null ? parseInt(attr(el, 'val'), 16) : 0x04a0
  const flag = (name, bit) => { const v = el ? attr(el, name) : null; return v != null ? !/^(0|false|off)$/.test(v) : (bits & bit) !== 0 }
  return { firstRow: flag('firstRow', 0x20), lastRow: flag('lastRow', 0x40), firstCol: flag('firstColumn', 0x80), lastCol: flag('lastColumn', 0x100), hBand: !flag('noHBand', 0x200), vBand: !flag('noVBand', 0x400) }
}

// HYPERLINK "https://…" in a field's instruction. A link to a place in the
// same document (\l) has nowhere to go once the text is elsewhere.
function fieldLink (instr) {
  const m = /^\s*HYPERLINK\s+(?:\\[a-z]\s+)*"([^"]*)"/i.exec(instr)
  return m && m[1] && !/^\s*HYPERLINK\s+\\l\b/i.test(instr) ? m[1] : null
}
const within = (el, name, stop) => { for (let p = el.parentNode; p && p !== stop; p = p.parentNode) if (p.localName === name) return true; return false }
const closest = (el, names, stop) => { for (let p = el.parentNode; p; p = p.parentNode) { if (names.includes(p.localName)) return p; if (p === stop) break } return null }

// The blocks of a .docx file given as an ArrayBuffer or a Uint8Array.
export function docxToModel (data, options = {}) {
  return new Reader(new Package(data), options).read()
}

// The same as HTML. Options: `styles`, `images` (see ../model.js).
export function docxToHTML (data, options = {}) {
  return toHTML(docxToModel(data, options), options)
}

export { OfficeFileError }
