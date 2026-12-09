// A .docx or .xlsx file is a zip of XML parts that point at each other
// through relationship parts. This opens one and follows the pointers.

import { unzipSync, strFromU8 } from 'fflate'

// The most one part, and all the parts together, may unpack to. A small zip
// can unpack to a lot, and a browser tab that reads hundreds of megabytes of
// XML dies of it. A book of five hundred pages is under ten.
const MOST = 50 * 1024 * 1024
const MOST_TOGETHER = 300 * 1024 * 1024

// The file can not be read: it is not what its name says, it is damaged, or
// it is too large.
export class OfficeFileError extends Error {
  constructor (message) {
    super(message)
    this.name = 'OfficeFileError'
  }
}

const clean = (path) => {
  const out = []
  // Some writers name parts the way Windows names files.
  for (const part of path.replace(/\\/g, '/').split('/')) {
    if (part === '..') out.pop()
    else if (part && part !== '.') out.push(part)
  }
  return out.join('/')
}
// Where a relationship's target is, given the part that names it.
export const resolve = (from, target) => target[0] === '/' ? clean(target) : clean(from.replace(/[^/]*$/, '') + target)

export const kids = (el, name) => {
  const out = []
  if (el) for (let c = el.firstElementChild; c; c = c.nextElementSibling) if (!name || c.localName === name) out.push(c)
  return out
}
export const kid = (el, name) => {
  if (el) for (let c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === name) return c
  return null
}
// An attribute by its name without the prefix: the prefix is the writer's
// choice (w:val, ns0:val).
export const attr = (el, name) => {
  if (!el) return null
  const a = el.attributes
  for (let i = 0; i < a.length; i++) if (a[i].localName === name) return a[i].value
  return null
}
// Elements of that name anywhere below.
export const all = (el, name) => {
  const out = []
  const walk = (e) => { for (let c = e.firstElementChild; c; c = c.nextElementSibling) { if (c.localName === name) out.push(c); walk(c) } }
  if (el) walk(el)
  return out
}

export class Package {
  constructor (data) {
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data)
    let files
    try {
      let together = 0
      files = unzipSync(bytes, {
        filter: (f) => {
          if (/\.(bin|vml|emf|wmf|wdp|ttf|odttf|mp4|wav)$/i.test(f.name)) return false
          together += f.originalSize
          if (f.originalSize > MOST || together > MOST_TOGETHER) throw new OfficeFileError('The file is too large to read')
          return true
        }
      })
    } catch (e) {
      if (e instanceof OfficeFileError) throw e
      throw new OfficeFileError('The file is not a Word or Excel file that can be read')
    }
    this.files = new Map()
    for (const name of Object.keys(files)) this.files.set(clean(name).toLowerCase(), files[name])
    this.xmls = new Map()
    this.relations = new Map()
  }

  has (path) { return this.files.has(clean(path).toLowerCase()) }
  bytes (path) { return this.files.get(clean(path).toLowerCase()) || null }

  // The root element of an XML part, or null.
  xml (path) {
    const key = clean(path).toLowerCase()
    if (this.xmls.has(key)) return this.xmls.get(key)
    let root = null
    const bytes = this.files.get(key)
    if (bytes) {
      let text = strFromU8(bytes)
      if (text.charCodeAt(0) === 0xfeff) text = text.slice(1)
      // A document type could name things to fetch or to expand.
      if (/<!DOCTYPE/i.test(text.slice(0, 2000))) throw new OfficeFileError('The file is not a Word or Excel file that can be read')
      const doc = new DOMParser().parseFromString(text, 'application/xml')
      root = doc.documentElement
      if (!root || root.localName === 'parsererror' || doc.getElementsByTagName('parsererror').length) root = null
    }
    this.xmls.set(key, root)
    return root
  }

  // The relationships of a part: id → { target, type, external }.
  rels (path) {
    const key = clean(path)
    if (this.relations.has(key)) return this.relations.get(key)
    const at = key.lastIndexOf('/')
    const root = this.xml(key.slice(0, at + 1) + '_rels/' + key.slice(at + 1) + '.rels')
    const out = new Map()
    for (const r of kids(root, 'Relationship')) {
      const external = /^external$/i.test(attr(r, 'TargetMode') || '')
      const target = attr(r, 'Target') || ''
      out.set(attr(r, 'Id'), { target: external ? target : resolve(key, target), type: (attr(r, 'Type') || '').replace(/^.*\//, ''), external })
    }
    this.relations.set(key, out)
    return out
  }

  // The main part: the document of a .docx, the workbook of an .xlsx.
  main () {
    for (const r of this.rels('').values()) if (r.type === 'officeDocument' && this.has(r.target)) return r.target
    return null
  }
}

const SHOWN = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', jpe: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' }
// A picture part as a data: address, or null when browsers do not show it.
export function pictureData (bytes, path) {
  if (!bytes || !bytes.length) return null
  let type = SHOWN[(/\.([a-z0-9]+)$/i.exec(path) || [])[1]?.toLowerCase()]
  // The bytes say it better than the name.
  if (bytes[0] === 0x89 && bytes[1] === 0x50) type = 'image/png'
  else if (bytes[0] === 0xff && bytes[1] === 0xd8) type = 'image/jpeg'
  else if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) type = 'image/gif'
  else if (bytes[0] === 0x42 && bytes[1] === 0x4d) type = 'image/bmp'
  else if (bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[8] === 0x57 && bytes[9] === 0x45) type = 'image/webp'
  else type = undefined
  if (!type) return null
  let s = ''
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000))
  return 'data:' + type + ';base64,' + btoa(s)
}
