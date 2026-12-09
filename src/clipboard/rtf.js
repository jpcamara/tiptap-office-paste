// The pictures of an RTF text, in the order they stand in it.
//
// Word puts a copied document on the clipboard as HTML and as RTF. The HTML
// names its pictures by files on the disk of the one who copied
// (file:///C:/.../clip_image001.png), which a page can not read; the RTF holds
// the same pictures as hex digits, in the same order.
//
// Each entry is { type, base64, width, height } (sizes in CSS pixels), or null
// for a picture in a format browsers do not show (EMF, WMF), so that the nth
// picture of the HTML is still the nth entry.

const TYPES = { pngblip: 'image/png', jpegblip: 'image/jpeg' }

function base64 (hex) {
  const bytes = new Uint8Array(hex.length >> 1)
  for (let i = 0; i < bytes.length; i++) bytes[i] = parseInt(hex.substr(i * 2, 2), 16)
  let s = ''
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000))
  return btoa(s)
}

export function rtfPictures (rtf) {
  const out = []
  if (!rtf || rtf.indexOf('\\pict') < 0) return out
  const start = /\{\\pict(?![a-z])/g
  let m
  while ((m = start.exec(rtf))) {
    // Word writes each picture twice: the real one in \shppict and a metafile
    // for old readers in \nonshppict.
    const before = rtf.slice(Math.max(0, m.index - 16), m.index)
    const old = /\\nonshppict\s*$/.test(before)
    let depth = 1
    let i = m.index + 6
    let type = null
    let hex = ''
    const size = {}
    while (i < rtf.length && depth > 0) {
      const c = rtf[i]
      if (c === '{') { depth++; i++ } else if (c === '}') { depth--; i++ } else if (c === '\\') {
        const w = /^\\([a-z]+)(-?\d+)? ?/.exec(rtf.substr(i, 40))
        if (!w) { i += 2; continue }
        i += w[0].length
        if (depth !== 1) continue
        if (TYPES[w[1]]) type = TYPES[w[1]]
        else if (w[1] === 'picwgoal' || w[1] === 'pichgoal' || w[1] === 'picscalex' || w[1] === 'picscaley') size[w[1]] = +w[2]
        else if (w[1] === 'bin') { i += +w[2] || 0; type = null }
      } else if (depth === 1) {
        const run = /^[0-9a-fA-F\s]+/.exec(rtf.substr(i, 1 << 16))
        if (run) { hex += run[0]; i += run[0].length } else i++
      } else i++
    }
    start.lastIndex = i
    if (old) continue
    hex = hex.replace(/\s+/g, '')
    if (!type || hex.length < 16) { out.push(null); continue }
    // Sizes are in twips (a twentieth of a point).
    const px = (goal, scale) => goal > 0 ? Math.round(goal / 15 * (scale > 0 ? scale / 100 : 1)) : undefined
    out.push({ type, base64: base64(hex), width: px(size.picwgoal, size.picscalex), height: px(size.pichgoal, size.picscaley) })
  }
  return out
}
