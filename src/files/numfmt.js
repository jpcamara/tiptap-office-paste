// A cell's value drawn the way its number format says.
//
// An .xlsx file keeps what a cell holds (45292, 0.125, 1234.5) and, apart
// from it, how the cell shows it ('d-mmm-yy', '0.0%', '#,##0.00;[Red](#,##0.00)').
// What one sees in Excel is the two put together, and that is what is pasted.
//
// A format has up to four parts divided by semicolons: for positive numbers,
// negative ones, zero, and text. Dates are numbers of days since the last day
// of 1899, with the time of day as the fraction.

const BUILTIN = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00',
  5: '"$"#,##0_);("$"#,##0)', 6: '"$"#,##0_);[Red]("$"#,##0)', 7: '"$"#,##0.00_);("$"#,##0.00)', 8: '"$"#,##0.00_);[Red]("$"#,##0.00)', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'm/d/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yyyy h:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)', 42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)', 44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@'
}
// The format a built-in number stands for. The numbers of the East Asian date
// formats are dates here too.
export const builtinFormat = (id, locale) => {
  // The short date is the reader's own: day first in most of the world.
  if (id === 14 || (id >= 27 && id <= 36) || (id >= 50 && id <= 58)) return localeData(locale).shortDate
  if (id === 22) return localeData(locale).shortDate + ' h:mm'
  return BUILTIN[id] || 'General'
}

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

// What a language writes differently: the decimal point and the mark between
// thousands, the names of months and days, the order of a short date. English
// as in the United States is built in; the others are asked of the browser.
const EN = { locale: 'en-US', decimal: '.', group: ',', months: MONTHS, monthsShort: MONTHS.map((m) => m.slice(0, 3)), days: DAYS, daysShort: DAYS.map((d) => d.slice(0, 3)), shortDate: 'm/d/yyyy' }
const locales = new Map()
export function localeData (locale) {
  if (!locale || /^en(-us)?$/i.test(locale)) return EN
  if (locales.has(locale)) return locales.get(locale)
  let data = EN
  try {
    const number = new Intl.NumberFormat(locale, { useGrouping: true }).formatToParts(1234567.5)
    const part = (type, or) => { const p = number.find((x) => x.type === type); return p ? p.value : or }
    const name = (options, date) => new Intl.DateTimeFormat(locale, { ...options, timeZone: 'UTC' }).format(date)
    const month = (m) => new Date(Date.UTC(2021, m, 15))
    const day = (d) => new Date(Date.UTC(2021, 7, 1 + d))   // the first of August 2021 was a Sunday
    const twelve = Array.from({ length: 12 }, (_, i) => i)
    const seven = Array.from({ length: 7 }, (_, i) => i)
    const short = new Intl.DateTimeFormat(locale, { year: 'numeric', month: 'numeric', day: 'numeric', timeZone: 'UTC' }).formatToParts(new Date(Date.UTC(2021, 2, 4)))
    data = {
      locale,
      decimal: part('decimal', '.'),
      group: part('group', ','),
      months: twelve.map((m) => name({ month: 'long' }, month(m))),
      monthsShort: twelve.map((m) => name({ month: 'short' }, month(m))),
      days: seven.map((d) => name({ weekday: 'long' }, day(d))),
      daysShort: seven.map((d) => name({ weekday: 'short' }, day(d))),
      shortDate: short.map((p) => p.type === 'day' ? (p.value.length > 1 ? 'dd' : 'd') : p.type === 'month' ? (p.value.length > 1 ? 'mm' : 'm') : p.type === 'year' ? (p.value.length > 2 ? 'yyyy' : 'yy') : p.type === 'literal' ? p.value.replace(/./g, '\\$&') : '').join('')
    }
  } catch (e) {}
  locales.set(locale, data)
  return data
}
// The languages a format can name for its own month and day names ([$-407]).
const LCIDS = { 0x401: 'ar-SA', 0x404: 'zh-TW', 0x405: 'cs-CZ', 0x406: 'da-DK', 0x407: 'de-DE', 0x408: 'el-GR', 0x409: 'en-US', 0x40a: 'es-ES', 0x40b: 'fi-FI', 0x40c: 'fr-FR', 0x40d: 'he-IL', 0x40e: 'hu-HU', 0x410: 'it-IT', 0x411: 'ja-JP', 0x412: 'ko-KR', 0x413: 'nl-NL', 0x414: 'nb-NO', 0x415: 'pl-PL', 0x416: 'pt-BR', 0x418: 'ro-RO', 0x419: 'ru-RU', 0x41a: 'hr-HR', 0x41b: 'sk-SK', 0x41d: 'sv-SE', 0x41e: 'th-TH', 0x41f: 'tr-TR', 0x422: 'uk-UA', 0x424: 'sl-SI', 0x425: 'et-EE', 0x426: 'lv-LV', 0x427: 'lt-LT', 0x42a: 'vi-VN', 0x804: 'zh-CN', 0x807: 'de-CH', 0x809: 'en-GB', 0x80a: 'es-MX', 0x80c: 'fr-BE', 0x813: 'nl-BE', 0x816: 'pt-PT', 0xc07: 'de-AT', 0xc09: 'en-AU', 0xc0a: 'es-ES', 0xc0c: 'fr-CA', 0x1009: 'en-CA' }
// The language of the value being drawn (format() sets it).
let L = EN

const strip = (s) => s.indexOf('.') < 0 ? s : s.replace(/0+$/, '').replace(/\.$/, '')
const sci = (s) => {
  const [m, e] = s.toLowerCase().split('e')
  return strip(m) + 'E' + (+e < 0 ? '-' : '+') + String(Math.abs(+e)).padStart(2, '0')
}

// A number with no format: as many digits as fit in eleven characters.
export function general (v) {
  if (typeof v !== 'number') return v === true ? 'TRUE' : v === false ? 'FALSE' : v == null ? '' : String(v)
  if (!isFinite(v)) return ''
  if (v === 0) return '0'
  const a = Math.abs(v)
  const sign = v < 0 ? '-' : ''
  if (Number.isInteger(a) && a < 1e11) return sign + String(a)
  const exp = Math.floor(Math.log10(a))
  let o
  if (exp >= -4 && exp <= -1) o = strip(a.toPrecision(10 + exp))
  else if (Math.abs(exp) <= 9) {
    o = strip(a.toFixed(12))
    if (o.length > 11) {
      o = a.toPrecision(10)
      o = o.length > 11 || /e/i.test(o) ? sci(a.toExponential(5)) : strip(o)
    }
  } else if (exp === 10) o = strip(a.toFixed(10).slice(0, 12))
  else {
    o = strip(a.toFixed(11))
    if (o.length > 11 || o === '0') o = sci(a.toPrecision(6))
  }
  return sign + (L.decimal === '.' ? o : o.replace('.', L.decimal))
}

// A number of fifteen digits (what Excel keeps) written out in full.
function plain (v) {
  if (v === 0) return '0'
  let s = v.toPrecision(15)
  if (s.indexOf('e') >= 0) {
    const [m, e] = s.split('e')
    const digits = m.replace('.', '')
    const exp = +e
    if (exp >= 0) s = digits.length > exp + 1 ? digits.slice(0, exp + 1) + '.' + digits.slice(exp + 1) : digits + '0'.repeat(exp + 1 - digits.length)
    else s = '0.' + '0'.repeat(-exp - 1) + digits
  }
  return s
}
// v (not negative) rounded to d decimals, half up, as [digits before the
// point, digits after it].
function rounded (v, d) {
  let [i, f = ''] = plain(v).split('.')
  if (f.length > d) {
    const up = f[d] >= '5'
    f = f.slice(0, d)
    if (up) {
      const digits = (i + f).split('')
      let k = digits.length - 1
      for (; k >= 0; k--) {
        if (digits[k] === '9') digits[k] = '0'
        else { digits[k] = String(+digits[k] + 1); break }
      }
      if (k < 0) digits.unshift('1')
      const whole = digits.join('')
      i = whole.slice(0, whole.length - d)
      f = d ? whole.slice(whole.length - d) : ''
    }
  } else f = f.padEnd(d, '0')
  return [i.replace(/^0+(?=\d)/, '') || '0', f]
}

function sections (code) {
  const out = []
  let cur = ''
  for (let i = 0; i < code.length; i++) {
    const c = code[i]
    if (c === '"') { const j = code.indexOf('"', i + 1); const end = j < 0 ? code.length - 1 : j; cur += code.slice(i, end + 1); i = end } else if (c === '\\' || c === '_' || c === '*') { cur += code.slice(i, i + 2); i++ } else if (c === '[') { const j = code.indexOf(']', i); const end = j < 0 ? code.length - 1 : j; cur += code.slice(i, end + 1); i = end } else if (c === ';') { out.push(cur); cur = '' } else cur += c
  }
  out.push(cur)
  return out
}

function tokenize (s) {
  const t = []
  const lit = (v) => { const last = t[t.length - 1]; if (last && last.k === 'lit') last.v += v; else t.push({ k: 'lit', v }) }
  let cond = null
  let lcid = 0
  for (let i = 0; i < s.length;) {
    const c = s[i]
    if (c === '"') { const j = s.indexOf('"', i + 1); const end = j < 0 ? s.length : j; lit(s.slice(i + 1, end)); i = end + 1; continue }
    if (c === '\\') { if (i + 1 < s.length) lit(s[i + 1]); i += 2; continue }
    if (c === '_') { lit(' '); i += 2; continue }
    if (c === '*') { i += 2; continue }
    if (c === '[') {
      const j = s.indexOf(']', i)
      if (j < 0) { lit(c); i++; continue }
      const inner = s.slice(i + 1, j)
      i = j + 1
      let m
      if (/^(h+|m+|s+)$/i.test(inner)) t.push({ k: 'elapsed', u: inner[0].toLowerCase(), n: inner.length })
      else if ((m = /^\$([^-]*)(-.*)?$/.exec(inner))) { if (m[1]) lit(m[1]); if (m[2]) { const id = parseInt(m[2].slice(1), 16); if (!isNaN(id)) lcid = id & 0xffff } } else if ((m = /^(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d*)?(?:e[+-]?\d+)?)$/i.exec(inner))) cond = { op: m[1], v: +m[2] }
      continue
    }
    const rest = s.slice(i, i + 7)
    if (/^general/i.test(rest)) { t.push({ k: 'general' }); i += 7; continue }
    if (/^am\/pm/i.test(rest)) { t.push({ k: 'ampm', v: s.slice(i, i + 5) }); i += 5; continue }
    if (/^a\/p/i.test(rest)) { t.push({ k: 'ampm', v: s.slice(i, i + 3), short: true }); i += 3; continue }
    if (c === '@') { t.push({ k: 'text' }); i++; continue }
    const lc = c.toLowerCase()
    if ((lc === 'e') && (s[i + 1] === '+' || s[i + 1] === '-')) { t.push({ k: 'exp', plus: s[i + 1] === '+' }); i += 2; continue }
    if (lc === 'y' || lc === 'm' || lc === 'd' || lc === 'h' || lc === 's' || lc === 'e') {
      let j = i
      while (j < s.length && s[j].toLowerCase() === lc) j++
      t.push(lc === 'e' ? { k: 'date', u: 'y', n: 4 } : { k: 'date', u: lc, n: j - i })
      i = j
      continue
    }
    if (c === '0' || c === '#' || c === '?') { t.push({ k: 'digit', v: c }); i++; continue }
    if (c === '.') { t.push({ k: 'point' }); i++; continue }
    if (c === ',') { t.push({ k: 'comma' }); i++; continue }
    if (c === '%') { t.push({ k: 'percent' }); i++; continue }
    if (c === '/') { t.push({ k: 'slash' }); i++; continue }
    lit(c)
    i++
  }
  return { tokens: t, cond, lcid }
}

const CHAR = { point: '.', comma: ',', percent: '%', slash: '/' }

// A section made ready: what kind it is and what its parts mean.
function prepare (text) {
  const { tokens, cond, lcid } = tokenize(text)
  const sec = { tokens, cond, lcid, kind: 'num' }
  const has = (k) => tokens.some((t) => t.k === k)
  if (has('date') || has('elapsed') || has('ampm')) {
    sec.kind = 'date'
    sec.twelve = has('ampm')
    sec.fraction = 0
    const dates = tokens.filter((t) => t.k === 'date' || t.k === 'elapsed')
    dates.forEach((t, i) => {
      // An m next to hours or seconds is minutes.
      if (t.k === 'date' && t.u === 'm' && t.n <= 2 && ((dates[i - 1] && dates[i - 1].u === 'h') || (dates[i + 1] && dates[i + 1].u === 's'))) t.u = 'min'
    })
    for (let i = 0; i < tokens.length; i++) {
      const t = tokens[i]
      // Zeros after the seconds are parts of a second.
      if (t.k === 'point' && tokens[i - 1] && (tokens[i - 1].u === 's') && tokens[i + 1] && tokens[i + 1].k === 'digit' && tokens[i + 1].v === '0') {
        let n = 0
        while (tokens[i + 1 + n] && tokens[i + 1 + n].k === 'digit' && tokens[i + 1 + n].v === '0') n++
        tokens.splice(i, n + 1, { k: 'frac', n: Math.min(n, 3) })
        sec.fraction = Math.max(sec.fraction, Math.min(n, 3))
      }
    }
    return sec
  }
  if (!has('digit')) {
    sec.kind = has('general') ? 'general' : has('text') ? 'text' : 'literal'
    return sec
  }
  sec.percents = tokens.filter((t) => t.k === 'percent').length
  const digitAt = tokens.map((t, i) => t.k === 'digit' ? i : -1).filter((i) => i >= 0)
  const exp = tokens.findIndex((t) => t.k === 'exp')
  if (exp >= 0 && digitAt.some((i) => i < exp) && digitAt.some((i) => i > exp)) {
    sec.kind = 'exp'
    sec.exp = exp
    return sec
  }
  const slash = tokens.findIndex((t, i) => t.k === 'slash' && tokens[i - 1] && tokens[i - 1].k === 'digit' && tokens[i + 1] && (tokens[i + 1].k === 'digit' || (tokens[i + 1].k === 'lit' && /^\d/.test(tokens[i + 1].v))))
  if (slash >= 0 && !has('point')) {
    sec.kind = 'frac'
    sec.slash = slash
    return sec
  }
  const point = tokens.findIndex((t) => t.k === 'point')
  const first = digitAt[0]
  const last = digitAt[digitAt.length - 1]
  // Commas straight after the last digit each take off three zeros; a comma
  // between digits of the whole part asks for thousands to be marked.
  sec.scale = 0
  sec.group = false
  const whole = point >= 0 ? point : tokens.length
  tokens.forEach((t, i) => {
    if (t.k !== 'comma') return
    if (i > last) { if (tokens.slice(last + 1, i).every((x) => x.k === 'comma')) sec.scale++ } else if (i > first && i < whole && digitAt.some((d) => d > i && d < whole)) sec.group = true
  })
  sec.point = point
  sec.decimals = point >= 0 ? digitAt.filter((i) => i > point).length : 0
  return sec
}

// Digits put into the placeholders of the whole part, from the right. What
// does not fit goes in front of the first placeholder.
function fillWhole (tokens, digits, group) {
  const places = tokens.filter((t) => t.k === 'digit').length
  if (!places) return tokens.map((t) => t.k === 'lit' ? t.v : t.k === 'percent' ? '%' : '').join('') + digits
  let out = ''
  let pos = 0   // how many digits have been written, from the right
  let left = places
  const digit = (d) => {
    out = d + (group && pos > 0 && pos % 3 === 0 ? L.group : '') + out
    pos++
  }
  for (let i = tokens.length - 1; i >= 0; i--) {
    const t = tokens[i]
    if (t.k === 'digit') {
      left--
      const at = digits.length - 1 - pos
      if (at >= 0) {
        digit(digits[at])
        if (left === 0) while (digits.length - 1 - pos >= 0) digit(digits[digits.length - 1 - pos])
      } else if (t.v === '0') digit('0')
      else if (t.v === '?') out = ' ' + out
    } else if (t.k === 'lit') out = t.v + out
    else if (t.k === 'percent') out = '%' + out
    else if (t.k !== 'comma') out = (CHAR[t.k] || '') + out
  }
  return out
}

function fillDecimals (tokens, digits) {
  const places = tokens.map((t, i) => t.k === 'digit' ? i : -1).filter((i) => i >= 0)
  let must = 0
  places.forEach((at, n) => { if (tokens[at].v === '0') must = n + 1 })
  let out = ''
  let n = 0
  for (const t of tokens) {
    if (t.k === 'digit') {
      const shown = n < must || /[1-9]/.test(digits.slice(n))
      out += shown ? (digits[n] || '0') : t.v === '?' ? ' ' : ''
      n++
    } else if (t.k === 'lit') out += t.v
    else if (t.k !== 'comma') out += CHAR[t.k] || ''
  }
  return out
}

function fixed (v, sec) {
  const tokens = sec.tokens
  v = v / Math.pow(1000, sec.scale)
  const [whole, dec] = rounded(v, sec.decimals)
  const digits = whole === '0' ? '' : whole
  if (sec.point < 0) return fillWhole(tokens, digits, sec.group)
  return fillWhole(tokens.slice(0, sec.point), digits, sec.group) + L.decimal + fillDecimals(tokens.slice(sec.point + 1), dec)
}

function exponent (v, sec) {
  const tokens = sec.tokens
  const mant = tokens.slice(0, sec.exp)
  const point = mant.findIndex((t) => t.k === 'point')
  const wholeTokens = point >= 0 ? mant.slice(0, point) : mant
  const decTokens = point >= 0 ? mant.slice(point + 1) : []
  const places = Math.max(1, wholeTokens.filter((t) => t.k === 'digit').length)
  const decimals = decTokens.filter((t) => t.k === 'digit').length
  let e = 0
  let whole = '0'
  let dec = ''.padEnd(decimals, '0')
  if (v !== 0) {
    const [m, x] = v.toExponential(14).split('e')
    const digits = m.replace('.', '')
    e = +x
    // With more than one place before the point the exponent moves in steps
    // of that many.
    const base = places > 1 ? Math.floor(e / places) * places : e
    const shift = e - base
    ;[whole, dec] = rounded(Number(digits.slice(0, shift + 1) + '.' + digits.slice(shift + 1)), decimals)
    e = base
    if (whole.length > (places > 1 ? places : 1)) {
      e += places > 1 ? places : 1
      ;[whole, dec] = rounded(Number('0.' + whole + dec) * Math.pow(10, whole.length - (places > 1 ? places : 1)), decimals)
    }
  }
  let out = fillWhole(wholeTokens, whole === '0' && places > 1 ? '' : whole, false)
  if (point >= 0) out += L.decimal + fillDecimals(decTokens, dec)
  const after = tokens.slice(sec.exp + 1)
  let stop = 0
  while (stop < after.length && after[stop].k === 'digit') stop++
  out += 'E' + (e < 0 ? '-' : tokens[sec.exp].plus ? '+' : '') + fillWhole(after.slice(0, stop), String(Math.abs(e)), false)
  return out + after.slice(stop).map((t) => t.k === 'lit' ? t.v : CHAR[t.k] || '').join('')
}

function fraction (v, sec) {
  const tokens = sec.tokens
  let a = sec.slash
  while (a > 0 && tokens[a - 1].k === 'digit') a--
  const numTokens = tokens.slice(a, sec.slash)
  const head = tokens.slice(0, a)
  // What follows the slash is places for the digits of a denominator (??) or
  // a denominator itself (8, 16, 100).
  let b = sec.slash + 1
  let named = ''
  let tail = []
  let denTokens = []
  while (b < tokens.length) {
    const t = tokens[b]
    if (t.k === 'digit') { named += t.v; denTokens.push(t); b++ } else if (t.k === 'lit' && /^\d/.test(t.v) && !/[?#]/.test(named)) {
      const m = /^\d+/.exec(t.v)[0]
      named += m
      if (m.length < t.v.length) { tail = [{ k: 'lit', v: t.v.slice(m.length) }]; b++; break }
      b++
    } else break
  }
  tail = tail.concat(tokens.slice(b))
  const den = /^[1-9]\d*$/.test(named) ? +named : 0
  if (den) denTokens = []
  const hasWhole = head.some((t) => t.k === 'digit')
  let whole = hasWhole ? Math.floor(v) : 0
  const f = v - whole
  let n, d
  if (den) { d = den; n = Math.round(f * d) } else {
    const most = Math.pow(10, Math.min(denTokens.length, 4)) - 1
    let best = Infinity
    n = 0; d = 1
    for (let q = 1; q <= most; q++) {
      const p = Math.round(f * q)
      const err = Math.abs(f - p / q)
      if (err < best - 1e-15) { best = err; n = p; d = q; if (err === 0) break }
    }
  }
  if (hasWhole && n === d) { whole++; n = 0 }
  const text = (list) => list.map((t) => t.k === 'lit' ? t.v : CHAR[t.k] || '').join('')
  let out = hasWhole ? fillWhole(head, whole === 0 && n !== 0 ? '' : String(whole), false) : text(head)
  if (n === 0 && hasWhole) {
    const blank = numTokens.concat(denTokens).filter((t) => t.v === '?').length
    out += blank ? ' '.repeat(blank + 1 + (den ? String(den).length : 0)) : ''
  } else {
    out += fillWhole(numTokens, String(n), false) + '/'
    const ds = String(d)
    out += den ? ds : ds + denTokens.slice(ds.length).map((t) => t.v === '?' ? ' ' : '').join('')
  }
  return out + text(tail)
}

const pad = (n, w) => String(n).padStart(w, '0')

function date (v, sec, date1904) {
  if (v < 0) return null
  let day = Math.floor(v)
  const scale = Math.pow(10, sec.fraction)
  let secs = Math.round((v - day) * 86400 * scale) / scale
  if (secs >= 86400) { secs = 0; day++ }
  const total = day * 86400 + secs
  let serial = day + (date1904 ? 1462 : 0)
  if (serial > 2958465) return null
  let y, mo, d
  // 1900 was not a leap year, and Excel says it was: day 60 is a 29th of
  // February that never was, and the days before it are one off.
  if (serial === 0) { y = 1900; mo = 0; d = 0 } else if (serial === 60) { y = 1900; mo = 1; d = 29 } else {
    const dt = new Date(Date.UTC(1899, 11, (serial < 60 ? 31 : 30) + serial))
    y = dt.getUTCFullYear(); mo = dt.getUTCMonth(); d = dt.getUTCDate()
  }
  const dow = (serial + 6) % 7
  // The names are those of the language the format names, or the reader's.
  const N = sec.lcid && LCIDS[sec.lcid] ? localeData(LCIDS[sec.lcid]) : L
  // The system's own long date and time, where the reader's is not English.
  if ((sec.lcid === 0xf800 || sec.lcid === 0xf400) && L !== EN && serial > 60) {
    try {
      const at = new Date(Date.UTC(y, mo, d, Math.floor(secs / 3600), Math.floor((secs % 3600) / 60), Math.floor(secs % 60)))
      return new Intl.DateTimeFormat(L.locale, sec.lcid === 0xf800 ? { dateStyle: 'full', timeZone: 'UTC' } : { timeStyle: 'medium', timeZone: 'UTC' }).format(at)
    } catch (e) {}
  }
  const H = Math.floor(secs / 3600)
  const M = Math.floor((secs % 3600) / 60)
  const S = Math.floor(secs % 60)
  let out = ''
  for (const t of sec.tokens) {
    if (t.k === 'lit') out += t.v
    else if (t.k === 'date') {
      if (t.u === 'y') out += t.n <= 2 ? pad(y % 100, 2) : pad(y, 4)
      else if (t.u === 'm') out += t.n === 1 ? mo + 1 : t.n === 2 ? pad(mo + 1, 2) : t.n === 3 ? N.monthsShort[mo] : t.n === 5 ? Array.from(N.months[mo])[0] : N.months[mo]
      else if (t.u === 'min') out += t.n === 1 ? M : pad(M, 2)
      else if (t.u === 'd') out += t.n === 1 ? d : t.n === 2 ? pad(d, 2) : t.n === 3 ? N.daysShort[dow] : N.days[dow]
      else if (t.u === 'h') { const h = sec.twelve ? (H % 12) || 12 : H; out += t.n === 1 ? h : pad(h, 2) } else if (t.u === 's') out += t.n === 1 ? S : pad(S, 2)
    } else if (t.k === 'frac') out += '.' + (secs - Math.floor(secs)).toFixed(t.n).slice(2)
    else if (t.k === 'ampm') {
      const s = t.short ? (H < 12 ? 'A' : 'P') : (H < 12 ? 'AM' : 'PM')
      out += t.v[0] === 'a' ? s.toLowerCase() : s
    } else if (t.k === 'elapsed') out += pad(t.u === 'h' ? Math.floor(total / 3600) : t.u === 'm' ? Math.floor(total / 60) : Math.round(total), t.n)
    else if (t.k === 'digit') out += t.v === '?' ? ' ' : t.v === '0' ? '0' : ''
    else out += CHAR[t.k] || ''
  }
  return out
}

const TEST = { '<': (a, b) => a < b, '<=': (a, b) => a <= b, '>': (a, b) => a > b, '>=': (a, b) => a >= b, '=': (a, b) => a === b, '<>': (a, b) => a !== b }
const cache = new Map()
function parsed (code) {
  let p = cache.get(code)
  if (!p) {
    p = sections(code).map(prepare)
    if (cache.size > 2000) cache.clear()
    cache.set(code, p)
  }
  return p
}

// Whether a format shows its number as a date or a time.
export const isDateFormat = (code) => parsed(code || 'General').some((s, i) => i < 3 && s.kind === 'date')

function literal (sec, value) {
  return sec.tokens.map((t) => t.k === 'lit' ? t.v : t.k === 'text' ? value : CHAR[t.k] || '').join('')
}

// The text of a value in a format. `value` is a number, a string or a
// boolean. `options` is { date1904, locale }: whether the workbook counts its
// days from 1904, and whose decimal point and month names to write with
// ('de-DE'; English as in the United States when not given). For the first
// alone, true can be given in its place.
export function format (value, code, options = false) {
  const date1904 = typeof options === 'object' && options ? !!options.date1904 : !!options
  L = localeData(typeof options === 'object' && options ? options.locale : undefined)
  if (value == null || value === '') return ''
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (!code || /^general$/i.test(code)) return general(value)
  let secs
  try { secs = parsed(code) } catch (e) { return general(value) }
  if (typeof value === 'string') {
    // The fourth part is for text; so is a lone part with an @ in it.
    // (An empty fourth part hides text, as ;;; hides everything.)
    if (secs[3]) return literal(secs[3], value)
    return secs.length === 1 && secs[0].kind === 'text' ? literal(secs[0], value) : value
  }
  if (!isFinite(value)) return ''
  const nums = secs.length === 4 || (secs.length > 1 && secs[secs.length - 1].kind === 'text') ? secs.slice(0, secs.length === 4 ? 3 : secs.length - 1) : secs
  if (!nums.length) return general(value)
  let sec
  let signed = false   // whether the number's own minus sign is to be drawn
  if (nums.some((s) => s.cond)) {
    const ok = (s) => s && s.cond && TEST[s.cond.op](value, s.cond.v)
    if (ok(nums[0])) sec = nums[0]
    else if (ok(nums[1])) sec = nums[1]
    else if (nums[0].cond && nums[1] && nums[1].cond) sec = nums[2]
    else if (nums[0].cond) sec = nums[1] && !nums[1].cond ? nums[1] : nums[2]
    else sec = value > 0 || !nums[2] ? nums[0] : value < 0 ? nums[1] : nums[2]
    if (!sec) return value < 0 ? '-' + general(-value) : general(value)
    signed = value < 0 && !(sec === nums[1] && !nums[0].cond)
  } else if (nums.length === 1) { sec = nums[0]; signed = value < 0 } else if (nums.length === 2) sec = value >= 0 ? nums[0] : nums[1]
  else sec = value > 0 ? nums[0] : value < 0 ? nums[1] : nums[2]
  if (sec.kind === 'general') return sec.tokens.map((t) => t.k === 'lit' ? t.v : t.k === 'general' ? general(signed || sec === nums[0] ? value : Math.abs(value)) : '').join('')
  if (sec.kind === 'text') return literal(sec, general(value))
  if (sec.kind === 'date') {
    const out = date(value, sec, date1904)
    return out == null ? general(value) : out
  }
  // Words in the place of a number have no sign.
  if (sec.kind === 'literal') return literal(sec, '')
  let v = Math.abs(value) * Math.pow(100, sec.percents)
  // A number of fifteen digits is all Excel keeps.
  v = +v.toPrecision(15)
  const out = sec.kind === 'exp' ? exponent(v, sec) : sec.kind === 'frac' ? fraction(v, sec) : fixed(v, sec)
  // The sign stays when the number rounds to nothing, as it does in Excel
  // (-0.4 as a whole number is -0).
  return signed ? '-' + out : out
}
