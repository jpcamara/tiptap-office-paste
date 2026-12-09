// Number formats: a value and a format code give the text Excel shows.
// No browser is needed for these.
import { test, expect } from '@playwright/test'
import { createRequire } from 'node:module'
import { format, general, isDateFormat, builtinFormat, localeData } from '../src/files/numfmt.js'
import { FORMATS, VALUES, TEXTS } from './tools/formats.mjs'

const table = (name, rows) => test(name, () => {
  for (const [value, code, expected] of rows) expect.soft(format(value, code), JSON.stringify(value) + ' as ' + code).toBe(expected)
})

table('no format: as many digits as fit', [
  [0, 'General', '0'], [1, 'General', '1'], [-1.5, 'General', '-1.5'], [0.1 + 0.2, 'General', '0.3'], [1234567.891234, 'General', '1234567.891'],
  [12345678901, 'General', '12345678901'], [123456789012, 'General', '1.23457E+11'], [0.000123456789012, 'General', '0.000123457'], [0.0000123456, 'General', '1.23456E-05'],
  [1e20, 'General', '1E+20'], [1 / 3, 'General', '0.333333333'], [100, '', '100'], [true, 'General', 'TRUE'], ['abc', 'General', 'abc'], [null, '0.00', '']
])

table('digits, decimals and thousands', [
  [1234.5, '0', '1235'], [1234.5, '0.00', '1234.50'], [1234.5, '#,##0', '1,235'], [1234567.891, '#,##0.00', '1,234,567.89'], [0, '#,##0.00', '0.00'], [999.995, '#,##0.00', '1,000.00'],
  [0.5, '#', '1'], [0.4, '#', ''], [0.5, '#.##', '.5'], [5, '#.##', '5.'], [5, '0.0#', '5.0'], [5.25, '0.0#', '5.25'], [5.5, '?.??', '5.5 '], [7, '000', '007'], [1234, '000', '1234'],
  [1.005, '0.00', '1.01'], [2.5, '0', '3'], [-2.5, '0', '-3'], [-0.4, '0', '-0'], [-1234.5, '#,##0.00', '-1,234.50'], [123456789, '#,##0,', '123,457'], [123456789, '0.0,,', '123.5'], [1500, '#,"K"', '2K'], [1500000, '0.00,,"M"', '1.50M'],
  [123456789, '000-00-0000', '123-45-6789'], [5551234567, '(###) ###-####', '(555) 123-4567'], [1e15, '0', '1000000000000000'], [0.1 + 0.2, '0.000000000000000', '0.300000000000000']
])

table('percentages, exponents and fractions', [
  [0.256, '0%', '26%'], [0.256, '0.0%', '25.6%'], [1, '0.00%', '100.00%'], [-0.5, '0%', '-50%'],
  [12345, '0.00E+00', '1.23E+04'], [0.00012345, '0.00E+00', '1.23E-04'], [12345, '0.0E-0', '1.2E4'], [0, '0.00E+00', '0.00E+00'], [12345, '##0.0E+0', '12.3E+3'], [9.999, '0.00E+00', '1.00E+01'],
  [0.5, '# ?/?', ' 1/2'], [2.75, '# ?/?', '2 3/4'], [3, '# ?/?', '3    '], [0.3333, '# ??/??', '  1/3 '], [2.5, '# ?/8', '2 4/8'], [0.3125, '# ??/16', '  5/16'], [1.5, '?/?', '3/2'], [0.25, '# ??/100', '25/100'.padStart(7)]
])

table('the parts of a format: positive, negative, zero and text', [
  [5, '0;(0)', '5'], [-5, '0;(0)', '(5)'], [0, '0;(0)', '0'], [0, '0;(0);"-"', '-'], [-5, '0.00;[Red]-0.00', '-5.00'], [-5, '0;0', '5'], [-5, '#,##0_);[Red](#,##0)', '(5)'], [5, '#,##0_);[Red](#,##0)', '5 '],
  ['abc', '0;0;0;"<"@">"', '<abc>'], ['abc', '0.00', 'abc'], ['abc', '@', 'abc'], ['abc', ';;;', ''], [5, ';;;', ''], [5, '"Total: "0', 'Total: 5'], [5, '0" units"', '5 units'], [5, '0\\ \\k\\g', '5 kg'],
  [150, '[>=100]"high";[<50]"low";"mid"', 'high'], [20, '[>=100]"high";[<50]"low";"mid"', 'low'], [70, '[>=100]"high";[<50]"low";"mid"', 'mid'], [1500, '[>999]0.0,"K";0', '1.5K'], [500, '[>999]0.0,"K";0', '500'],
  [1234.5, '"$"#,##0.00', '$1,234.50'], [1234.5, '[$€-407] #,##0.00', '€ 1,234.50'], [1234.5, '#,##0.00 [$kr-41D]', '1,234.50 kr'], [-1234.5, '$#,##0.00;($#,##0.00)', '($1,234.50)'],
  [1234.5, '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)', ' $1,234.50 '], [0, '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)', ' $-   '], [-3, '[Blue]0;[Red]-0', '-3']
])

table('dates and times', [
  [45292, 'm/d/yyyy', '1/1/2024'], [45292, 'yyyy-mm-dd', '2024-01-01'], [45292, 'd-mmm-yy', '1-Jan-24'], [45292, 'dddd, mmmm d, yyyy', 'Monday, January 1, 2024'], [45292, 'ddd', 'Mon'], [45292, 'mmmmm', 'J'], [45292, 'yy', '24'], [45292, 'DD.MM.YYYY', '01.01.2024'],
  [45292.75, 'h:mm', '18:00'], [45292.75, 'h:mm AM/PM', '6:00 PM'], [45292.5, 'hh:mm:ss am/pm', '12:00:00 pm'], [45292.000011574, 'h:mm:ss', '0:00:01'], [0.5006944444, 'h:mm', '12:01'], [45292.75, 'm/d/yyyy h:mm', '1/1/2024 18:00'], [45292.75, 'yyyy-mm-dd"T"hh:mm:ss', '2024-01-01T18:00:00'],
  [1.5, '[h]:mm', '36:00'], [1.5, '[h]:mm:ss', '36:00:00'], [0.0424, '[m]', '61'], [0.001, '[s]', '86'], [0.75, 'mm:ss', '00:00'], [0.0007, 'mm:ss', '01:00'], [0.00070602, 'mm:ss.0', '01:01.0'], [0.123456, 'h:mm:ss.000', '2:57:46.598'],
  // The 29th of February 1900 that never was, and the days before it.
  [60, 'yyyy-mm-dd', '1900-02-29'], [59, 'yyyy-mm-dd', '1900-02-28'], [61, 'yyyy-mm-dd', '1900-03-01'], [1, 'yyyy-mm-dd dddd', '1900-01-01 Sunday'], [0, 'm/d/yyyy', '1/0/1900'],
  // The last second of a day rounds into the next.
  [45291.9999999, 'yyyy-mm-dd hh:mm:ss', '2024-01-01 00:00:00'], [45292, '[$-409]mmmm d, yyyy;@', 'January 1, 2024'], [45292, 'yyyy"年"m"月"d"日"', '2024年1月1日'],
  // A number that is no date is shown as the number.
  [-1, 'm/d/yyyy', '-1'], [3000000, 'm/d/yyyy', '3000000']
])

test('days counted from 1904', () => {
  expect(format(0, 'yyyy-mm-dd', true)).toBe('1904-01-01')
  expect(format(43830, 'm/d/yyyy', true)).toBe('1/1/2024')
})

test('which formats are dates, and the formats that have a number', () => {
  for (const code of ['m/d/yyyy', 'h:mm', '[h]:mm', 'yyyy', 'd-mmm', 'mm:ss.0', 'AM/PM', '[$-409]d mmm;@']) expect.soft(isDateFormat(code), code).toBe(true)
  for (const code of ['General', '0.00', '#,##0', '"day"0', '0 "months"', '@', '[Red]0', '0.0E+0', '\\d0']) expect.soft(isDateFormat(code), code).toBe(false)
  expect(builtinFormat(14)).toBe('m/d/yyyy')
  expect(builtinFormat(4)).toBe('#,##0.00')
  expect(builtinFormat(30)).toBe('m/d/yyyy')
  expect(builtinFormat(999)).toBe('General')
  expect(general(0.1 + 0.2)).toBe('0.3')
})

test('no format code, however odd, makes it throw or hang', () => {
  const odd = ['', ';', ';;;;;;', '[', ']', '[[[', '"', '"unclosed', '\\', '_', '*', '0_', '0*', '[>]0', '[>=x]0', '[h', '/', '//', '?/', '/?', '# /', '0/0', 'E+', '0E+', 'E+0', '.', '..', ',', ',,,', '%', '%%%', '@@', '@0', 'General0', 'ggg', 'bbbb', 'yyyyyyyy', 'mmmmmmmm', '[$', '[$-', '[$-409', '0'.repeat(400), '#,'.repeat(200), '[Red][Blue][>5]0;[<3]0;0;@;@']
  for (const code of odd) {
    for (const v of [0, 1, -1, 0.5, 1e21, 1e-21, 45292.5, NaN, Infinity, 'text', true]) {
      const out = format(v, code)
      expect.soft(typeof out, JSON.stringify(code)).toBe('string')
    }
  }
})

// Another formatter, written by other people, agrees on most of a large grid
// of formats and values. Where the two differ, Excel was the judge when this
// one was written: halves round away from zero here (2.5 → 3, 1.005 → 1.01,
// as in Excel) where the other rounds as JavaScript does; the sign of a
// negative number stays when it rounds to nothing; fractions are the nearest
// ones; and some codes the other does not take at all.
test('agrees with SheetJS\'s formatter on the common ground', () => {
  const SSF = createRequire(import.meta.url)('ssf')
  const halfway = (v) => typeof v === 'number' && [0, 1, 2, 3, 4].some((k) => { const x = Math.abs(v) * Math.pow(10, k); return Math.abs(x - Math.floor(x) - 0.5) < 1e-9 })
  const plain = FORMATS.filter((f) => !/a\/p|d\.m/.test(f) && (isDateFormat(f) || !/\?|\/|\[[<>=]|E[+-]|^#|"x"@|General;|,[,"]|0,$|^;;;|-00-|###\)/.test(f)))
  let same = 0
  const differ = []
  for (const f of plain) {
    for (const v of [...VALUES, ...TEXTS]) {
      if (halfway(v) || (typeof v === 'number' && (Math.abs(v) >= 1e15 || (isDateFormat(f) && (v < 0 || v > 2958465 || v === 43831.9999999))))) continue
      let theirs
      try { theirs = SSF.format(f, v) } catch (e) { continue }
      const ours = format(v, f)
      if (ours === theirs) same++
      else differ.push(JSON.stringify(f) + ' ' + JSON.stringify(v) + ': ' + JSON.stringify(ours) + ' / ' + JSON.stringify(theirs))
    }
  }
  expect(differ).toEqual([])
  expect(same).toBeGreaterThan(3500)
})

test('numbers and dates as another language writes them', () => {
  const de = { locale: 'de-DE' }
  expect(format(1234567.891, '#,##0.00', de)).toBe('1.234.567,89')
  expect(format(1234.5, 'General', de)).toBe('1234,5')
  expect(format(0.256, '0.0%', de)).toBe('25,6%')
  expect(format(12345, '0.00E+00', de)).toBe('1,23E+04')
  expect(format(-1234.5, '#,##0.00 "EUR";[Red]-#,##0.00 "EUR"', de)).toBe('-1.234,50 EUR')
  expect(format(45292, 'dddd, d. mmmm yyyy', de)).toBe('Montag, 1. Januar 2024')
  expect(format(45292, 'ddd d mmm', de)).toMatch(/^Mo\.? 1 Jan\.?$/)
  // The system's short date: the order each language has.
  expect(builtinFormat(14, 'de-DE')).toBe('d\\.m\\.yyyy')
  expect(format(45292, builtinFormat(14, 'de-DE'), de)).toBe('1.1.2024')
  expect(format(45292, builtinFormat(14, 'en-GB'), { locale: 'en-GB' })).toBe('01/01/2024')
  expect(format(45292.75, builtinFormat(22, 'en-GB'), { locale: 'en-GB' })).toBe('01/01/2024 18:00')
  expect(format(45292, builtinFormat(14))).toBe('1/1/2024')
  // A format can name the language of its own month and day names.
  expect(format(45292, '[$-40C]d mmmm yyyy')).toBe('1 janvier 2024')
  expect(format(45292, '[$-407]mmmm', { locale: 'fr-FR' })).toBe('Januar')
  expect(format(45292, '[$-409]mmmm d, yyyy', de)).toBe('January 1, 2024')
  // The system's long date is the format's own pattern in English, and the
  // reader's long date elsewhere.
  expect(format(45292, '[$-F800]dddd, mmmm dd, yyyy')).toBe('Monday, January 01, 2024')
  expect(format(45292, '[$-F800]dddd, mmmm dd, yyyy', de)).toBe('Montag, 1. Januar 2024')
  // The workbook's days counted from 1904, with a language.
  expect(format(43830, 'd. mmmm yyyy', { locale: 'de-DE', date1904: true })).toBe('1. Januar 2024')
  // A language the browser does not know is English.
  expect(localeData('not a locale').decimal).toBe('.')
  expect(format(1234.5, '#,##0.00', { locale: 'not a locale' })).toBe('1,234.50')
  // And the language of one call does not stay for the next.
  expect(format(1234.5, '#,##0.00')).toBe('1,234.50')
  expect(general(1234.5)).toBe('1234.5')
})
