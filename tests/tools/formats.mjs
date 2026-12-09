// Compares numfmt.js with SheetJS's formatter (the ssf package) over many
// formats and values. node tests/tools/formats.mjs [--show]
import { format, isDateFormat } from '../../src/files/numfmt.js'
import { createRequire } from 'node:module'
const SSF = createRequire(import.meta.url)('ssf')
export const FORMATS = [
  'General', '0', '0.00', '#,##0', '#,##0.00', '0%', '0.00%', '0.0%', '0.00E+00', '##0.0E+0', '0.0E+0', '0E+00', '0.000E-00',
  '#,##0 ;(#,##0)', '#,##0 ;[Red](#,##0)', '#,##0.00;(#,##0.00)', '#,##0.00;[Red](#,##0.00)', '0;-0;"zero"', '0.0;(0.0);"-"', '0.00;[Red]-0.00',
  '"$"#,##0.00', '$#,##0', '$#,##0.00;($#,##0.00)', '[$€-407] #,##0.00', '#,##0.00 [$€-1]', '[$£-809]#,##0', '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)', '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  '#', '#.#', '#.##', '0.#', '#.0', '#.00', '0.0#', '0.00##', '?.??', '???.???', '000', '00000', '000-00-0000', '(###) ###-####', '#,###', '#,##0,', '#,##0,,', '0.0,', '0.00,,"M"', '#,"K"', '#.000,"K"',
  '0 "units"', '"Total: "0', '0.0"%"', '0\\ \\k\\g', '+0;-0;0', '[>=100]"big";[<0]"neg";"small"', '[<1]0.00;[>=1000]#,##0;0.0', '[>999999]#,,"M";[>999]#,"K";#', '[=1]"one";[=2]"two";0',
  '# ?/?', '# ??/??', '# ???/???', '?/?', '# ?/2', '# ?/4', '# ?/8', '# ??/16', '# ??/100', '#/#',
  'm/d/yyyy', 'd-mmm-yy', 'd-mmm', 'mmm-yy', 'h:mm AM/PM', 'h:mm:ss AM/PM', 'h:mm', 'h:mm:ss', 'm/d/yyyy h:mm', 'mm:ss', '[h]:mm:ss', 'mm:ss.0', '[mm]:ss', '[s]', '[h]', 'yyyy-mm-dd', 'yyyy-mm-dd hh:mm:ss', 'dd/mm/yyyy', 'dddd, mmmm d, yyyy', 'ddd d mmm', 'mmmm yyyy', 'mmmmm', 'yy', 'yyyy', 'd', 'dd', 'm', 'mm', 'hh', 'ss', 'h AM/PM', 'hh:mm:ss.00', 'h:mm:ss.000', 'h:mm a/p', 'd.m.yy', 'yyyy"年"m"月"d"日"', 'mm/dd/yy;@', '[$-409]mmmm d, yyyy;@', '[$-F800]dddd, mmmm dd, yyyy', '[$-409]h:mm AM/PM;@', 'd/m/yy h:mm',
  '@', '"x"@"y"', '0;0;0;"text: "@', 'General;General;General;@', '0.00;-0.00;0.00;[Red]@', ';;;', '0;;', '"only"'
]
export const VALUES = [0, 1, -1, 2, 0.5, -0.5, 0.1, 0.125, 0.25, 1 / 3, 2 / 3, 0.999, 0.9999, 1.005, 1.5, 2.5, -2.5, 9.99, 9.995, 10, 12, 99.5, 100, 123.456, -123.456, 999, 999.9, 1000, 1234, 1234.5, 1234.5678, -1234.5678, 12345, 123456, 999999, 1000000, 1234567.891, 12345678, 123456789, 1234567890, 12345678901, 123456789012, 1e15, 1.5e20, 1e-5, 0.000123, 0.00000123, 0.05, 0.005, 0.0005, 5551234, 5551234567, 123456789.123, 3.14159265358979, 2.71828182845905,
  59, 60, 61, 367, 25569, 36526, 36526.5, 38353.75, 40000.123456, 43831, 43831.999, 43831.99999, 43831.9999999, 44196.25, 44561.000011574, 45000.5006944444, 45292.75, 0.75, 0.0006944444, 1.25, 2.999988, 50000.4999]
export const TEXTS = ['abc', '', 'Hello world', '123']

const show = process.argv.includes('--show')
if (import.meta.url === 'file://' + process.argv[1]) {
  let same = 0; const diffs = []
  for (const f of FORMATS) {
    for (const v of [...VALUES, ...TEXTS, true, false]) {
      // A date that is not one: Excel fills the cell with #, the other
      // formatter gives nothing, and this one gives the number.
      if (typeof v === 'number' && isDateFormat(f) && (v < 0 || v > 2958465)) continue
      let theirs, ours
      try { theirs = SSF.format(f, v) } catch (e) { theirs = 'THROWS' }
      try { ours = format(v, f) } catch (e) { ours = 'OURS THROWS ' + e.message }
      if (ours === theirs) same++
      else diffs.push([f, v, ours, theirs])
    }
  }
  console.log(same + ' the same, ' + diffs.length + ' differ')
  const by = new Map()
  for (const d of diffs) { if (!by.has(d[0])) by.set(d[0], []); by.get(d[0]).push(d) }
  for (const [f, list] of by) console.log(JSON.stringify(f) + ': ' + list.length + (show ? '\n' + list.slice(0, 6).map((d) => '    ' + JSON.stringify(d[1]) + ' ours ' + JSON.stringify(d[2]) + ' theirs ' + JSON.stringify(d[3])).join('\n') : ''))
}
