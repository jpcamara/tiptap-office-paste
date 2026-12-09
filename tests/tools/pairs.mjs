// Compares, for every sample that has both, what the clipboard HTML Word made
// of a document gives with what the .docx of the same document gives.
// node tests/tools/pairs.mjs [filter] [--show]
import { chromium } from '@playwright/test'
import { readFileSync, readdirSync, statSync, existsSync } from 'node:fs'
import { spawn } from 'node:child_process'
import { join } from 'node:path'
import { sameHTML } from './normal.mjs'

const root = 'tests/corpus/ckeditor5/packages/ckeditor5-paste-from-office/tests/_data'
const filter = process.argv[2] && !process.argv[2].startsWith('--') ? process.argv[2] : ''
const show = process.argv.includes('--show')
const dirs = []
const walk = (d) => { for (const n of readdirSync(d)) { const p = join(d, n); if (statSync(p).isDirectory()) walk(p) } if (readdirSync(d).some((n) => /\.docx$/.test(n))) dirs.push(d) }
walk(root)

const port = 5189
const server = spawn('node', ['demo/server.js'], { env: { ...process.env, PORT: String(port), EXIT_WITH_PARENT: '1' }, stdio: ['pipe', 'pipe', 'inherit'] })
await new Promise((resolve) => server.stdout.once('data', resolve))
const browser = await chromium.launch()
const page = await browser.newPage()
page.on('pageerror', (e) => console.error('page error:', e.message))
await page.goto('http://localhost:' + port + '/')
await page.waitForFunction(() => window.office)
let same = 0; let differ = 0
const strip = (s) => s.replace(/(data:image\/\w+;base64,)[A-Za-z0-9+/=]{40,}/g, '$1…')
for (const dir of dirs.sort()) {
  if (filter && !dir.includes(filter)) continue
  const names = readdirSync(dir)
  const docx = names.find((n) => /\.docx$/.test(n))
  for (const input of names.filter((n) => /^input.*\.html$/.test(n))) {
    const kind = input.replace(/^input\.?|\.html$/g, '')
    const rtfName = names.find((n) => /^input.*chrome.*\.rtf$/.test(n)) || names.find((n) => /^input.*\.rtf$/.test(n))
    const rtf = rtfName && !/safari/.test(input) ? readFileSync(join(dir, rtfName), 'latin1') : ''
    const out = await page.evaluate(async ({ html, rtf, b64 }) => {
      const o = { styles: ['color', 'highlight', 'align'] }
      let a, b
      try { a = window.office.toHTML(window.office.officeToModel(html, { rtf }), o) } catch (e) { a = 'ERROR ' + e.message }
      try { const mod = await window.office.docx(); b = window.office.toHTML(mod.docxToModel(Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))), o) } catch (e) { b = 'ERROR ' + e.message }
      return { a, b }
    }, { html: readFileSync(join(dir, input), 'utf8'), rtf, b64: readFileSync(join(dir, docx)).toString('base64') })
    if (sameHTML(out.a) === sameHTML(out.b)) { same++; continue }
    differ++
    console.log('DIFFER ' + dir.replace(root + '/', '') + ' [' + kind + ']')
    if (show) console.log('  clip: ' + strip(out.a).slice(0, 1800) + '\n  docx: ' + strip(out.b).slice(0, 1800))
  }
}
console.log(same + ' the same, ' + differ + ' differ')
await browser.close()
server.kill()
