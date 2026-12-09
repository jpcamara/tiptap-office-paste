// Like pairs.mjs, for the samples laid out the other way (CKEditor 4's):
// <Fixture>/<Fixture>.docx beside <Fixture>/<word version>/<browser>.html.
// node tests/tools/pairs4.mjs [filter] [--show]
import { chromium } from '@playwright/test'
import { readFileSync, readdirSync, statSync, existsSync } from 'node:fs'
import { spawn } from 'node:child_process'
import { join } from 'node:path'
import { sameHTML } from './normal.mjs'

const filter = process.argv[2] && !process.argv[2].startsWith('--') ? process.argv[2] : ''
const show = process.argv.includes('--show')
const pairs = []
const walk = (d) => {
  const names = readdirSync(d)
  const file = names.find((n) => /\.(docx|xlsx)$/.test(n))
  for (const n of names) {
    const p = join(d, n)
    if (!statSync(p).isDirectory()) continue
    if (file) for (const b of readdirSync(p)) if (/^(chrome|firefox|safari|datatransfer)\.html$/.test(b)) pairs.push({ file: join(d, file), input: join(p, b) })
    walk(p)
  }
}
walk('tests/corpus/ckeditor4/tests/plugins')
const port = 5189
const server = spawn('node', ['demo/server.js'], { env: { ...process.env, PORT: String(port), EXIT_WITH_PARENT: '1' }, stdio: ['pipe', 'pipe', 'inherit'] })
await new Promise((resolve) => server.stdout.once('data', resolve))
const browser = await chromium.launch()
const page = await browser.newPage()
await page.goto('http://localhost:' + port + '/')
await page.waitForFunction(() => window.office)
let same = 0; let differ = 0
const strip = (s) => s.replace(/(data:image\/\w+;base64,)[A-Za-z0-9+/=]{40,}/g, '$1…')
for (const pair of pairs) {
  if (filter && !pair.input.includes(filter)) continue
  const kind = /\.docx$/.test(pair.file) ? 'docx' : 'xlsx'
  const out = await page.evaluate(async ({ html, b64, kind }) => {
    let a, b
    try { a = window.office.officeToHTML(html) } catch (e) { a = 'ERROR ' + e.message }
    try { const mod = await window.office[kind](); const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)); b = kind === 'docx' ? mod.docxToHTML(bytes) : mod.xlsxToHTML(bytes) } catch (e) { b = 'ERROR ' + e.message }
    return { a, b }
  }, { html: readFileSync(pair.input, 'utf8'), b64: readFileSync(pair.file).toString('base64'), kind })
  if (sameHTML(out.a) === sameHTML(out.b)) { same++; continue }
  differ++
  console.log('DIFFER ' + pair.input.replace(/^.*_fixtures\//, ''))
  if (show) console.log('  clip: ' + strip(out.a).slice(0, 1500) + '\n  file: ' + strip(out.b).slice(0, 1500))
}
console.log(same + ' the same, ' + differ + ' differ')
await browser.close()
server.kill()
