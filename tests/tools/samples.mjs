// Runs the clipboard reader over every sample of clipboard HTML in
// tests/corpus and says what came of it.
// node tests/tools/samples.mjs [filter] [--show] [--raw]
import { chromium } from '@playwright/test'
import { readFileSync, readdirSync, statSync } from 'node:fs'
import { spawn } from 'node:child_process'
import { join } from 'node:path'

const filter = process.argv[2] && !process.argv[2].startsWith('--') ? process.argv[2] : ''
const show = process.argv.includes('--show')
const list = []
const walk = (d) => { for (const n of readdirSync(d)) { const p = join(d, n); if (statSync(p).isDirectory()) walk(p); else if (/\.html$/.test(n) && !/^(expected|model|normalized)/.test(n) && !/\/manual\/|\/_helpers\//.test(p)) list.push(p) } }
walk('tests/corpus/ckeditor4/tests/plugins')
walk('tests/corpus/ckeditor5/packages/ckeditor5-paste-from-office/tests/_data')

const port = 5189
const server = spawn('node', ['demo/server.js'], { env: { ...process.env, PORT: String(port), EXIT_WITH_PARENT: '1' }, stdio: ['pipe', 'pipe', 'inherit'] })
await new Promise((resolve) => server.stdout.once('data', resolve))
const browser = await chromium.launch()
const page = await browser.newPage()
page.on('pageerror', (e) => console.error('page error:', e.message))
await page.goto('http://localhost:' + port + '/')
await page.waitForFunction(() => window.office)
const by = {}
for (const path of list.sort()) {
  if (filter && !path.includes(filter)) continue
  const html = readFileSync(path, 'utf8')
  const res = await page.evaluate(({ html, styles }) => {
    try { return { source: window.office.officeSource(html), out: window.office.officeToHTML(html, { styles }) } } catch (e) { return { error: e.message } }
  }, { html, styles: process.argv.includes('--default') ? undefined : 'keep' })
  const name = path.replace(/^.*tests\/plugins\//, '').replace(/^.*tests\/_data\//, 'cke5/')
  if (res.error) { console.log('ERROR ' + name + ': ' + res.error); continue }
  by[res.source] = (by[res.source] || 0) + 1
  const bad = /mso-|class=|<o:p|<!--|<font|<div|<b>|<i>|file:\/\/|<script|\son\w+=/.exec(res.out)
  if (bad) console.log('UNCLEAN ' + name + ': ' + bad[0])
  if (show) console.log('== ' + name + ' [' + res.source + ']\n' + res.out.replace(/(data:image\/\w+;base64,)[A-Za-z0-9+/=]{40,}/g, '$1…') + '\n')
}
console.log(JSON.stringify(by))
await browser.close()
server.kill()
