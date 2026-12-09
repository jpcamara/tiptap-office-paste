// node tests/tools/show.mjs <file.docx | file.xlsx | clipboard.html [clipboard.rtf]> ...
// Prints the HTML this package makes of each file, in a real browser.
// The demo has to be built (npm run build:demo).
import { chromium } from '@playwright/test'
import { readFileSync } from 'node:fs'
import { spawn } from 'node:child_process'

const port = 5189
const server = spawn('node', ['demo/server.js'], { env: { ...process.env, PORT: String(port), EXIT_WITH_PARENT: '1' }, stdio: ['pipe', 'pipe', 'inherit'] })
await new Promise((resolve) => server.stdout.once('data', resolve))
const browser = await chromium.launch()
const page = await browser.newPage()
page.on('pageerror', (e) => console.error('page error:', e.message))
await page.goto('http://localhost:' + port + '/')
await page.waitForFunction(() => window.office)
const args = process.argv.slice(2)
const text = args.includes('--text')
for (let i = 0; i < args.length; i++) {
  const path = args[i]
  if (path.startsWith('--')) continue
  let out
  try {
    if (/\.(docx|docm|xlsx|xlsm)$/i.test(path)) {
      const kind = /\.(docx|docm)$/i.test(path) ? 'docx' : 'xlsx'
      out = await page.evaluate(async ({ b64, kind, text }) => {
        const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))
        const mod = await window.office[kind]()
        const blocks = kind === 'docx' ? mod.docxToModel(bytes) : mod.xlsxToModel(bytes)
        return text ? window.office.toText(blocks).join('\n') : window.office.toHTML(blocks, { styles: ['color', 'highlight', 'align', 'cellBackground'] })
      }, { b64: readFileSync(path).toString('base64'), kind, text })
    } else {
      const rtf = args[i + 1] && /\.rtf$/i.test(args[i + 1]) ? readFileSync(args[++i], 'latin1') : ''
      out = await page.evaluate(({ html, rtf, text }) => {
        const blocks = window.office.officeToModel(html, { rtf })
        return text ? window.office.toText(blocks).join('\n') : window.office.toHTML(blocks, { styles: ['color', 'highlight', 'align', 'cellBackground'] })
      }, { html: readFileSync(path, 'utf8'), rtf, text })
    }
  } catch (e) { out = 'ERROR ' + e.message.split('\n')[0] }
  console.log('== ' + path + '\n' + out.replace(/(data:image\/\w+;base64,)[A-Za-z0-9+/=]{40,}/g, '$1…') + '\n')
}
await browser.close()
server.kill()
