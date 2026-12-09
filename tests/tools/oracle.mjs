// Compares the two file readers with other people's, over every file in the
// corpus folders: the text of a .docx with mammoth's, and the text of every
// cell of an .xlsx with SheetJS's. node tests/tools/oracle.mjs docx|xlsx [filter] [--show]
import { chromium } from '@playwright/test'
import { readFileSync, readdirSync, statSync } from 'node:fs'
import { spawn } from 'node:child_process'
import { join } from 'node:path'
import { createRequire } from 'node:module'
const require = createRequire(import.meta.url)

const kind = process.argv[2]
const filter = process.argv[3] && !process.argv[3].startsWith('--') ? process.argv[3] : ''
const show = process.argv.includes('--show')
const files = []
const walk = (d) => { for (const n of readdirSync(d)) { const p = join(d, n); if (statSync(p).isDirectory()) walk(p); else if (new RegExp('\\.' + kind + '$', 'i').test(n) && (!filter || p.includes(filter))) files.push(p) } }
walk('tests/corpus')

const port = 5189
const server = spawn('node', ['demo/server.js'], { env: { ...process.env, PORT: String(port), EXIT_WITH_PARENT: '1' }, stdio: ['pipe', 'pipe', 'inherit'] })
await new Promise((resolve) => server.stdout.once('data', resolve))
process.on('exit', () => server.kill())
const browser = await chromium.launch()
let page
const open = async () => {
  if (page) await page.close().catch(() => {})
  page = await browser.newPage()
  await page.goto('http://localhost:' + port + '/')
  await page.waitForFunction(() => window.office)
}
await open()
// SheetJS says a lot about zips it does not like.
console.error = () => {}
const norm = (s) => s.replace(/[\s\u00a0]+/g, ' ').trim()
const tally = { same: 0, differ: 0, bothFail: 0, oursFail: 0, theirsFail: 0 }

for (const path of files.sort()) {
  const buf = readFileSync(path)
  // The files made to break readers are tried in the tests, not here: the
  // other readers do not all survive them.
  if (buf.length > 4 * 1024 * 1024 || /poc-/.test(path)) continue
  let theirs, theirError
  try {
    if (kind === 'docx') {
      const mammoth = require('mammoth')
      theirs = norm((await mammoth.extractRawText({ buffer: buf })).value)
    } else {
      const XLSX = require('xlsx')
      // The short date of the system, which SheetJS writes with two digits
      // for the year and Excel in English with four.
      XLSX.SSF.load('m/d/yyyy', 14)
      XLSX.SSF.load('m/d/yyyy h:mm', 22)
      const wb = XLSX.read(buf, { cellNF: true, cellDates: false })
      theirs = {}
      wb.SheetNames.forEach((name, i) => {
        if (wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets[i] && wb.Workbook.Sheets[i].Hidden) return
        const ws = wb.Sheets[name]
        const cells = {}
        for (const ref of Object.keys(ws)) {
          if (ref[0] === '!') continue
          const c = ws[ref]
          const w = c.w !== undefined ? c.w : c.v !== undefined ? String(c.v) : ''
          if (norm(w)) cells[ref] = norm(w)
        }
        theirs[name] = cells
      })
    }
  } catch (e) { theirError = e.message.split('\n')[0] }
  const ours = await Promise.race([new Promise((resolve) => setTimeout(() => resolve({ crashed: 'took more than 30 seconds' }), 30000)), page.evaluate(async ({ b64, kind }) => {
    const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))
    try {
      if (kind === 'docx') {
        const mod = await window.office.docx()
        return { text: window.office.toText(mod.docxToModel(bytes)).join(' ') }
      }
      const mod = await window.office.xlsx()
      return { cells: mod.xlsxCells(bytes) }
    } catch (e) { return { error: e.message } }
  }, { b64: buf.toString('base64'), kind }).catch((e) => ({ crashed: e.message.split('\n')[0] }))])
  const name = path.replace('tests/corpus/', '')
  if (ours.crashed) { tally.crashed = (tally.crashed || 0) + 1; console.log('OURS CRASHED ' + name + ' (' + buf.length + ' bytes): ' + ours.crashed); await open(); continue }
  if (ours.error && theirError) { tally.bothFail++; continue }
  if (ours.error) { tally.oursFail++; console.log('OURS FAILED ' + name + ': ' + ours.error); continue }
  if (theirError) { tally.theirsFail++; if (show) console.log('theirs failed ' + name + ': ' + theirError); continue }
  if (kind === 'docx') {
    const a = norm(ours.text).replace(/ /g, ''); const b = theirs.replace(/ /g, '')
    if (a === b) { tally.same++; continue }
    tally.differ++
    let i = 0
    while (i < a.length && a[i] === b[i]) i++
    console.log('DIFFER ' + name + ' at ' + i + ' of ' + a.length + '/' + b.length)
    if (show) console.log('  ours:   …' + a.slice(Math.max(0, i - 40), i + 100) + '\n  theirs: …' + b.slice(Math.max(0, i - 40), i + 100))
  } else {
    const diffs = []
    let count = 0
    for (const sheet of Object.keys(theirs)) {
      // A sheet that is a chart has no cells here.
      if (!ours.cells[sheet]) continue
      const mine = ours.cells[sheet]
      const refs = new Set([...Object.keys(theirs[sheet]), ...Object.keys(mine)])
      for (const ref of refs) {
        count++
        const a = mine[ref] === undefined ? '' : norm(mine[ref]); const b = theirs[sheet][ref] || ''
        if (a !== b) diffs.push(sheet + '!' + ref + ': ours ' + JSON.stringify(a) + ' theirs ' + JSON.stringify(b) + (ours.formats && ours.formats[sheet] ? '' : ''))
      }
    }
    if (!diffs.length) { tally.same++; continue }
    tally.differ++
    console.log('DIFFER ' + name + ': ' + diffs.length + ' of ' + count + ' cells')
    if (show) console.log(diffs.slice(0, 12).map((d) => '  ' + d).join('\n'))
  }
}
console.log(JSON.stringify(tally))
await browser.close()
server.kill()
