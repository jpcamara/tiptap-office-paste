// A static server for the demo page and the tests.
import { createServer } from 'node:http'
import { readFile } from 'node:fs/promises'
import { extname, join, normalize } from 'node:path'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('.', import.meta.url))
const types = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.map': 'application/json' }
const port = +process.env.PORT || 5179

createServer(async (req, res) => {
  const path = normalize(decodeURIComponent(new URL(req.url, 'http://x').pathname)).replace(/^(\.\.[/\\])+/, '')
  const file = join(root, path === '/' || path === '\\' ? 'index.html' : path)
  if (!file.startsWith(root)) { res.writeHead(403).end(); return }
  try {
    const body = await readFile(file)
    res.writeHead(200, { 'content-type': types[extname(file)] || 'application/octet-stream', 'cache-control': 'no-store' }).end(body)
  } catch (e) {
    res.writeHead(404).end('not found')
  }
}).listen(port, () => console.log('demo on http://localhost:' + port))
// A tool that starts this server keeps its input open, and the server goes
// when the tool does, however the tool ends.
if (process.env.EXIT_WITH_PARENT) process.stdin.on('end', () => process.exit()).on('close', () => process.exit()).resume()
