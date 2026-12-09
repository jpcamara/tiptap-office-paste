// Fetches the samples tests/corpus.spec.js reads into tests/corpus: other
// projects' test data, at the versions the tests were written against. They
// are not part of this repository (and tests/corpus is not tracked).
import { execFileSync } from 'node:child_process'
import { existsSync, mkdirSync } from 'node:fs'
import { join } from 'node:path'

const SETS = [
  { dir: 'poi', url: 'https://github.com/apache/poi.git', at: '9af0ab6b9eadf71f7a3f1ea1a8877d286f112e1c', paths: ['test-data/document', 'test-data/spreadsheet'] },
  { dir: 'mammoth', url: 'https://github.com/mwilliamson/mammoth.js.git', at: '46b90953765e0bbd64be32b07f167ca83464aa41', paths: ['test/test-data'] },
  { dir: 'ckeditor5', url: 'https://github.com/ckeditor/ckeditor5.git', at: '2aba7799fcd3c8cfba64d1da1bb2d2f74e5a7d4f', paths: ['packages/ckeditor5-paste-from-office/tests/_data'] },
  { dir: 'ckeditor4', url: 'https://github.com/ckeditor/ckeditor4.git', at: '1b8366c446f6c6084dd4c7dd09633d530454f552', paths: ['tests/plugins/pastefromword', 'tests/plugins/pastefromgdocs', 'tests/plugins/pastefromlibreoffice', 'tests/plugins/pastetools'] }
]
const root = 'tests/corpus'
mkdirSync(root, { recursive: true })
const git = (cwd, ...args) => execFileSync('git', args, { cwd, stdio: 'inherit' })
for (const set of SETS) {
  const dir = join(root, set.dir)
  if (!existsSync(dir)) {
    git(root, 'clone', '--quiet', '--filter=blob:none', '--sparse', '--no-checkout', set.url, set.dir)
    git(dir, 'sparse-checkout', 'set', ...set.paths)
  }
  git(dir, 'fetch', '--quiet', '--filter=blob:none', 'origin', set.at)
  git(dir, 'checkout', '--quiet', set.at)
  console.log(set.dir + ' at ' + set.at.slice(0, 10))
}
