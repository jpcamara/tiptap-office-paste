import { Editor } from '@tiptap/core'
import StarterKit from '@tiptap/starter-kit'
import { TableKit } from '@tiptap/extension-table'
import Image from '@tiptap/extension-image'
import { TextStyleKit } from '@tiptap/extension-text-style'
import Highlight from '@tiptap/extension-highlight'
import TextAlign from '@tiptap/extension-text-align'
import Subscript from '@tiptap/extension-subscript'
import Superscript from '@tiptap/extension-superscript'
import { OfficePaste, officeToHTML, officeToModel, officeSource, isOfficeHTML, officeFileToHTML } from '../src/index.js'
import { toHTML, toText } from '../src/model.js'
import { rtfPictures } from '../src/clipboard/rtf.js'
import { format, general, isDateFormat, builtinFormat } from '../src/files/numfmt.js'

const params = new URLSearchParams(location.search)
const note = document.querySelector('#note')
const say = (text) => { note.textContent = text }

// ?styles=color,fontSize and the like choose what is kept; ?plain leaves out
// every extension that is not in the starter kit.
const styles = params.get('styles') ? params.get('styles').split(',') : undefined
const office = OfficePaste.configure({
  ...(styles ? { styles } : {}),
  ...(params.has('noimages') ? { images: false } : {}),
  ...(params.get('sheets') ? { sheets: params.get('sheets') } : {}),
  ...(params.get('maxCells') ? { maxCells: +params.get('maxCells') } : {}),
  onFileStart: (file) => { say('Reading ' + file.name + '…'); editor.view.dom.classList.add('reading') },
  onFileEnd: () => { say(''); editor.view.dom.classList.remove('reading') },
  onWarning: (message) => { window.warnings.push(message); say(message) },
  onError: (error, file) => { window.errors.push(String(error && error.message)); say((file ? file.name + ': ' : '') + error.message) }
})
window.warnings = []
window.errors = []

const rich = params.has('plain')
  ? []
  : [
      TableKit.configure({ table: { resizable: false } }),
      Image.configure({ allowBase64: true, inline: params.has('inline') }),
      TextStyleKit,
      Highlight.configure({ multicolor: true }),
      TextAlign.configure({ types: ['heading', 'paragraph'] }),
      Subscript,
      Superscript
    ]

const editor = new Editor({
  element: document.querySelector('#editor'),
  extensions: [StarterKit, ...rich, office],
  content: '<p></p>',
  onUpdate: ({ editor }) => { document.querySelector('#html').textContent = editor.getHTML() }
})

window.editor = editor
window.office = {
  officeToHTML,
  officeToModel,
  officeSource,
  isOfficeHTML,
  officeFileToHTML,
  toHTML,
  toText,
  rtfPictures,
  format,
  general,
  isDateFormat,
  builtinFormat,
  docx: () => import('../src/files/docx.js'),
  xlsx: () => import('../src/files/xlsx.js')
}

// The recorder.
const record = document.querySelector('#record')
const save = document.querySelector('#save')
let last = null
record.addEventListener('paste', (event) => {
  event.preventDefault()
  const data = event.clipboardData
  last = { at: new Date().toISOString(), agent: navigator.userAgent, types: Array.from(data.types), data: {}, files: [] }
  for (const type of data.types) { try { last.data[type] = data.getData(type) } catch (e) {} }
  for (const file of data.files) last.files.push({ name: file.name, type: file.type, size: file.size })
  document.querySelector('#kinds').textContent = last.types.map((t) => t + (last.data[t] ? ' (' + last.data[t].length + ')' : '')).join(', ')
  document.querySelector('#recorded').textContent = (last.data['text/html'] || last.data['text/plain'] || '').slice(0, 20000)
  save.disabled = false
})
save.addEventListener('click', () => {
  const a = document.createElement('a')
  a.href = URL.createObjectURL(new Blob([JSON.stringify(last, null, 1)], { type: 'application/json' }))
  a.download = 'clipboard-' + last.at.replace(/[:.]/g, '-') + '.json'
  a.click()
  URL.revokeObjectURL(a.href)
})
