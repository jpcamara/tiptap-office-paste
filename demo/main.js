import { Editor } from '@tiptap/core'
import StarterKit from '@tiptap/starter-kit'
import { TableKit } from '@tiptap/extension-table'
import Image from '@tiptap/extension-image'
import { TextStyleKit } from '@tiptap/extension-text-style'
import Highlight from '@tiptap/extension-highlight'
import TextAlign from '@tiptap/extension-text-align'
import Subscript from '@tiptap/extension-subscript'
import Superscript from '@tiptap/extension-superscript'
import { TaskList, TaskItem } from '@tiptap/extension-list'
import { OfficePaste, OfficeFormatting, officeToHTML, officeToModel, officeSource, isOfficeHTML, officeFileToHTML } from '../src/index.js'
import { toHTML, toText } from '../src/model.js'
import { rtfPictures } from '../src/clipboard/rtf.js'
import { format, general, isDateFormat, builtinFormat } from '../src/files/numfmt.js'

const params = new URLSearchParams(location.search)
const note = document.querySelector('#note')
const say = (text) => { note.textContent = text }

// ?styles=color,fontSize and the like choose what is kept; ?plain leaves out
// every extension that is not in the starter kit.
const styles = params.get('styles') ? (/^(keep|clean)$/.test(params.get('styles')) ? params.get('styles') : params.get('styles').split(',')) : undefined

// ?choose=ask asks in the bar under the editor how each paste is to go in;
// ?choose=keep (clean, text, none) answers at once, later-keep after a moment.
const bar = document.querySelector('#choose')
const NAMES = { word: 'Word', excel: 'Excel', office: 'Office', 'google-docs': 'Google Docs', 'google-sheets': 'Google Sheets', libreoffice: 'LibreOffice', apple: 'a Mac application', docx: 'a Word document', xlsx: 'an Excel workbook' }
const answerOf = (name) => name === 'none' ? false : name
const choose = !params.get('choose')
  ? null
  : ({ source, file }) => {
      window.asked.push(source)
      const how = params.get('choose')
      if (how !== 'ask') return how.startsWith('later-') ? new Promise((resolve) => setTimeout(() => resolve(answerOf(how.slice(6))), 300)) : answerOf(how)
      return new Promise((resolve) => {
        bar.hidden = false
        bar.querySelector('span').textContent = 'Paste from ' + (NAMES[source] || source) + (file ? ' (' + file.name + ')' : '') + ':'
        bar.onclick = (event) => {
          const choice = event.target.getAttribute('data-choice')
          if (!choice) return
          bar.hidden = true
          resolve(answerOf(choice))
        }
      })
    }
window.asked = []
window.uploads = []
// ?upload stands in for an application that keeps pictures on a server.
const uploadImage = params.has('upload')
  ? (blob, info) => new Promise((resolve, reject) => setTimeout(() => {
      window.uploads.push({ size: blob.size, type: blob.type, source: info.source })
      if (params.get('upload') === 'fail') reject(new Error('The upload failed'))
      else resolve('https://uploads.example/' + window.uploads.length + '.' + blob.type.split('/')[1])
    }, 150))
  : null
const styleMap = params.get('stylemap') ? Object.fromEntries(params.get('stylemap').split(',').map((pair) => pair.split(':'))) : undefined
const office = OfficePaste.configure({
  ...(styles ? { styles } : {}),
  ...(params.has('noimages') ? { images: false } : {}),
  ...(params.get('sheets') ? { sheets: params.get('sheets') } : {}),
  ...(params.get('maxCells') ? { maxCells: +params.get('maxCells') } : {}),
  ...(params.get('sources') ? { sources: params.get('sources').split(',') } : {}),
  ...(params.get('locale') ? { locale: params.get('locale') } : {}),
  ...(params.get('changes') ? { changes: params.get('changes') } : {}),
  ...(styleMap ? { styleMap } : {}),
  choose,
  uploadImage,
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
      Superscript,
      TaskList,
      TaskItem.configure({ nested: true }),
      ...(params.has('formatting') ? [OfficeFormatting] : [])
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
