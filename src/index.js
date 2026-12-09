// Paste from Word, Excel and their kind for Tiptap.
//
//   import { OfficePaste } from 'tiptap-office-paste'
//   new Editor({ extensions: [StarterKit, TableKit, Image, OfficePaste] })
//
// Two things are handled:
//   - content copied in Word, Excel, Google Docs, Google Sheets, LibreOffice
//     or one of Apple's programs and pasted or dragged in (what the clipboard
//     holds is HTML made for showing, which clipboard/index.js reads for what
//     it means)
//   - a .docx or .xlsx file pasted or dropped (files/docx.js, files/xlsx.js,
//     loaded when the first such file arrives)
// Both come out as plain HTML, which the editor reads with its own schema, so
// what the editor has no node or mark for is left out by the editor itself.

import { Extension } from '@tiptap/core'
import { Plugin, PluginKey, Selection, TextSelection } from '@tiptap/pm/state'
import { closeHistory } from '@tiptap/pm/history'
import { officeSource, isOfficeHTML, officeToHTML, officeToModel } from './clipboard/index.js'
import { toHTML, toInlineHTML, toText, esc, STYLES } from './model.js'

export const officePasteKey = new PluginKey('officePaste')

const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
// What kind of file a File is: 'docx', 'xlsx' or null. Templates and files
// with macros are the same inside.
export function officeFileKind (file) {
  if (!file) return null
  const name = (file.name || '').toLowerCase()
  if (file.type === DOCX || /\.(docx|docm|dotx|dotm)$/.test(name)) return 'docx'
  if (file.type === XLSX || /\.(xlsx|xlsm|xltx|xltm)$/.test(name)) return 'xlsx'
  return null
}

// The blocks (see model.js) of a .docx or .xlsx file: a File, a Blob with
// `kind` given, an ArrayBuffer or a Uint8Array with `kind` given.
export async function officeFileToModel (file, options = {}) {
  const kind = options.kind || officeFileKind(file)
  if (!kind) throw new Error('Not a .docx or .xlsx file')
  const data = file instanceof ArrayBuffer || file instanceof Uint8Array ? file : await file.arrayBuffer()
  if (kind === 'docx') return (await import('./files/docx.js')).docxToModel(data, options)
  return (await import('./files/xlsx.js')).xlsxToModel(data, options)
}
// The same as HTML.
export const officeFileToHTML = async (file, options = {}) => toHTML(await officeFileToModel(file, options), options)

const filesOf = (transfer) => Array.from((transfer && transfer.files) || []).filter(officeFileKind)
const SOURCES = ['word', 'excel', 'office', 'google-docs', 'google-sheets', 'libreoffice', 'apple']
const textHTML = (lines) => lines.map((line) => '<p>' + esc(line) + '</p>').join('')

// The bytes of a data: address as a Blob.
function dataBlob (url) {
  const m = /^data:([^;,]+);base64,(.*)$/s.exec(url)
  if (!m) return null
  const text = atob(m[2].replace(/\s+/g, ''))
  const bytes = new Uint8Array(text.length)
  for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i)
  return new Blob([bytes], { type: m[1] })
}
const blobData = (blob) => new Promise((resolve, reject) => {
  const reader = new FileReader()
  reader.onload = () => resolve(reader.result)
  reader.onerror = () => reject(reader.error)
  reader.readAsDataURL(blob)
})
const SHOWN = /^image\/(png|jpe?g|gif|webp|bmp)$/i

export const OfficePaste = Extension.create({
  name: 'officePaste',
  // Before the extensions that take any pasted file or picture.
  priority: 1000,

  addOptions () {
    return {
      // Content copied in another program.
      clipboard: true,
      // Which programs' content is read (the rest is left to the editor):
      // 'word', 'excel', 'office' (the others of Microsoft's, and the web
      // versions), 'google-docs', 'google-sheets', 'libreoffice', 'apple'.
      sources: SOURCES,
      // .docx and .xlsx files, pasted and dropped.
      files: true,
      // Which looks to keep: a list of 'color', 'highlight', 'align',
      // 'direction', 'fontSize', 'fontFamily', 'cellBackground',
      // 'columnWidth', 'indent', 'lineHeight', 'listStyle'; or 'keep' for all
      // of them, or 'clean' for none.
      styles: ['color', 'highlight', 'align', 'direction'],
      // false leaves pictures out. They come as data: addresses, which the
      // Image extension takes with allowBase64, unless uploadImage is given.
      images: true,
      // (blob, { source, file }) => the address the picture now has, or a
      // promise of it. The picture is in the document at once, and gets the
      // address when it is there.
      uploadImage: null,
      // Asked before each paste how it is to go in: ({ source, file, text })
      // => 'keep', 'clean', 'text', { styles, images }, or false for not at
      // all; or a promise of one of them, for asking the user.
      choose: null,
      // Of an .xlsx file: 'all' sheets, the 'first' or the 'active' one.
      sheets: 'all',
      // The most cells of a sheet that are pasted.
      maxCells: 25000,
      // Whose decimal point, month names and short date numbers and dates of
      // an .xlsx file are written with ('de-DE'). English as in the United
      // States when not given.
      locale: undefined,
      // Of a .docx file: which element the paragraphs of a style become
      // ({ 'Listing': 'pre', 'Pull Quote': 'blockquote', 'Chapter': 'h1' }),
      // and whether tracked changes are read as accepted or as rejected.
      styleMap: undefined,
      changes: 'accept',
      // Files larger than this (in bytes) are left to the editor.
      maxFileSize: 50 * 1024 * 1024,
      // (html, { source, file }) => html, a last say over what goes in.
      transformHTML: null,
      // Told of a file or a picture that could not be read: (error, file).
      onError: null,
      // Told when the reading of a file starts and ends: (file), (file).
      onFileStart: null,
      onFileEnd: null,
      // Told of what was left out of a file: (message, file).
      onWarning: null
    }
  },

  addStorage () {
    return { rtf: '', pending: 0 }
  },

  addCommands () {
    return {
      // Puts a .docx or .xlsx file in at the selection (or at `position`).
      insertOfficeFile: (file, position) => ({ editor }) => {
        if (!officeFileKind(file)) return false
        const { from, to } = editor.state.selection
        this.storage.insert([file], position != null ? { from: position, to: position } : { from, to })
        return true
      }
    }
  },

  addProseMirrorPlugins () {
    const { editor, options, storage } = this
    const sources = new Set(options.sources || SOURCES)
    const settings = (extra) => ({ styles: options.styles, images: options.images, sheets: options.sheets, maxCells: options.maxCells, locale: options.locale, styleMap: options.styleMap, changes: options.changes, blobs: true, ...extra })
    const finish = (html, info) => options.transformHTML ? options.transformHTML(html, info) : html
    const failed = (error, file) => { if (options.onError) options.onError(error, file || null); else console.error('[tiptap-office-paste]', error) }
    const handled = (html) => { const source = officeSource(html); return source && sources.has(source) ? source : null }
    // What a choice means for the reading: null for not at all.
    const chosen = (choice) => {
      if (choice === false || choice == null) return null
      if (choice === 'text') return { text: true }
      if (choice === 'keep' || choice === 'clean') return { styles: choice }
      if (typeof choice === 'object') return { ...(choice.styles !== undefined ? { styles: choice.styles } : {}), ...(choice.images !== undefined ? { images: choice.images } : {}) }
      return {}
    }

    // A place in the document that is kept while something is waited for:
    // the document can change meanwhile, and the place moves with it.
    const hold = (range) => {
      const id = Math.random().toString(36).slice(2)
      editor.view.dispatch(editor.state.tr.setMeta(officePasteKey, { add: { id, ...range } }).setMeta('addToHistory', false))
      storage.pending++
      return () => {
        storage.pending--
        if (editor.isDestroyed) return null
        const at = officePasteKey.getState(editor.state)[id]
        editor.view.dispatch(editor.state.tr.setMeta(officePasteKey, { remove: id }).setMeta('addToHistory', false))
        return at ? { from: at.from, to: Math.max(at.from, at.to) } : null
      }
    }

    // Pictures that are in the document under an address that will not last
    // (the browser's own, for this page) or that the application wants to
    // keep somewhere of its own: each is fetched, handed over, and given the
    // address it then has.
    const settle = (html, info) => {
      const found = new Set()
      html.replace(/<img [^>]*?src="((?:blob:|data:)[^"]*)"/g, (_, src) => { found.add(src.replace(/&amp;/g, '&')); return _ })
      for (const src of found) {
        const blob = /^blob:/.test(src)
        if (!blob && !options.uploadImage) continue
        storage.pending++
        ;(async () => {
          let to = null
          try {
            const data = blob ? await (await fetch(src)).blob() : dataBlob(src)
            if (!data || !SHOWN.test(data.type)) throw new Error('The picture is in a format browsers do not show')
            to = options.uploadImage ? await options.uploadImage(data, info) : await blobData(data)
          } catch (error) { failed(error, info.file) }
          storage.pending--
          if (editor.isDestroyed || (to == null && !blob)) return
          // (A picture that could not be fetched would be a broken one.)
          const tr = editor.state.tr
          const gone = []
          editor.state.doc.descendants((node, pos) => {
            if (!node.attrs || node.attrs.src !== src) return
            if (to) tr.setNodeMarkup(pos, undefined, { ...node.attrs, src: to })
            else gone.push([pos, pos + node.nodeSize])
          })
          for (const [from, end] of gone.reverse()) tr.delete(from, end)
          if (tr.docChanged) editor.view.dispatch(tr.setMeta('addToHistory', false))
        })()
      }
    }

    // Puts HTML in as a paste, at a place or at the selection.
    const put = (html, at, info, asText) => {
      const view = editor.view
      if (at) {
        const doc = view.state.doc
        const from = Math.min(at.from, doc.content.size); const to = Math.min(at.to, doc.content.size)
        const selection = from === to ? Selection.near(doc.resolve(from)) : TextSelection.between(doc.resolve(from), doc.resolve(to))
        view.dispatch(view.state.tr.setSelection(selection))
      }
      if (asText) view.pasteText(html)
      else { view.pasteHTML(html); settle(html, info) }
    }

    // Reads the files and puts what they hold where `range` has moved to by
    // then: the reading takes a moment, and the document can change in it.
    storage.insert = async (files, range) => {
      const release = hold(range)
      let html = ''
      try {
        for (const file of files) {
          const source = officeFileKind(file)
          let extra = {}
          if (options.choose) {
            extra = chosen(await options.choose({ source, file, text: '' }))
            if (!extra) continue
          }
          if (options.onFileStart) options.onFileStart(file)
          try {
            if (file.size > options.maxFileSize) throw new Error('The file is too large to paste')
            const set = settings({ ...extra, onWarning: (message) => options.onWarning && options.onWarning(message, file) })
            const blocks = await officeFileToModel(file, set)
            html += finish(extra.text ? textHTML(toText(blocks)) : toHTML(blocks, set), { source, file }) || ''
          } catch (error) { failed(error, file) } finally {
            if (options.onFileEnd) options.onFileEnd(file)
          }
        }
      } catch (error) { failed(error) } finally {
        const at = release()
        // A step of its own for undo, whatever was typed just before.
        if (at && html) {
          editor.chain().command(({ tr }) => { closeHistory(tr); return true }).insertContentAt(at, html, { updateSelection: true }).run()
          settle(html, { source: officeFileKind(files[0]), file: files[0] })
        }
      }
    }

    // A paste the application (or the user, through it) is asked about.
    const ask = (view, html, rtf, text, source) => {
      const convert = (extra) => extra.text ? text : finish(toHTML(officeToModel(html, settings({ rtf, ...extra })), settings(extra)), { source }) || ''
      let answer
      try { answer = options.choose({ source, file: null, text }) } catch (error) { failed(error); return }
      if (!answer || typeof answer.then !== 'function') {
        const extra = chosen(answer)
        if (extra) put(convert(extra), null, { source }, extra.text)
        return
      }
      const { from, to } = view.state.selection
      const release = hold({ from, to })
      answer.then((choice) => {
        const at = release()
        const extra = chosen(choice)
        if (at && extra) put(convert(extra), at, { source }, extra.text)
      }, (error) => { release(); failed(error) })
    }

    const rtfOf = (data) => { try { return (data && data.getData('text/rtf')) || '' } catch (e) { return '' } }

    return [new Plugin({
      key: officePasteKey,
      // The places that are held, kept in step with the document.
      state: {
        init: () => ({}),
        apply (tr, value) {
          const meta = tr.getMeta(officePasteKey)
          let next = value
          if (tr.docChanged && Object.keys(value).length) {
            next = {}
            for (const id of Object.keys(value)) next[id] = { from: tr.mapping.map(value[id].from, 1), to: tr.mapping.map(value[id].to, -1) }
          }
          if (meta && meta.add) next = { ...next, [meta.add.id]: { from: meta.add.from, to: meta.add.to } }
          if (meta && meta.remove) { next = { ...next }; delete next[meta.remove] }
          return next
        }
      },
      props: {
        handleDOMEvents: {
          // The RTF beside the HTML has Word's pictures. ProseMirror hands
          // the HTML on its own to transformPastedHTML, so it is kept from
          // here; for content dragged in from Word likewise.
          paste (view, event) {
            storage.rtf = options.clipboard ? rtfOf(event.clipboardData) : ''
            return false
          },
          drop (view, event) {
            storage.rtf = options.clipboard ? rtfOf(event.dataTransfer) : ''
            return false
          }
        },

        transformPastedHTML (html) {
          if (!options.clipboard) return html
          const source = handled(html)
          if (!source) return html
          const rtf = storage.rtf
          storage.rtf = ''
          try {
            const out = finish(toHTML(officeToModel(html, settings({ rtf })), settings()), { source }) || ''
            // (After the paste itself, which is still to come.)
            if (!options.choose && /src="(blob|data):/.test(out)) setTimeout(() => { if (!editor.isDestroyed) settle(out, { source }) }, 0)
            return out
          } catch (error) {
            failed(error)
            return html
          }
        },

        handlePaste (view, event, slice) {
          const data = event && event.clipboardData
          if (!data) return false
          let html = ''
          try { html = data.getData('text/html') || '' } catch (e) {}
          const source = options.clipboard ? handled(html) : null
          if (source) {
            if (options.choose) {
              let text = ''
              try { text = data.getData('text/plain') || '' } catch (e) {}
              ask(view, html, rtfOf(data), text, source)
              return true
            }
            // Excel puts a picture of the cells beside them, and Word one of
            // the text. Whatever takes pasted pictures would take that, so
            // the content, already read, is put in here.
            if (!data.files || !data.files.length) return false
            const tr = view.state.tr.replaceSelection(slice)
            view.dispatch(tr.scrollIntoView().setMeta('paste', true).setMeta('uiEvent', 'paste'))
            return true
          }
          if (!options.files) return false
          const files = filesOf(data)
          if (!files.length) return false
          event.preventDefault()
          const { from, to } = view.state.selection
          storage.insert(files, { from, to })
          return true
        },

        handleDrop (view, event, slice, moved) {
          if (!options.files || moved) return false
          const files = filesOf(event.dataTransfer)
          if (!files.length) return false
          event.preventDefault()
          const at = view.posAtCoords({ left: event.clientX, top: event.clientY })
          const pos = at ? at.pos : view.state.selection.from
          storage.insert(files, { from: pos, to: pos })
          return true
        }
      }
    })]
  }
})

// The looks this package can keep that Tiptap's own extensions have no place
// for, as attributes of the nodes they belong to: the fill of a table cell,
// how far in a paragraph stands and how far apart its lines are, the bullet of
// a list. Without it (or attributes of your own that read the same styles)
// those looks are dropped by the editor however `styles` is set.
export const OfficeFormatting = Extension.create({
  name: 'officeFormatting',

  addOptions () {
    return { cells: ['tableCell', 'tableHeader'], blocks: ['paragraph', 'heading'], lists: ['bulletList'] }
  },

  addGlobalAttributes () {
    const style = (name, css, ok) => ({
      default: null,
      parseHTML: (el) => { const v = el.style[name]; return v && ok.test(v) ? v : null },
      renderHTML: (attrs) => attrs[name] ? { style: css + ': ' + attrs[name] } : {}
    })
    return [
      { types: this.options.cells, attributes: { backgroundColor: style('backgroundColor', 'background-color', /^(#[0-9a-f]{3,8}|rgba?\([\d\s,./%]+\))$/i) } },
      { types: this.options.blocks, attributes: { marginLeft: style('marginLeft', 'margin-left', /^\d+(\.\d+)?(px|pt|em|rem)$/), lineHeight: style('lineHeight', 'line-height', /^\d+(\.\d+)?%?$/) } },
      { types: this.options.lists, attributes: { listStyleType: style('listStyleType', 'list-style-type', /^(disc|circle|square)$/) } }
    ]
  }
})

export { officeSource, isOfficeHTML, officeToHTML, officeToModel, toHTML, toInlineHTML, STYLES }
export default OfficePaste
