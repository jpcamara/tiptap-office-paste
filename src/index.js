// Paste from Word and Excel for Tiptap.
//
//   import { OfficePaste } from 'tiptap-office-paste'
//   new Editor({ extensions: [StarterKit, TableKit, Image, OfficePaste] })
//
// Two things are handled:
//   • content copied in Word or Excel and pasted (what the clipboard holds is
//     HTML made for showing, which clipboard/index.js reads for what it means)
//   • a .docx or .xlsx file pasted or dropped (files/docx.js, files/xlsx.js,
//     loaded when the first such file arrives)
// Both come out as plain HTML, which the editor reads with its own schema, so
// what the editor has no node or mark for is left out by the editor itself.

import { Extension } from '@tiptap/core'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { closeHistory } from '@tiptap/pm/history'
import { officeSource, isOfficeHTML, officeToHTML, officeToModel } from './clipboard/index.js'
import { toHTML, toInlineHTML } from './model.js'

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

// The HTML for a .docx or .xlsx file (a File, a Blob with `kind` given, an
// ArrayBuffer or a Uint8Array with `kind` given).
export async function officeFileToHTML (file, options = {}) {
  const kind = options.kind || officeFileKind(file)
  if (!kind) throw new Error('Not a .docx or .xlsx file')
  const data = file instanceof ArrayBuffer || file instanceof Uint8Array ? file : await file.arrayBuffer()
  if (kind === 'docx') return (await import('./files/docx.js')).docxToHTML(data, options)
  return (await import('./files/xlsx.js')).xlsxToHTML(data, options)
}

const filesOf = (transfer) => Array.from((transfer && transfer.files) || []).filter(officeFileKind)

export const OfficePaste = Extension.create({
  name: 'officePaste',
  // Before the extensions that take any pasted file or picture.
  priority: 1000,

  addOptions () {
    return {
      // Content copied in Word or Excel.
      clipboard: true,
      // .docx and .xlsx files, pasted and dropped.
      files: true,
      // Which looks to keep: 'color', 'highlight', 'align', 'fontSize',
      // 'fontFamily', 'cellBackground'.
      styles: ['color', 'highlight', 'align'],
      // false leaves pictures out. They come as data: addresses, which the
      // Image extension takes with allowBase64.
      images: true,
      // Of an .xlsx file: 'all' sheets, the 'first' or the 'active' one.
      sheets: 'all',
      // The most cells of a sheet that are pasted.
      maxCells: 25000,
      // Files larger than this (in bytes) are left to the editor.
      maxFileSize: 50 * 1024 * 1024,
      // (html, { source, file }) => html, a last say over what goes in.
      transformHTML: null,
      // Told of a file that could not be read: (error, file).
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
    const settings = (extra) => ({ styles: options.styles, images: options.images, sheets: options.sheets, maxCells: options.maxCells, ...extra })
    const finish = (html, info) => options.transformHTML ? options.transformHTML(html, info) : html

    // Reads the files and puts what they hold where `range` has moved to by
    // then: the reading takes a moment, and the document can change in it.
    storage.insert = async (files, range) => {
      const id = Math.random().toString(36).slice(2)
      editor.view.dispatch(editor.state.tr.setMeta(officePasteKey, { add: { id, ...range } }).setMeta('addToHistory', false))
      storage.pending++
      let html = ''
      try {
        for (const file of files) {
          if (options.onFileStart) options.onFileStart(file)
          try {
            if (file.size > options.maxFileSize) throw new Error('The file is too large to paste')
            const one = await officeFileToHTML(file, settings({ onWarning: (message) => options.onWarning && options.onWarning(message, file) }))
            html += finish(one, { source: officeFileKind(file), file }) || ''
          } catch (error) {
            if (options.onError) options.onError(error, file)
            else console.error('[tiptap-office-paste]', error)
          } finally {
            if (options.onFileEnd) options.onFileEnd(file)
          }
        }
      } finally {
        storage.pending--
        if (!editor.isDestroyed) {
          const at = officePasteKey.getState(editor.state)[id]
          const tr = editor.state.tr.setMeta(officePasteKey, { remove: id }).setMeta('addToHistory', false)
          editor.view.dispatch(tr)
          // A step of its own for undo, whatever was typed just before.
          if (at && html) editor.chain().command(({ tr }) => { closeHistory(tr); return true }).insertContentAt({ from: at.from, to: Math.max(at.from, at.to) }, html, { updateSelection: true }).run()
        }
      }
    }

    return [new Plugin({
      key: officePasteKey,
      // The places files are still being read for, kept in step with the
      // document.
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
          // The RTF beside the HTML has the pictures. ProseMirror hands the
          // HTML on its own to transformPastedHTML, so it is kept from here.
          paste (view, event) {
            storage.rtf = ''
            if (!options.clipboard || !event.clipboardData) return false
            try { storage.rtf = event.clipboardData.getData('text/rtf') || '' } catch (e) {}
            return false
          }
        },

        transformPastedHTML (html) {
          if (!options.clipboard || !isOfficeHTML(html)) return html
          const rtf = storage.rtf
          storage.rtf = ''
          try {
            const source = officeSource(html)
            const blocks = officeToModel(html, settings({ rtf }))
            return finish(toHTML(blocks, settings()), { source }) || ''
          } catch (error) {
            if (options.onError) options.onError(error, null)
            return html
          }
        },

        handlePaste (view, event, slice) {
          const data = event && event.clipboardData
          if (!data) return false
          let html = ''
          try { html = data.getData('text/html') || '' } catch (e) {}
          if (options.clipboard && isOfficeHTML(html)) {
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

export { officeSource, isOfficeHTML, officeToHTML, officeToModel, toHTML, toInlineHTML }
export default OfficePaste
