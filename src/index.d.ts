import { Extension } from '@tiptap/core'
import { PluginKey } from '@tiptap/pm/state'

/** A look of the pasted content that can be kept. */
export type OfficeStyle = 'color' | 'highlight' | 'align' | 'direction' | 'fontSize' | 'fontFamily' | 'cellBackground' | 'columnWidth' | 'indent' | 'lineHeight' | 'listStyle'
/** The looks to keep: a list, 'keep' for all of them, 'clean' for none. */
export type OfficeStyles = OfficeStyle[] | 'keep' | 'clean'
/** The program some clipboard content came from. */
export type OfficeSource = 'word' | 'excel' | 'office' | 'google-docs' | 'google-sheets' | 'libreoffice' | 'apple'
/** How a paste is to go in: with all its formatting, with none, as text, in a way of its own, or not at all. */
export type OfficeChoice = 'keep' | 'clean' | 'text' | { styles?: OfficeStyles, images?: boolean } | false | null | undefined

export interface ConvertOptions {
  /** By default 'color', 'highlight', 'align' and 'direction'. */
  styles?: OfficeStyles
  /** false leaves pictures out. */
  images?: boolean
}

export interface ClipboardOptions extends ConvertOptions {
  /** The text/rtf from the same clipboard, which holds Word's pictures. */
  rtf?: string
}

export interface FileOptions extends ConvertOptions {
  /** Which sheets of a workbook: all that are shown, the first, or the active one. */
  sheets?: 'all' | 'first' | 'active'
  /** The most cells of a sheet that are read. 25,000 by default. */
  maxCells?: number
  /** The most characters of text that are read from a workbook. 5,000,000 by default. */
  maxChars?: number
  /** Whose decimal point, month names and short date a workbook is drawn with ('de-DE'). */
  locale?: string
  /** Which element the paragraphs of a document's style become. */
  styleMap?: Record<string, 'p' | 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'h6' | 'blockquote' | 'pre'>
  /** Whether a document's tracked changes are read as accepted or as rejected. */
  changes?: 'accept' | 'reject'
  /** Told of what was left out. */
  onWarning?: (message: string) => void
}

export interface OfficePasteOptions {
  clipboard: boolean
  sources: OfficeSource[]
  files: boolean
  styles: OfficeStyles
  images: boolean
  /** Keeps a picture somewhere and gives the address it then has. */
  uploadImage: null | ((blob: Blob, info: { source: OfficeSource | 'docx' | 'xlsx', file?: File }) => string | null | Promise<string | null>)
  /** Asked before each paste how it is to go in. */
  choose: null | ((info: { source: OfficeSource | 'docx' | 'xlsx', file: File | null, text: string }) => OfficeChoice | Promise<OfficeChoice>)
  sheets: 'all' | 'first' | 'active'
  maxCells: number
  locale: string | undefined
  styleMap: FileOptions['styleMap']
  changes: 'accept' | 'reject'
  /** Files larger than this many bytes are not read. */
  maxFileSize: number
  /** A last say over the HTML that goes into the editor. */
  transformHTML: null | ((html: string, info: { source: OfficeSource | 'docx' | 'xlsx', file?: File }) => string)
  /** Told of a file or a picture that could not be read. */
  onError: null | ((error: Error, file: File | null) => void)
  onFileStart: null | ((file: File) => void)
  onFileEnd: null | ((file: File) => void)
  onWarning: null | ((message: string, file: File) => void)
}

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    officePaste: {
      /** Puts a .docx or .xlsx file in at the selection, or at `position`. */
      insertOfficeFile: (file: File, position?: number) => ReturnType
    }
  }
}

export const OfficePaste: Extension<OfficePasteOptions, { rtf: string, pending: number }>
export default OfficePaste
export const officePasteKey: PluginKey

/**
 * Attributes for the looks Tiptap's own extensions have no place for: the
 * fill of a table cell, the indent and line height of a paragraph, the bullet
 * of a list.
 */
export const OfficeFormatting: Extension<{ cells: string[], blocks: string[], lists: string[] }>

/** Every look that can be kept. */
export const STYLES: OfficeStyle[]
/** Which program some HTML from the clipboard came from. */
export function officeSource (html: string): OfficeSource | null
export function isOfficeHTML (html: string): boolean
/** The clean HTML for HTML copied in one of those programs. */
export function officeToHTML (html: string, options?: ClipboardOptions): string
/** 'docx', 'xlsx' or null, by the file's type or name. */
export function officeFileKind (file: { name?: string, type?: string } | null | undefined): 'docx' | 'xlsx' | null
/** The HTML for a .docx or .xlsx file. */
export function officeFileToHTML (file: File | Blob | ArrayBuffer | Uint8Array, options?: FileOptions & { kind?: 'docx' | 'xlsx' }): Promise<string>
