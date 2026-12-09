import { Extension } from '@tiptap/core'
import { PluginKey } from '@tiptap/pm/state'

/** Which looks of the pasted content are kept. */
export type OfficeStyle = 'color' | 'highlight' | 'align' | 'fontSize' | 'fontFamily' | 'cellBackground'

export interface ConvertOptions {
  /** The looks to keep. By default 'color', 'highlight' and 'align'. */
  styles?: OfficeStyle[]
  /** false leaves pictures out. */
  images?: boolean
}

export interface ClipboardOptions extends ConvertOptions {
  /** The text/rtf from the same clipboard, which holds Word's pictures. */
  rtf?: string
}

export interface SheetOptions extends ConvertOptions {
  /** Which sheets of a workbook: all that are shown, the first, or the active one. */
  sheets?: 'all' | 'first' | 'active'
  /** The most cells of a sheet that are read. 25,000 by default. */
  maxCells?: number
  /** The most characters of text that are read. 5,000,000 by default. */
  maxChars?: number
  /** Told of what was left out. */
  onWarning?: (message: string) => void
}

export interface OfficePasteOptions {
  /** Content copied in Word or Excel. */
  clipboard: boolean
  /** .docx and .xlsx files, pasted and dropped. */
  files: boolean
  styles: OfficeStyle[]
  images: boolean
  sheets: 'all' | 'first' | 'active'
  maxCells: number
  /** Files larger than this many bytes are not read. */
  maxFileSize: number
  /** A last say over the HTML that goes into the editor. */
  transformHTML: null | ((html: string, info: { source: 'word' | 'excel' | 'office' | 'docx' | 'xlsx' | null, file?: File }) => string)
  /** Told of a file that could not be read. */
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

/** Which program some HTML from the clipboard came from. */
export function officeSource (html: string): 'word' | 'excel' | 'office' | null
export function isOfficeHTML (html: string): boolean
/** The clean HTML for HTML copied in Word or Excel. */
export function officeToHTML (html: string, options?: ClipboardOptions): string
/** 'docx', 'xlsx' or null, by the file's type or name. */
export function officeFileKind (file: { name?: string, type?: string } | null | undefined): 'docx' | 'xlsx' | null
/** The HTML for a .docx or .xlsx file. */
export function officeFileToHTML (file: File | Blob | ArrayBuffer | Uint8Array, options?: SheetOptions & { kind?: 'docx' | 'xlsx' }): Promise<string>
