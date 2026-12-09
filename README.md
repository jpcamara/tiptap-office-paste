# tiptap-office-paste

Paste from Word and Excel into a [Tiptap](https://tiptap.dev) editor:

- **Content copied in Word or Excel.** What these programs put on the clipboard is HTML made for showing the content the way it looked: a style sheet, a class on every paragraph, list items as plain paragraphs with the bullet typed out as text, pictures named by files on the other person's disk. It goes into the editor as paragraphs, headings, real lists, tables, bold and the like, links and pictures.
- **A `.docx` or `.xlsx` file, pasted or dropped.** The file is read in the browser and its content goes in where the caret (or the drop) is.

Nothing is sent anywhere, and the readers are this package's own: one small dependency ([fflate](https://github.com/101arrowz/fflate), to open the zip a file is).

```js
import { Editor } from '@tiptap/core'
import StarterKit from '@tiptap/starter-kit'
import { TableKit } from '@tiptap/extension-table'
import Image from '@tiptap/extension-image'
import { OfficePaste } from 'tiptap-office-paste'

new Editor({
  extensions: [StarterKit, TableKit, Image.configure({ allowBase64: true }), OfficePaste]
})
```

Everything goes into the editor as plain HTML that the editor reads with its own schema. So what your editor has no node or mark for is left out by the editor itself: without the table extension a table's cells come in as paragraphs, without a colour extension the colours are dropped. Pictures come as `data:` addresses, which the Image extension takes only with `allowBase64`.

Requires Tiptap 3.

## Options

```js
OfficePaste.configure({
  clipboard: true,      // content copied in Word or Excel
  files: true,          // .docx and .xlsx files, pasted and dropped
  styles: ['color', 'highlight', 'align'],
                        // which looks to keep; also 'fontSize', 'fontFamily', 'cellBackground'
  images: true,         // false leaves pictures out
  sheets: 'all',        // of a workbook: 'all' sheets that are shown, the 'first', or the 'active' one
  maxCells: 25000,      // the most cells of a sheet that are pasted
  maxFileSize: 50 * 1024 * 1024,
  transformHTML: (html, { source, file }) => html,   // a last say over what goes in
  onError: (error, file) => {},      // a file that could not be read
  onFileStart: (file) => {},         // for a "reading…" note; files take a moment
  onFileEnd: (file) => {},
  onWarning: (message, file) => {}   // a sheet that was cut to maxCells
})
```

`editor.commands.insertOfficeFile(file, position?)` puts a file in from your own button or file input.

The readers can be used without an editor:

```js
import { officeToHTML, officeFileToHTML } from 'tiptap-office-paste'

officeToHTML(clipboardHTML, { rtf: clipboardRTF })   // content copied in Word or Excel
await officeFileToHTML(file)                          // a File, or bytes with { kind: 'docx' | 'xlsx' }
```

The file readers are loaded when the first file arrives. Bundled and minified the package is about 25 KB up front (10 KB gzipped), plus 21 KB for `.docx` and 30 KB for `.xlsx` when they are needed.

## What is read

**From Word (clipboard and `.docx`):** paragraphs; headings (by the style's name or outline level; a numbered heading keeps its number as text); bold, italic, underline, strikethrough, superscript and subscript; text colour and highlight; alignment; links; lists with their nesting, their kind (1, a, A, i, I) and the number they start at; tables with merged cells and header rows; pictures; line breaks. From a `.docx` also footnotes and endnotes (numbered where they are named, listed at the end), text boxes, and what a tracked change leaves when it is accepted.

**From Excel (clipboard and `.xlsx`):** a table of the cells from the first to the last that holds something. Each cell shows what Excel shows: the value drawn by its number format (dates, times, currency, percentages, fractions, thousands, the parts for negative numbers and zero). Merged cells, bold, italic, underline, strikethrough, colour, fill (with `cellBackground`), alignment, text in several styles within a cell, line breaks and links. Hidden sheets, rows and columns are left out. A workbook with several sheets gives a table for each under the sheet's name. One cell copied in Excel goes in as text, not as a table.

**Left out on purpose:** the font and size of text, unless asked for with `styles`; black as a text colour and the colour and underline of links (the editor's to give); the colour and weight a heading style has; page breaks, headers and footers, comments, field codes, hidden text.

## Safety

The HTML is written from what was read, tag by tag: only the tags and attributes of this package's own short list, with text escaped and the addresses of links and pictures checked (`http`, `https`, `mailto`, `tel`, `ftp`, and `data:` for PNG, JPEG, GIF, WebP and BMP pictures only). Nothing in a document can become markup or script. A file is refused when it has a document type declaration (the way to make XML grow without end or name other files), when a part of it would unpack to more than 50 MB, and the text taken from a workbook is bounded however often its cells name one long string.

## How it was checked

`npm test` runs 73 tests in each of Chromium, Firefox and Safari's engine, and 6 more over real files in Chromium (225 in all):

- Each reader against files and clipboard HTML written out in the tests, part by part, with the exact HTML expected.
- Pasting and dropping in a real editor.
- **Real files** (`npm run corpus` fetches them, 150 MB, other projects' test data; without them these tests are skipped):
  - 201 documents and 353 workbooks from the tests of Apache POI, mammoth.js and CKEditor 5, among them files made to break readers. Every one is read or refused; none takes the page down.
  - The text of every document is the text [mammoth.js](https://github.com/mwilliamson/mammoth.js) reads from it, but for 20 documents where this reader takes more (the notes, the numbers of headings, the results of fields), each named in the test with the reason.
  - The text of every cell (more than 100,000) is the text [SheetJS](https://sheetjs.com) writes for it, but for 9 workbooks named in the test, and for three differences that are on purpose: a number that ends in a five rounds away from zero as in Excel (1.005 shown with two decimals is 1.01), a negative number keeps its sign when it rounds to nothing, and the system's short date has four digits for the year.
  - 90 samples of what Word 2016 and Word 2023 put on the clipboard, from CKEditor 5's tests, each beside the document it was copied from. The clipboard read by one reader and the document read by the other give the same HTML for 52 of the 54 samples that came through Chrome, Edge and Firefox (the two others are named in the test), and for 19 of the 36 that came through Safari, which hands over no pictures and whose samples have lost some spaces.

## What is not known to work

- **Excel's clipboard HTML and Word for the web** are read from what is known of their shape. There were no samples from the programs themselves to test against, and no Word or Excel on the machine this was written on. The demo page has a recorder for exactly this: paste into it, and it saves what the clipboard held as a file a test can use.
- **Pictures from Word in Safari.** Safari does not hand a page the RTF that has them. The text comes in; the pictures do not.
- **Number formats in other languages.** Month and day names are English, and the decimal point and thousands comma are the English ones, whatever the workbook's language.
- **Conditional formats and table styles** in a workbook (the bands of colour of a formatted table) are not drawn; cells have the look they were given directly.
- **Charts, drawn shapes, equations** (the characters of an equation come in, not its layout), WMF and EMF pictures.
- **`.doc` and `.xls`**, the formats before 2007, are not read.

## Working on it

```
npm install
npm run build:demo     # bundles demo/ (the tests use this bundle)
node demo/server.js    # http://localhost:5179
npm test               # BROWSERS=chromium to run one engine
npm run corpus         # fetches the real files for tests/corpus.spec.js
```

`tests/tools/` has what was used to find the differences: `show.mjs` prints the HTML for a file, `oracle.mjs` compares a reader with mammoth.js or SheetJS over the real files, `formats.mjs` compares number formats with SheetJS's formatter, `pairs.mjs` compares the clipboard and the file of each Word sample.

The parts: `src/model.js` is what every reader produces and the one writer that turns it into HTML; `src/clipboard/` reads clipboard HTML; `src/files/` reads `.docx` and `.xlsx` (`numfmt.js` is the number formats); `src/index.js` is the Tiptap extension.
