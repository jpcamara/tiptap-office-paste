# tiptap-office-paste

Paste from Word and Excel (and Google Docs, Google Sheets, LibreOffice and the Mac's own programs) into a [Tiptap](https://tiptap.dev) editor:

- **Content copied in one of those programs**, pasted or dragged in. What they put on the clipboard is HTML made for showing the content the way it looked: a style sheet, a class on every paragraph, list items as plain paragraphs with the bullet typed out as text, pictures named by files on the other person's disk. It goes into the editor as paragraphs, headings, real lists, tables, bold and the like, links and pictures.
- **A `.docx` or `.xlsx` file, pasted or dropped.** The file is read in the browser and its content goes in where the caret (or the drop) is.

Nothing is sent anywhere, and the readers are this package's own: one small dependency ([fflate](https://github.com/101arrowz/fflate), to open the zip a file is).

It is not on npm. Install it from GitHub:

```
npm install github:jpcamara/tiptap-office-paste
```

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

Everything goes into the editor as plain HTML that the editor reads with its own schema. So what your editor has no node or mark for is left out by the editor itself: without the table extension a table's cells come in as paragraphs, without a colour extension the colours are dropped, without the task list extension a checklist is a plain list.

Requires Tiptap 3.

## How much formatting is kept

`styles` says which looks of the content are kept:

| | |
|---|---|
| `['color', 'highlight', 'align', 'direction']` | the default: what is part of what the text says |
| `'keep'` | everything: also `fontSize`, `fontFamily`, `cellBackground`, `columnWidth`, `indent`, `lineHeight`, `listStyle` |
| `'clean'` | none: the structure and bold, italic and the like only |
| a list of names | exactly those |

Tiptap's own extensions hold colour, highlight, alignment, font size and family (the text style kit) and column widths (the table kit). For the rest there is `OfficeFormatting`, which gives table cells a background colour, paragraphs and headings an indent and a line height, and bullet lists a bullet style:

```js
import { OfficePaste, OfficeFormatting } from 'tiptap-office-paste'

extensions: [/* … */ OfficePaste.configure({ styles: 'keep' }), OfficeFormatting]
```

To ask the user each time (keep the formatting, remove it, or paste as text), give `choose`. It is called before every paste this package handles and can answer at once or with a promise, so a dialog of your own fits:

```js
OfficePaste.configure({
  choose: ({ source, file, text }) => myDialog(source)   // 'keep' | 'clean' | 'text' | { styles, images } | false
})
```

While the answer is awaited the place of the paste is kept, and moves with the document if it changes.

## Pictures

Pictures come as `data:` addresses (the Image extension takes them only with `allowBase64`). To keep them on a server instead, give `uploadImage`: the picture is in the document at once, and gets the address you return when it is there.

```js
OfficePaste.configure({
  uploadImage: async (blob, { source, file }) => (await myUpload(blob)).url
})
```

Word names its pictures by files on the disk of whoever copied. In Chrome, Edge and Firefox they are taken from the RTF Word puts beside the HTML; Safari hands them over as addresses of its own, which are fetched while they last.

## Options

```js
OfficePaste.configure({
  clipboard: true,      // content copied in another program
  sources: ['word', 'excel', 'office', 'google-docs', 'google-sheets', 'libreoffice', 'apple'],
                        // which programs' content is read; the rest is left to the editor
  files: true,          // .docx and .xlsx files, pasted and dropped
  styles: ['color', 'highlight', 'align', 'direction'],   // or 'keep', 'clean'
  images: true,         // false leaves pictures out
  uploadImage: null,    // (blob, { source, file }) => url
  choose: null,         // ({ source, file, text }) => 'keep' | 'clean' | 'text' | { styles, images } | false
  sheets: 'all',        // of a workbook: 'all' sheets that are shown, the 'first', or the 'active' one
  maxCells: 25000,      // the most cells of a sheet that are pasted
  locale: undefined,    // 'de-DE': whose decimal point, month names and short date a workbook is drawn with
  styleMap: undefined,  // of a document: { 'Listing': 'pre', 'Pull Quote': 'blockquote', 'Chapter': 'h1' }
  changes: 'accept',    // of a document: tracked changes read as accepted, or 'reject'
  maxFileSize: 50 * 1024 * 1024,
  transformHTML: null,  // (html, { source, file }) => html, a last say over what goes in
  onError: null,        // (error, file): a file or a picture that could not be read
  onFileStart: null,    // (file): for a "reading…" note; files take a moment
  onFileEnd: null,
  onWarning: null       // (message, file): a sheet that was cut to maxCells
})
```

`editor.commands.insertOfficeFile(file, position?)` puts a file in from your own button or file input.

The readers can be used without an editor:

```js
import { officeToHTML, officeFileToHTML } from 'tiptap-office-paste'

officeToHTML(clipboardHTML, { rtf: clipboardRTF, styles: 'keep' })   // content copied in another program
await officeFileToHTML(file, { locale: 'fr-FR' })                    // a File, or bytes with { kind: 'docx' | 'xlsx' }
```

The file readers are loaded when the first file arrives. Bundled and minified the package is about 37 KB up front (15 KB gzipped), plus 25 KB for `.docx` and 33 KB for `.xlsx` when they are needed.

## What is read

**From Word (clipboard and `.docx`):** paragraphs; headings (by the style's name or outline level; a numbered heading keeps its number as text); bold, italic, underline, strikethrough, superscript and subscript; text colour and highlight; alignment and direction; links; lists with their nesting, their kind (1, a, A, i, I), the number they start at and their bullet; tables with merged cells, header rows, column widths and cell fills; pictures, also linked ones; footnotes and endnotes (numbered where they are named, listed at the end); line breaks; text in Symbol and Wingdings as the characters it looks like (π, ≥, ✔, →); a line across the page; quotes.

From a `.docx` also: the look a table's style gives it (a bold first row, banded rows, the fills of a "Grid Table"); text boxes; code (the "HTML Preformatted" and "Code" styles, or any style you name in `styleMap`) as a code block; tracked changes as accepted or as rejected; content controls; the results of fields.

**From Excel (clipboard and `.xlsx`):** a table of the cells from the first to the last that holds something. Each cell shows what Excel shows: the value drawn by its number format (dates, times, currency, percentages, fractions, thousands, the parts for negative numbers and zero, a language named in the format), in the language you ask for with `locale`. Merged cells, bold, italic, underline, strikethrough, colour, fill, alignment, column widths, text in several styles within a cell, line breaks and links. Hidden sheets, rows and columns are left out. A workbook with several sheets gives a table for each under the sheet's name. One cell copied in Excel goes in as text, not as a table.

**From Google Docs and Sheets, LibreOffice, and Pages, Numbers, Notes, TextEdit and Mail on a Mac:** the same things, from the HTML each of them writes. A Google Docs checklist is a task list.

**Left out on purpose:** the font and size of text, unless asked for; black as a text colour and the colour and underline of links (the editor's to give); the colour and weight a heading style has; page breaks, headers and footers, comments, field codes, hidden text.

## Safety

The HTML is written from what was read, tag by tag: only the tags and attributes of this package's own short list, with text escaped and the addresses of links and pictures checked (`http`, `https`, `mailto`, `tel`, `ftp`, and `data:` for PNG, JPEG, GIF, WebP and BMP pictures only). Nothing in a document can become markup or script. A file is refused when it has a document type declaration (the way to make XML grow without end or name other files) or when a part of it would unpack to more than 50 MB, and the cells and the text taken from a workbook are bounded however far apart its cells are named and however often they name one long string.

## How it was checked

`npm test` runs 96 tests in each of Chromium, Firefox and Safari's engine, and 7 more over real files in Chromium (295 in all):

- Each reader against files and clipboard HTML written out in the tests, part by part, with the exact HTML expected.
- Pasting, dragging and dropping in a real editor, with the choice, the upload and the kept formatting.
- **Real files** (`npm run corpus` fetches them, about 430 MB of other projects' test data; without them these tests are skipped):
  - 360 documents and 357 workbooks from the tests of Apache POI, mammoth.js and CKEditor, among them files made to break readers. Every one is read or refused; none takes the page down.
  - The text of every document is the text [mammoth.js](https://github.com/mwilliamson/mammoth.js) reads from it, but for 26 documents where this reader takes more (the notes, the numbers of headings, the results of fields), each named in the test with the reason.
  - The text of every cell (more than 100,000) is the text [SheetJS](https://sheetjs.com) writes for it, but for 9 workbooks named in the test, and for three differences that are on purpose: a number that ends in a five rounds away from zero as in Excel (1.005 shown with two decimals is 1.01), a negative number keeps its sign when it rounds to nothing, and the system's short date has four digits for the year.
  - More than a thousand samples of what the programs themselves put on the clipboard, from CKEditor 4's and 5's tests: Word 2007 to 365 (869), Excel 2013 to 365 (7), Google Docs (29) and LibreOffice (71), through Chrome, Firefox, Safari and Edge. Every one comes out clean.
  - For 54 of the Word samples the document they were copied from is there too: the clipboard read by one reader and the document read by the other give the same HTML for 52 of them (the two others are named in the test). For 5 of the Excel samples the workbook is there: all five give the same table from the clipboard as from the file.
- The sample of what a Mac application writes was made by the system's own writer of that HTML.

## What is not known to work

- **Word and Excel for the web** are read from what is known of the shape of their HTML; there were no samples from them to test against. The demo page has a recorder for exactly this: paste into it, and it saves what the clipboard held as a file a test can use.
- **Nothing here was pasted from a running Word or Excel.** The samples are what those programs wrote, as others recorded it.
- **Google Sheets, and a Google Docs checklist,** are likewise read from the known shape of their HTML, with no samples to test against. (Google Docs otherwise has 29.)
- **Conditional formats** in a workbook file are not drawn; cells have the look they were given directly. (Copied in Excel, they are: Excel writes the look it shows.)
- **Charts, drawn shapes, equations** (the characters of an equation come in, not its layout), WMF and EMF pictures, and Wingdings characters with no likeness in ordinary fonts.
- **A picture's place on the page** (floating beside text, cropped, turned) is not kept: it stands where it is anchored, whole and upright.
- **Comments and tracked changes as such.** Changes are read as accepted or rejected; Tiptap has no place for either in its free extensions.
- **`.doc` and `.xls`**, the formats before 2007, and `.odt` and `.ods` are not read as files (LibreOffice's clipboard is).
- **Writing** `.docx` or `.xlsx` from the editor is not part of this.

## Working on it

```
npm install
npm run build:demo     # bundles demo/ (the tests use this bundle)
node demo/server.js    # http://localhost:5179
npm test               # BROWSERS=chromium to run one engine
npm run corpus         # fetches the real files for tests/corpus.spec.js
```

`tests/tools/` has what was used to find the differences: `show.mjs` prints the HTML for a file, `samples.mjs` runs the clipboard reader over every sample, `oracle.mjs` compares a file reader with mammoth.js or SheetJS, `formats.mjs` compares number formats with SheetJS's formatter, `pairs.mjs` and `pairs4.mjs` compare the clipboard and the file of each sample that has both.

The parts: `src/model.js` is what every reader produces and the one writer that turns it into HTML; `src/clipboard/` reads clipboard HTML; `src/files/` reads `.docx` and `.xlsx` (`numfmt.js` is the number formats); `src/symbols.js` is the symbol fonts; `src/index.js` is the Tiptap extension.

## Licence

[MIT](LICENSE). The files `npm run corpus` fetches are other projects' test data under their own licences; none of them is kept in this repository.
