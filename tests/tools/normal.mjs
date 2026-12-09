// What is the same between two readings of one document, for comparing them.

// The HTML of a document without what the clipboard and the file say
// differently about the same thing: Word writes https://example.com as
// https://example.com/ on the clipboard, gives pictures another size there
// (it writes the size on the screen it was copied from) and another
// description.
export const sameHTML = (html) => html
  .replace(/<img [^>]*>/g, '<img>')
  .replace(/href="([^"]*?)\/?"/g, 'href="$1"')

// The text of a cell as the two readers of a workbook would both write it,
// where they differ on purpose (see tests/corpus.spec.js).
export const sameCell = (text) => text.replace(/[\s\u00a0]+/g, ' ').trim()
  // The system's short date: a year of four digits here, of two there.
  .replace(/\b(\d{1,2}\/\d{1,2}\/)\d\d(\d\d)\b/g, '$1$2')
  // -0.00 is what Excel shows for a small negative number, 0.00 the other.
  .replace(/^-(?=[0.,]*$)/, '')
