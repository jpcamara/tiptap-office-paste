// The characters of Word's symbol fonts as the characters they look like.
//
// Text set in Symbol or Wingdings is written with ordinary character codes
// (a p for a pi, a u-umlaut for a check mark) or with codes of the private
// range (F0xx), and means nothing outside that font. Symbol's characters are
// all in Unicode. Of Wingdings' the ones here are those with a likeness most
// fonts have; the rest (clocks, folders, hands that write) are left out.
// Each table is the characters for the codes 0x20 to 0xFF, with U+FFFD where
// there is none.

const SYMBOL = " !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_‾αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}∼���������������������������������€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪�〉∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭�"
const WINGDINGS = "�✏✂✁����☎✆✉�����������⌛⌨������✇✍�✌���☜☞☝☟�☺�☹�☠⚐�✈☼�❄�✞�✠✡☪☯ॐ☸♈♉♊♋♌♍♎♏♐♑♒♓��●❍■□�❑❒⬧⧫◆❖⬥⌧⍓⌘❀✿❝❞�⓪①②③④⑤⑥⑦⑧⑨⑩⓿❶❷❸❹❺❻❼❽❾❿��������·•▪○��◉◎�▪◻�✦★✶✴✹✵�⌖⟡⌑�✪✰������������������������������⌫⌦�➢���➲��←→↑↓↖↗↙↘←→↑↓↖↗↙↘⇦⇨⇧⇩⬄⇳⬀⬁⬃⬂▭▫✗✔☒☑�"

const TABLES = { symbol: Array.from(SYMBOL), wingdings: Array.from(WINGDINGS) }
// Whether a font is one of them.
export const isSymbolFont = (font) => !!font && Object.prototype.hasOwnProperty.call(TABLES, String(font).toLowerCase().replace(/["']/g, '').trim())

// Text of such a font as ordinary text.
export function symbolText (text, font) {
  const table = TABLES[String(font || '').toLowerCase().replace(/["']/g, '').trim()]
  if (!table) return text
  let out = ''
  for (const ch of text) {
    let code = ch.codePointAt(0)
    if (code >= 0xf000 && code <= 0xf0ff) code -= 0xf000
    if (code === 0x20) { out += ' '; continue }
    if (code < 0x20 || code > 0xff) { out += code > 0xff ? ch : ''; continue }
    const to = table[code - 0x20]
    if (to && to !== '\ufffd') out += to
  }
  return out
}
