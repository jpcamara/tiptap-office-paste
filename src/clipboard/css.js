// What is read from the style sheet Word and Excel send along with copied
// content, and from style attributes. A browser's own CSS reader drops what it
// does not know, and what matters here is mostly that: the mso- properties
// and the @list rules that say what kind of list a paragraph belongs to.

// 'a: b; c: d' as { a: 'b', c: 'd' }, names in lower case.
export function declarations (text) {
  const out = {}
  if (!text) return out
  // A semicolon inside quotes or brackets does not end a declaration.
  for (const part of text.match(/(?:[^;"'(]|"[^"]*"?|'[^']*'?|\([^)]*\)?)+/g) || []) {
    const at = part.indexOf(':')
    if (at < 1) continue
    const name = part.slice(0, at).trim().toLowerCase()
    const value = part.slice(at + 1).replace(/\s+/g, ' ').replace(/\s*!important\s*$/i, '').trim()
    if (name && value) out[name] = value
  }
  return out
}

// The sheet as { classes, lists }:
//   classes  name of a class → its declarations (p.MsoTitle, .xl65, font.font5)
//   lists    'l0:level1' → the declarations of that @list rule
export function sheet (css) {
  const classes = new Map()
  const lists = new Map()
  if (!css) return { classes, lists }
  const text = css.replace(/<!--|-->/g, ' ').replace(/\/\*[\s\S]*?\*\//g, ' ')
  const rule = /([^{}]+)\{([^{}]*)\}/g
  let m
  while ((m = rule.exec(text))) {
    const selector = m[1].trim()
    const list = /^@list\s+(\S+)$/i.exec(selector)
    if (list) { lists.set(list[1].toLowerCase(), declarations(m[2])); continue }
    if (selector[0] === '@') continue
    let decls
    for (const one of selector.split(',')) {
      // A class on its own or on an element. Links are left to the editor.
      const c = /^\s*([a-z][a-z0-9]*)?\.([\w-]+)\s*$/i.exec(one)
      if (!c || /^a$/i.test(c[1] || '') || /hyperlink/i.test(c[2])) continue
      if (!decls) decls = declarations(m[2])
      const name = c[2].toLowerCase()
      classes.set(name, { ...(classes.get(name) || {}), ...decls })
    }
  }
  return { classes, lists }
}
