import { parseXml as parseDom, serializeXml } from './vendor/xml.js'
export { serializeXml }
export const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
export const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export function children(node, name) { return [...(node?.childNodes ?? [])].filter(n => n.nodeType === 1 && (!name || n.localName === name)) }
export function child(node, name) { return children(node, name)[0] }
export function descendants(node, name) { const out = []; const walk = n => { for (const c of children(n)) { if (c.localName === name) out.push(c); walk(c) } }; walk(node); return out }
export function make(doc, name, attrs = {}) { const el = doc.createElementNS(MAIN, name); for (const [key, value] of Object.entries(attrs)) el.setAttribute(key, String(value)); return el }
export function putText(el, value) { while (el.firstChild) el.removeChild(el.firstChild); el.appendChild(el.ownerDocument.createTextNode(String(value))); return el }
export function richText(el) { return children(el).map(n => n.localName === 't' ? n.textContent : n.localName === 'r' ? child(n, 't')?.textContent ?? '' : '').join('') }

// Bound DOM allocations before constructing the first element. No entity expansion.
export function preflightXml(input, budget = { bytes: 0, elements: 0, cells: 0 }) {
  const bytes = Buffer.isBuffer(input) ? input.length : Buffer.byteLength(String(input))
  const fail = message => { throw Object.assign(new Error(message), { code: 'too-large' }) }
  if (bytes > 16 * 1024 * 1024 || budget.bytes + bytes > 32 * 1024 * 1024) fail('工作簿 XML 数据过大，请拆分后再打开')
  const text = String(input)
  let depth = 0, elements = 0, cells = 0, attributes = 0, at = 0
  while ((at = text.indexOf('<', at)) !== -1) {
    if (text.startsWith('<!--', at) || text.startsWith('<![CDATA[', at) || text.startsWith('<?', at)) {
      const marker = text.startsWith('<!--', at) ? '-->' : text.startsWith('<?', at) ? '?>' : ']]>'
      const end = text.indexOf(marker, at + 2)
      if (end < 0) fail('工作簿 XML 结构不完整')
      at = end + marker.length; continue
    }
    if (text.startsWith('<!', at)) fail('工作簿 XML 不允许 DTD 或实体声明')
    let end = at + 1, quote = '', tagAttributes = 0
    for (; end < text.length; end++) {
      const c = text[end]
      if (quote) { if (c === quote) quote = '' }
      else if (c === '"' || c === "'") quote = c
      else if (c === '=') {
        attributes++; tagAttributes++
        if (tagAttributes > 128 || attributes + (budget.attributes || 0) > 600000) fail('工作簿 XML 属性过多，请拆分后再打开')
      }
      else if (c === '>') break
    }
    if (end === text.length) fail('工作簿 XML 结构不完整')
    const tag = text.slice(at + 1, end), closing = tag.startsWith('/')
    if (closing) { if (--depth < 0) fail('工作簿 XML 嵌套结构无效') }
    else {
      if (++elements + budget.elements > 600000) fail('工作簿 XML 元素过多，请拆分后再打开')
      const name = /^[^\s/>]+/u.exec(tag)?.[0]?.split(':').at(-1)
      if (name === 'c' && ++cells + budget.cells > 200000) fail('工作簿超过 20 万个已有单元格，请拆分后再编辑')
      if (depth + 1 > 64) fail('工作簿 XML 嵌套超过 64 层')
      if (!/\/\s*$/u.test(tag)) depth++
    }
    at = end + 1
  }
  if (depth !== 0) fail('工作簿 XML 嵌套结构无效')
  budget.bytes += bytes; budget.elements += elements; budget.cells += cells
  budget.attributes = (budget.attributes || 0) + attributes
  return text
}
export function parseXml(input) {
  const text = preflightXml(input)
  try { return parseDom(text) }
  catch { throw Object.assign(new Error('工作簿 XML 格式无效'), { code: 'bad-workbook' }) }
}
