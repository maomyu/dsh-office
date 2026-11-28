export const MAX_ROW = 1048576
export const MAX_COL = 16384
export function colNum(col) { return [...col.toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) }
export function colName(n) { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s }
export function refAt(row, col) { return colName(col) + row }
export function parseRef(input) {
  const match = /^(\$?)([A-Z]{1,3})(\$?)([1-9]\d{0,6})$/iu.exec(String(input))
  if (!match) throw Object.assign(new Error(`无效的单元格地址：${input}`), { code: 'bad-ref' })
  const col = colNum(match[2]); const row = Number(match[4])
  if (row > MAX_ROW || col > MAX_COL) throw Object.assign(new Error(`单元格地址超出 Excel 范围：${input}`), { code: 'bad-ref' })
  return { row, col, ref: refAt(row, col), absCol: Boolean(match[1]), absRow: Boolean(match[3]) }
}
export function parseRange(input) {
  const parts = String(input).split(':')
  if (parts.length > 2) throw Object.assign(new Error('选区格式应为 A1 或 A1:D20'), { code: 'bad-ref' })
  const a = parseRef(parts[0]); const b = parseRef(parts[1] || parts[0])
  return { top: Math.min(a.row, b.row), bottom: Math.max(a.row, b.row), left: Math.min(a.col, b.col), right: Math.max(a.col, b.col) }
}
export function rangeRefs(input, limit = 10000) {
  const r = typeof input === 'string' ? parseRange(input) : input
  if ((r.bottom - r.top + 1) * (r.right - r.left + 1) > limit) throw Object.assign(new Error(`一次最多处理 ${limit} 个单元格`), { code: 'too-large' })
  const out = []
  for (let row = r.top; row <= r.bottom; row++) for (let col = r.left; col <= r.right; col++) out.push(refAt(row, col))
  return out
}
export function inside(ref, range) { const p = parseRef(ref); return p.row >= range.top && p.row <= range.bottom && p.col >= range.left && p.col <= range.right }
export function shiftFormula(formula, dr, dc) {
  // Keep string literals intact. Shared-formula follower references move only on relative axes.
  return String(formula).split(/("(?:[^"]|"")*")/u).map((part, i) => i % 2 ? part : part.replace(/(^|[^\p{L}\p{N}_.\\])((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?(\$?[A-Z]{1,3}\$?[1-9]\d*)(?![\p{L}\p{N}_.\\]|\s*\()/giu, (all, prefix, sheet = '', raw) => {
    let at; try { at = parseRef(raw) } catch { return all }
    const row = at.row + (at.absRow ? 0 : dr); const col = at.col + (at.absCol ? 0 : dc)
    if (row < 1 || row > MAX_ROW || col < 1 || col > MAX_COL) return prefix + '#REF!'
    return prefix + sheet + (at.absCol ? '$' : '') + colName(col) + (at.absRow ? '$' : '') + row
  })).join('')
}
