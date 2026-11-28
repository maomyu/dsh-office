import { child, children, descendants, make } from './xml.js'

const BUILTIN = { 0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 14: 'mm-dd-yy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'm/d/yy h:mm', 49: '@' }
const PALETTE = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080']
const DEFAULT_THEME = ['FFFFFF', '000000', 'EEECE1', '1F497D', '4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646', '0000FF', '800080']
const yes = el => Boolean(el && el.getAttribute('val') !== '0' && el.getAttribute('val') !== 'false')
export class Styles {
  constructor(doc, themeDoc, dirty) {
    this.doc = doc; this.dirty = dirty; this.cache = new Map()
    const scheme = descendants(themeDoc, 'clrScheme')[0]
    const ordered = ['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink']
    this.theme = ordered.map((name, i) => { const e = children(child(scheme, name))[0]; return e?.getAttribute('lastClr') || e?.getAttribute('val') || DEFAULT_THEME[i] })
  }
  color(el) {
    if (!el) return undefined
    const raw = el.getAttribute('rgb') || (el.hasAttribute('theme') ? this.theme[Number(el.getAttribute('theme'))] : el.hasAttribute('indexed') ? PALETTE[Number(el.getAttribute('indexed'))] : '')
    if (!raw || !/^(?:[a-f\d]{6}|[a-f\d]{8})$/iu.test(raw)) return undefined
    const rgb = raw.slice(-6); const tint = Number(el.getAttribute('tint') || 0)
    const values = [0,2,4].map(i => parseInt(rgb.slice(i, i + 2), 16)).map(n => Math.max(0, Math.min(255, Math.round(tint < 0 ? n * (1 + tint) : n + (255 - n) * tint))))
    return '#' + values.map(n => n.toString(16).padStart(2, '0')).join('')
  }
  read() {
    const root = this.doc?.documentElement
    const fonts = children(child(root, 'fonts'), 'font'); const fills = children(child(root, 'fills'), 'fill'); const borders = children(child(root, 'borders'), 'border')
    const custom = new Map(children(child(root, 'numFmts'), 'numFmt').map(e => [Number(e.getAttribute('numFmtId')), e.getAttribute('formatCode')]))
    return children(child(root, 'cellXfs'), 'xf').map(xf => {
      const font = fonts[Number(xf.getAttribute('fontId') || 0)]; const pattern = child(fills[Number(xf.getAttribute('fillId') || 0)], 'patternFill'); const align = child(xf, 'alignment'); const border = borders[Number(xf.getAttribute('borderId') || 0)]
      const formatId = Number(xf.getAttribute('numFmtId') || 0)
      const fontColor=child(font, 'color')
      return { bold: yes(child(font, 'b')), italic: yes(child(font, 'i')), fontSize: Number(child(font, 'sz')?.getAttribute('val')) || 11, color: this.color(fontColor), colorAuto: !fontColor || fontColor.getAttribute('theme') === '1' || fontColor.getAttribute('auto') === '1', fill: pattern?.getAttribute('patternType') === 'solid' ? this.color(child(pattern, 'fgColor')) : undefined, align: align?.getAttribute('horizontal') || undefined, vertical: align?.getAttribute('vertical') || undefined, wrap: align?.getAttribute('wrapText') === '1', format: custom.get(formatId) || BUILTIN[formatId] || 'General', borders: Object.fromEntries(['left','right','top','bottom'].flatMap(side => { const edge = child(border, side); return edge?.hasAttribute('style') ? [[side, this.color(child(edge, 'color')) || '#a3a3a3']] : [] })) }
    })
  }
  patch(index, input) {
    const root = this.doc?.documentElement; if (!root) throw new Error('这个文件没有样式部件，暂不能改样式')
    const patch = {}
    for (const k of ['bold', 'italic']) if (typeof input[k] === 'boolean') patch[k] = input[k]
    for (const k of ['color', 'fill']) if (input[k] === null || /^#[0-9a-f]{6}$/iu.test(input[k] || '')) patch[k] = input[k]
    if (['left','center','right','general'].includes(input.align)) patch.align = input.align
    if (typeof input.format === 'string' && input.format.length <= 100 && !/[<>\x00-\x1f]/u.test(input.format)) patch.format = input.format
    if (!Object.keys(patch).length) throw Object.assign(new Error('没有可应用的样式'), { code: 'bad-style' })
    const key = JSON.stringify([index, patch]); if (this.cache.has(key)) return this.cache.get(key)
    const xfs = child(root, 'cellXfs'); const entries = children(xfs, 'xf'); const base = entries[index] || entries[0]
    if (!base || entries.length >= 64000) throw new Error('工作簿样式数量已达上限')
    const xf = base.cloneNode(true)
    const append = (tag, el) => { let parent = child(root, tag); if (!parent) { parent = make(this.doc, tag); root.insertBefore(parent, root.firstChild) }; const n = children(parent).length; parent.appendChild(el); parent.setAttribute('count', String(n + 1)); return n }
    if ('bold' in patch || 'italic' in patch || 'color' in patch) {
      const fonts = child(root, 'fonts'); const f = children(fonts, 'font')[Number(xf.getAttribute('fontId') || 0)]?.cloneNode(true) || make(this.doc, 'font')
      for (const [name, prop] of [['b','bold'],['i','italic']]) if (prop in patch) { const old = child(f, name); if (old) f.removeChild(old); if (patch[prop]) f.appendChild(make(this.doc, name)) }
      if ('color' in patch) { const old = child(f, 'color'); if (old) f.removeChild(old); if (patch.color) f.appendChild(make(this.doc, 'color', { rgb: 'FF' + patch.color.slice(1).toUpperCase() })) }
      xf.setAttribute('fontId', String(append('fonts', f))); xf.setAttribute('applyFont', '1')
    }
    if ('fill' in patch) {
      const fill = make(this.doc, 'fill'); const pattern = make(this.doc, 'patternFill', { patternType: patch.fill ? 'solid' : 'none' })
      if (patch.fill) pattern.appendChild(make(this.doc, 'fgColor', { rgb: 'FF' + patch.fill.slice(1).toUpperCase() }))
      fill.appendChild(pattern); xf.setAttribute('fillId', String(append('fills', fill))); xf.setAttribute('applyFill', '1')
    }
    if ('align' in patch) { let align = child(xf, 'alignment'); if (!align) { align = make(this.doc, 'alignment'); xf.appendChild(align) }; align.setAttribute('horizontal', patch.align); xf.setAttribute('applyAlignment', '1') }
    if ('format' in patch) {
      const known = Object.entries(BUILTIN).find(([, v]) => v === patch.format)
      let id = known ? Number(known[0]) : 164
      if (!known) { const formats = children(child(root, 'numFmts'), 'numFmt'); const found = formats.find(e => e.getAttribute('formatCode') === patch.format); id = found ? Number(found.getAttribute('numFmtId')) : Math.max(163, ...formats.map(e => Number(e.getAttribute('numFmtId')))) + 1; if (!found) append('numFmts', make(this.doc, 'numFmt', { numFmtId: id, formatCode: patch.format })) }
      xf.setAttribute('numFmtId', String(id)); xf.setAttribute('applyNumberFormat', '1')
    }
    const next = entries.length; xfs.appendChild(xf); xfs.setAttribute('count', String(next + 1)); this.cache.set(key, next); this.dirty(); return next
  }
}

/** Display common Excel number formats; the original format code is always preserved. */
export function formatValue(value, code = 'General', date1904 = false) {
  if (value == null) return ''
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  if (typeof value !== 'number' || !Number.isFinite(value)) return String(value)
  const section = code.split(';')[value < 0 && code.includes(';') ? 1 : 0] || 'General'
  const plain = section.replace(/"[^"]*"|\\.|\[[^\]]*\]/gu, '')
  if (/[ymdhis]/iu.test(plain) && !/general/iu.test(plain)) {
    const date = new Date(Math.round((value - (date1904 ? 24107 : value < 60 ? 25568 : 25569)) * 86400000))
    if (Number.isNaN(date.valueOf())) return String(value)
    const y = date.getUTCFullYear(); const m = date.getUTCMonth() + 1; const d = date.getUTCDate(); const h = date.getUTCHours(); const min = date.getUTCMinutes(); const s = date.getUTCSeconds(); const pad = n => String(n).padStart(2, '0')
    const hasDate = /[yd]/iu.test(plain); const hasTime = /[hs]/iu.test(plain)
    const dateText = !date1904 && Math.floor(value) === 60 ? '1900-02-29' : `${y}-${pad(m)}-${pad(d)}`
    return [hasDate ? dateText : '', hasTime ? `${pad(h)}:${pad(min)}${/s/iu.test(plain) ? ':' + pad(s) : ''}` : ''].filter(Boolean).join(' ') || dateText
  }
  if (code === 'General' || code === '@' || /[?]/u.test(plain)) return String(Number(value.toPrecision(15)))
  const decimals = /\.([0#]+)/u.exec(plain)?.[1].length ?? 0
  if (/[eE][+-]0/u.test(plain)) return value.toExponential(Math.min(decimals, 12)).replace('e', 'E')
  const percent = plain.includes('%'); const n = percent ? value * 100 : value
  if (!/[0#]/u.test(plain)) return String(value)
  const currency = /[¥￥$€£]/u.exec(section)?.[0] || ''
  const formatted = Math.abs(n).toLocaleString('en-US', { minimumFractionDigits: Math.min(decimals, 12), maximumFractionDigits: Math.min(decimals, 12), useGrouping: plain.includes(',') })
  return (n < 0 ? '-' : '') + currency + formatted + (percent ? '%' : '')
}
