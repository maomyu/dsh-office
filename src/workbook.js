import { createHash } from 'node:crypto'
import { posix } from 'node:path'
import { safeReadZip, writeZip } from './archive.js'
import { child, children, descendants, preflightXml, parseXml, serializeXml, make, putText, richText, REL } from './xml.js'
import { parseRef, parseRange, inside, shiftFormula, colName, MAX_COL, MAX_ROW } from './refs.js'
import { evaluateFormula, parseFormula, FormulaError, UnsupportedFormula, CalculationLimit, normalizeFormula, SUPPORTED_FUNCTIONS } from './formulas.js'
import { Styles, formatValue } from './styles.js'

const fail = (message, code = 'bad-workbook') => Object.assign(new Error(message), { code })
export const versionOf = bytes => createHash('sha256').update(bytes).digest('hex')

/** Read and edit only the OOXML parts a command touches. Unknown parts remain byte-identical. */
export class Workbook {
  constructor(bytes) {
    this.members = safeReadZip(bytes); this.parts = new Map(this.members.map(m => [m.name, m])); this.docs = new Map(); this.dirty = new Set(); this.deleted = new Set()
    this.xmlBudget = { bytes: 0, elements: 0, cells: 0 }; this.checkedXml = new Set()
    this.computed = new Map(); this.evaluating = new Set(); this.parsed = new Map(); this.steps = 0; this.cellCount = 0; this.namesActive = new Set()
    const root = this.doc('xl/workbook.xml').documentElement
    const rels = new Map(children(this.doc('xl/_rels/workbook.xml.rels').documentElement, 'Relationship').map(r => [r.getAttribute('Id'), r]))
    this.sheets = children(child(root, 'sheets'), 'sheet').map((s, index) => {
      const r = rels.get(s.getAttributeNS(REL, 'id') || s.getAttribute('r:id')); const target = r?.getAttribute('Target') || ''
      const part = target.startsWith('/') ? target.slice(1) : posix.normalize(posix.join('xl', target))
      if (r?.getAttribute('TargetMode') === 'External' || !part.startsWith('xl/') || !this.parts.has(part)) throw fail('工作表地址无效')
      return { name: s.getAttribute('name'), part, index, hidden: !['', 'visible'].includes(s.getAttribute('state') || ''), cells: null }
    })
    if (!this.sheets.length) throw fail('工作簿没有工作表')
    // Bound all worksheet XML before allocating the first worksheet DOM.
    for (const sheet of this.sheets) this.checkXml(sheet.part)
    this.shared = this.parts.has('xl/sharedStrings.xml') ? children(this.doc('xl/sharedStrings.xml').documentElement, 'si').map(richText) : []
    this.definedNames = children(child(root, 'definedNames'), 'definedName').map(n => ({ name: n.getAttribute('name'), sheet: n.hasAttribute('localSheetId') ? Number(n.getAttribute('localSheetId')) : null, formula: n.textContent }))
    this.date1904 = ['1', 'true'].includes(child(root, 'workbookPr')?.getAttribute('date1904'))
    this.styles = new Styles(this.parts.has('xl/styles.xml') ? this.doc('xl/styles.xml') : null, this.parts.has('xl/theme/theme1.xml') ? this.doc('xl/theme/theme1.xml') : null, () => this.dirty.add('xl/styles.xml'))
    this.styleViews = this.styles.read()
  }
  checkXml(name) {
    if (this.checkedXml.has(name)) return
    const part = this.parts.get(name); if (!part) throw fail(`工作簿缺少 ${name}`)
    preflightXml(part.data, this.xmlBudget); this.checkedXml.add(name)
  }
  doc(name) {
    if (!this.docs.has(name)) { const p = this.parts.get(name); if (!p) throw fail(`工作簿缺少 ${name}`); this.checkXml(name); this.docs.set(name, parseXml(p.data)) }
    return this.docs.get(name)
  }
  sheet(name) { const s = name ? this.sheets.find(s => s.name.toLowerCase() === String(name).toLowerCase()) : this.sheets.find(s => !s.hidden) || this.sheets[0]; if (!s) throw fail(`没有「${name}」工作表`, 'no-sheet'); this.loadSheet(s); return s }
  loadSheet(sheet) {
    if (sheet.cells) return
    const root = this.doc(sheet.part).documentElement; const data = child(root, 'sheetData')
    if (!data) throw fail('工作表缺少单元格数据')
    sheet.data = data; sheet.cells = new Map(); sheet.rows = new Map(); sheet.sharedFormulas = new Map(); sheet.arrays = []
    sheet.protected = Boolean(child(root, 'sheetProtection')); sheet.merges = children(child(root, 'mergeCells'), 'mergeCell').map(n => n.getAttribute('ref'))
    let previousRow = 0
    for (const row of children(data, 'row')) {
      const rowNumber = row.hasAttribute('r') ? Number(row.getAttribute('r')) : previousRow + 1
      if (!Number.isInteger(rowNumber) || rowNumber < 1 || rowNumber > MAX_ROW || sheet.rows.has(rowNumber)) throw fail('工作表行号无效或重复')
      if (!row.hasAttribute('r')) row.setAttribute('r', String(rowNumber))
      previousRow = rowNumber; sheet.rows.set(rowNumber, row); let previousCol = 0
      for (const el of children(row, 'c')) {
        if (++this.cellCount > 200000) throw fail('工作簿超过 20 万个已有单元格，请拆分后再编辑', 'too-large')
        const at = parseRef(el.getAttribute('r') || `${colName(previousCol + 1)}${rowNumber}`), ref = at.ref, f = child(el, 'f')
        if (at.row !== rowNumber || sheet.cells.has(ref)) throw fail('工作表单元格地址无效或重复')
        previousCol = at.col; if (!el.hasAttribute('r')) el.setAttribute('r', ref)
        sheet.cells.set(ref, el)
        if (f?.getAttribute('t') === 'shared' && f.textContent) sheet.sharedFormulas.set(f.getAttribute('si'), { ref, formula: f.textContent })
        if (f?.getAttribute('t') === 'array' && f.getAttribute('ref')) sheet.arrays.push(parseRange(f.getAttribute('ref')))
      }
    }
  }
  formula(sheet, el) {
    const f = child(el, 'f'); if (!f) return undefined
    if (f.getAttribute('t') === 'shared' && !f.textContent) {
      const base = sheet.sharedFormulas.get(f.getAttribute('si')); if (!base) throw new UnsupportedFormula('共享公式缺少主单元格')
      const a = parseRef(el.getAttribute('r')); const b = parseRef(base.ref)
      return shiftFormula(base.formula, a.row - b.row, a.col - b.col)
    }
    return f.textContent
  }
  value(el) {
    if (!el) return null
    const type = el.getAttribute('t'); const raw = child(el, 'v')?.textContent
    if (type === 'inlineStr') return richText(child(el, 'is'))
    if (type === 's') return this.shared[Number(raw)] ?? ''
    if (type === 'str' || type === 'd') return raw ?? ''
    if (type === 'b') return raw === '1'
    if (type === 'e') throw new FormulaError(raw || '#VALUE!')
    return raw == null || raw === '' ? null : Number.isFinite(Number(raw)) ? Number(raw) : raw
  }
  calculate(sheet, ref) {
    const key = `${sheet.index}:${ref}`
    if (this.computed.has(key)) { const v = this.computed.get(key); if (v.error) throw v.error; return v.value }
    if (this.evaluating.has(key)) throw new FormulaError('#CYCLE!', '公式有循环引用')
    const el = sheet.cells.get(ref); const f = child(el, 'f')
    if (!f) return this.value(el)
    this.tick()
    if (this.evaluating.size >= 128) throw new UnsupportedFormula('公式引用层数超过 128 层')
    this.evaluating.add(key)
    try {
      if (f.getAttribute('t') === 'array' || f.getAttribute('t') === 'dataTable') throw new UnsupportedFormula('数组公式或模拟运算表由 Excel/WPS 计算')
      const formula = this.formula(sheet, el)
      const value = this.eval(formula, sheet)
      this.computed.set(key, { value }); return value
    } catch (error) {
      const e = error instanceof FormulaError ? error : new UnsupportedFormula(error.message || '公式暂不能计算')
      this.computed.set(key, { error: e }); throw e
    } finally { this.evaluating.delete(key) }
  }
  tick(cost = 1) { this.steps += cost; if (this.steps > 1000000) throw new CalculationLimit() }
  eval(formula, sheet, allowRange = false) {
    this.tick()
    if (!this.parsed.has(formula)) {
      // Existing Excel grammar we cannot parse must never become a false error cache.
      try { this.parsed.set(formula, parseFormula(formula)) }
      catch { this.parsed.set(formula, new UnsupportedFormula('公式语法暂不支持，保留原缓存，请在 Excel/WPS 重算')) }
    }
    if (this.parsed.get(formula) instanceof Error) throw this.parsed.get(formula)
    return evaluateFormula(this.parsed.get(formula), {
      allowRange,
      tick: cost => this.tick(cost),
      cell: (name, ref) => { this.tick(name ? this.sheets.length : 1); let other; try { other = name ? this.sheet(name) : sheet } catch (error) { if (error.code === 'no-sheet') throw new FormulaError('#REF!'); throw error }; return this.calculate(other, ref) },
      name: (name, target) => {
        this.tick(this.definedNames.length + 1)
        if (this.namesActive.size >= 128) throw new UnsupportedFormula('名称引用层数超过 128 层')
        const context = name ? this.sheet(name) : sheet; const matches = this.definedNames.filter(n => n.name.toLowerCase() === target.toLowerCase())
        const found = matches.find(n => n.sheet === context.index) || matches.find(n => n.sheet === null)
        if (!found) throw new UnsupportedFormula(`暂不能解析名称 ${target}`)
        const id = `${context.index}:${target.toLowerCase()}`; if (this.namesActive.has(id)) throw new FormulaError('#CYCLE!')
        this.namesActive.add(id)
        try { return this.eval(found.formula, context, true) } finally { this.namesActive.delete(id) }
      },
    })
  }
  viewCell(sheet, ref, el) {
    let formula; let value; let issue
    try { formula = this.formula(sheet, el); value = this.calculate(sheet, ref) }
    catch (error) { issue = { code: error.code || '#VALUE!', message: error.message, unsupported: Boolean(error.unsupported) }; if (error.unsupported) { try { value = this.value(el) } catch { value = null } } else value = error.code || '#VALUE!' }
    const style = Number(el?.getAttribute('s') || 0)
    const raw = formula !== undefined ? `=${formula}` : value == null ? '' : typeof value === 'boolean' ? value ? 'TRUE' : 'FALSE' : String(value)
    return { value, display: formatValue(value, this.styleViews[style]?.format, this.date1904), input: raw, ...(formula !== undefined ? { formula } : {}), style, kind: issue && !issue.unsupported ? 'error' : formula !== undefined ? 'formula' : value == null ? 'empty' : typeof value, ...(issue ? { issue } : {}) }
  }
  read(name, range) {
    const sheet = this.sheet(name); const root = this.doc(sheet.part).documentElement
    const bound = range ? parseRange(range) : null; const cells = {}; let rows = 0; let cols = 0; const warnings = []
    for (const [ref, el] of sheet.cells) {
      const at = parseRef(ref); rows = Math.max(rows, at.row); cols = Math.max(cols, at.col)
      if (bound && !inside(ref, bound)) continue
      const view = this.viewCell(sheet, ref, el); cells[ref] = view
      if (view.issue?.unsupported) warnings.push({ ref, message: view.issue.message })
    }
    const columnWidths = {}; const hiddenColumns = []
    for (const col of children(child(root, 'cols'), 'col')) {
      const min = Number(col.getAttribute('min')); const max = Math.min(MAX_COL, Number(col.getAttribute('max')))
      for (let i = min; i <= max; i++) { if (col.hasAttribute('width')) columnWidths[i] = Math.max(32, Math.min(600, Number(col.getAttribute('width')) * 7 + 5)); if (col.getAttribute('hidden') === '1') hiddenColumns.push(i) }
    }
    const rowHeights = {}; const hiddenRows = []
    for (const [i, row] of sheet.rows) { if (row.hasAttribute('ht')) rowHeights[i] = Math.max(22, Math.min(300, Number(row.getAttribute('ht')) * 4 / 3)); if (row.getAttribute('hidden') === '1') hiddenRows.push(i) }
    return { name: sheet.name, sheets: this.sheets.filter(s => !s.hidden).map(s => s.name), rows, cols, cells, styles: this.styleViews, merges: sheet.merges, columnWidths, rowHeights, hiddenColumns, hiddenRows, protected: sheet.protected, warnings: warnings.slice(0, 100), warningCount: warnings.length, supportedFunctions: SUPPORTED_FUNCTIONS }
  }
  ensureCell(sheet, ref) {
    if (sheet.cells.has(ref)) return sheet.cells.get(ref)
    const at = parseRef(ref); const doc = this.doc(sheet.part); let row = sheet.rows.get(at.row)
    if (!row) { row = make(doc, 'row', { r: at.row }); const after = children(sheet.data, 'row').find(n => Number(n.getAttribute('r')) > at.row); sheet.data.insertBefore(row, after || null); sheet.rows.set(at.row, row) }
    const el = make(doc, 'c', { r: ref }); const after = children(row, 'c').find(n => parseRef(n.getAttribute('r')).col > at.col); row.insertBefore(el, after || null); sheet.cells.set(ref, el); return el
  }
  clearPayload(el) { for (const n of children(el)) if (['f','v','is'].includes(n.localName)) el.removeChild(n); el.removeAttribute('t') }
  payload(el, node) { el.insertBefore(node, child(el, 'extLst') || null); return node }
  setPayload(el, raw) {
    this.clearPayload(el); const doc = el.ownerDocument
    if (raw === null || raw === '') return
    if (typeof raw === 'string' && raw.startsWith('=') && raw.length > 1) { this.payload(el,putText(make(doc, 'f'), raw.slice(1))); return }
    if (typeof raw === 'boolean') { el.setAttribute('t', 'b'); this.payload(el,putText(make(doc, 'v'), raw ? '1' : '0')); return }
    if (typeof raw === 'string' && /^(TRUE|FALSE)$/iu.test(raw)) { el.setAttribute('t', 'b'); this.payload(el,putText(make(doc, 'v'), raw.toUpperCase() === 'TRUE' ? '1' : '0')); return }
    const str = String(raw); const escaped = str.startsWith("'"); const numeric = !escaped && /^-?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/u.test(str.trim()) && !/^-?0\d/u.test(str.trim()) && Number.isFinite(Number(str)) && str.trim().replace(/\D/gu, '').length <= 15
    if (typeof raw === 'number' || numeric) { this.payload(el,putText(make(doc, 'v'), typeof raw === 'number' ? String(raw) : str.trim())); return }
    el.setAttribute('t', 'inlineStr'); const is = make(doc, 'is'); const t = putText(make(doc, 't'), escaped ? str.slice(1) : str); t.setAttribute('xml:space', 'preserve'); is.appendChild(t); this.payload(el,is)
  }
  detachShared(sheet, el) {
    const f = child(el, 'f'); if (f?.getAttribute('t') !== 'shared') return
    const si = f.getAttribute('si')
    for (const candidate of sheet.cells.values()) { const cf = child(candidate, 'f'); if (cf?.getAttribute('t') === 'shared' && cf.getAttribute('si') === si) { const formula = this.formula(sheet, candidate); for (const attr of ['t','si','ref']) cf.removeAttribute(attr); putText(cf, formula) } }
  }
  apply(name, edits) {
    const sheet = this.sheet(name)
    if (sheet.protected) throw fail('这张工作表受保护，请先在 Excel/WPS 取消保护', 'protected')
    if (!Array.isArray(edits) || !edits.length || edits.length > 10000) throw fail('一次编辑需要 1 到 10000 个单元格', 'bad-edits')
    const seen = new Set(); let inputBytes = 0; const normalized = edits.map(edit => {
      if (!edit || typeof edit !== 'object') throw fail('单元格修改格式无效', 'bad-edits')
      const ref = parseRef(edit.ref).ref
      if (seen.has(ref)) throw fail(`一次修改中重复出现 ${ref}`, 'bad-edits'); seen.add(ref)
      if (sheet.arrays.some(r => inside(ref, r))) throw fail(`${ref} 位于数组公式中，请在 Excel/WPS 修改这个区域`, 'array-formula')
      const merge = sheet.merges.map(parseRange).find(r => inside(ref, r)); const at = parseRef(ref)
      if (merge && (at.row !== merge.top || at.col !== merge.left)) throw fail(`${ref} 是合并单元格的一部分，请修改左上角`, 'merged-cell')
      if (!Object.hasOwn(edit, 'value') && !edit.style) throw fail('需要 value 或 style', 'bad-edits')
      if (Object.hasOwn(edit, 'value') && edit.value !== null && !['string','number','boolean'].includes(typeof edit.value)) throw fail('单元格值只能是文字、数字、布尔值或空值', 'bad-edits')
      if (typeof edit.value === 'number' && !Number.isFinite(edit.value)) throw fail('数字必须是有限值', 'bad-edits')
      if (typeof edit.value === 'string' && edit.value.length > 32767) throw fail('单元格文字超过 32767 字符', 'bad-edits')
      if (typeof edit.value === 'string') inputBytes += Buffer.byteLength(edit.value)
      if (inputBytes > 2 * 1024 * 1024) throw fail('一次修改超过 2 MB，请分批编辑', 'bad-edits')
      if (typeof edit.value === 'string' && edit.value.startsWith('=') && edit.value.length > 1) {
        try { parseFormula(edit.value) } catch { throw fail(`${ref} 的公式格式不完整或语法暂不支持，请检查括号和参数；复杂公式请在 Excel/WPS 输入`, 'bad-formula') }
        edit = { ...edit, value: normalizeFormula(edit.value) }
      }
      const input = parseCellInput(edit.value, this.date1904)
      return { ...edit, ...(Object.hasOwn(edit, 'value') ? { value: input.value } : {}), ...(input.format ? { style: { format: input.format, ...edit.style } } : {}), ref }
    })
    const changes = []
    for (const edit of normalized) {
      const el = this.ensureCell(sheet, edit.ref); const before = this.viewCell(sheet, edit.ref, el)
      if (Object.hasOwn(edit, 'value')) { this.detachShared(sheet, el); this.setPayload(el, edit.value) }
      if (edit.style) el.setAttribute('s', String(this.styles.patch(Number(el.getAttribute('s') || 0), edit.style)))
      changes.push({ ref: edit.ref, before: before.input, after: Object.hasOwn(edit, 'value') ? edit.value : before.input, ...(edit.style ? { style: edit.style } : {}) })
    }
    this.dirty.add(sheet.part); this.styleViews = this.styles.read(); this.computed.clear(); this.steps = 0
    const dimension = child(this.doc(sheet.part).documentElement, 'dimension')
    if (dimension) { let row = 1; let col = 1; for (const ref of sheet.cells.keys()) { const p = parseRef(ref); row = Math.max(row,p.row); col = Math.max(col,p.col) }; dimension.setAttribute('ref', `A1:${colName(col)}${row}`) }
    this.recalculate(); this.forceRecalc(); this.removeCalcChain()
    return changes
  }
  recalculate() {
    for (const sheet of this.sheets) {
      this.loadSheet(sheet)
      for (const [ref, el] of sheet.cells) {
        if (!child(el, 'f')) continue
        let value; let error
        try { value = this.calculate(sheet, ref) } catch (e) { if (e.limit) return; if (e.unsupported) continue; error = e.code === '#CYCLE!' ? '#REF!' : e.code || '#VALUE!'; value = error }
        const type = error ? 'e' : typeof value === 'string' ? 'str' : typeof value === 'boolean' ? 'b' : ''
        const v = type === 'b' ? value ? '1' : '0' : value == null ? '0' : String(value)
        if ((el.getAttribute('t') || '') === type && child(el, 'v')?.textContent === v) continue
        if (type) el.setAttribute('t', type); else el.removeAttribute('t')
        let node = child(el, 'v'); if (!node) { node = make(el.ownerDocument, 'v'); this.payload(el,node) }; putText(node,v); this.dirty.add(sheet.part)
      }
    }
  }
  forceRecalc() {
    const doc = this.doc('xl/workbook.xml'); let calc = child(doc.documentElement, 'calcPr')
    if (!calc) { calc = make(doc, 'calcPr'); const later = ['oleSize','customWorkbookViews','pivotCaches','smartTagPr','smartTagTypes','webPublishing','fileRecoveryPr','webPublishObjects','extLst']; doc.documentElement.insertBefore(calc, children(doc.documentElement).find(n => later.includes(n.localName)) || null) }
    if (calc.getAttribute('fullCalcOnLoad') !== '1') { calc.setAttribute('fullCalcOnLoad', '1'); this.dirty.add('xl/workbook.xml') }
  }
  removeCalcChain() {
    if (!this.parts.has('xl/calcChain.xml')) return
    this.deleted.add('xl/calcChain.xml')
    for (const part of ['xl/_rels/workbook.xml.rels','[Content_Types].xml']) {
      const doc = this.doc(part)
      for (const el of children(doc.documentElement)) if ((el.getAttribute('Type') || '').endsWith('/calcChain') || el.getAttribute('PartName') === '/xl/calcChain.xml') { el.parentNode.removeChild(el); this.dirty.add(part) }
    }
  }
  toBuffer() {
    const changes = new Map([...this.dirty].filter(name=>!this.deleted.has(name)).map(name=>[name, Buffer.from(serializeXml(this.docs.get(name)))]))
    const budget = { bytes:0, elements:0, cells:0 }
    // Never save a workbook that this editor's own safety bounds cannot reopen.
    for (const name of this.checkedXml) if (!this.deleted.has(name)) preflightXml(changes.get(name) || this.parts.get(name).data, budget)
    const bytes = writeZip(this.members.filter(m => !this.deleted.has(m.name)).map(m => changes.has(m.name) ? { name:m.name, data:changes.get(m.name) } : { name:m.name, raw:m.raw, method:m.method, crc:m.crc, usize:m.data.length, flags:m.flags }))
    if (bytes.length > 30 * 1024 * 1024) throw fail('保存后的工作簿超过 30 MB，本次修改未写入', 'too-large')
    return bytes
  }
}

/** Convert only unambiguous input; leading apostrophes keep exact text. */
function parseCellInput(value, date1904) {
  if (typeof value !== 'string' || value.startsWith("'") || value.startsWith('=')) return { value }
  const text = value.trim(), percent = /^([+-]?(?:\d+(?:\.\d*)?|\.\d+))%$/u.exec(text)
  if (percent && percent[1].replace(/\D/gu, '').length <= 15) return { value: Number(percent[1]) / 100, format: text.includes('.') ? '0.00%' : '0%' }
  if (/^-?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d+)?$/u.test(text) && text.replace(/\D/gu, '').length <= 15) return { value: Number(text.replaceAll(',', '')), format: text.includes('.') ? '#,##0.00' : '#,##0' }
  const iso = /^(\d{4})-(\d{2})-(\d{2})$/u.exec(text)
  if (iso && Number(iso[1]) >= 1900) {
    const stamp = Date.UTC(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]))
    if (new Date(stamp).toISOString().slice(0, 10) === text) {
      const epoch = Date.UTC(date1904 ? 1904 : 1899, date1904 ? 0 : 11, date1904 ? 1 : 31)
      return { value: (stamp - epoch) / 86400000 + (!date1904 && stamp >= Date.UTC(1900, 2, 1) ? 1 : 0), format: 'yyyy-mm-dd' }
    }
  }
  return { value }
}
