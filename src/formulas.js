import { parseRef, parseRange, refAt } from './refs.js'

export class FormulaError extends Error {
  constructor(code, detail = '') { super(detail || code); this.code = code; this.name = 'FormulaError' }
}
export class UnsupportedFormula extends FormulaError {
  constructor(detail) { super('#NAME?', detail); this.unsupported = true }
}
export class CalculationLimit extends UnsupportedFormula {
  constructor() { super('本次计算量超过上限，请在 Excel/WPS 重算'); this.limit = true }
}
const problem = code => { throw new FormulaError(code) }
const identifier = /^[\p{L}_\\][\p{L}\p{N}_.\\]*/u
const errors = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|NUM!|N\/A|NULL!|SPILL!|CALC!)/iu
export const SUPPORTED_FUNCTIONS = ['SUM','AVERAGE','MIN','MAX','COUNT','COUNTA','IF','IFERROR','ROUND','ROUNDUP','ROUNDDOWN','ABS','INT','MOD','AND','OR','NOT','SUMIF','COUNTIF','RANK','RANK.EQ','LEN','LEFT','RIGHT','MID','TRIM','UPPER','LOWER','CONCAT','CONCATENATE']

function tokenize(text) {
  if (text.length > 8192) throw new UnsupportedFormula('公式超过 8192 个字符')
  const out = []; let i = 0
  while (i < text.length) {
    if (/\s/u.test(text[i])) { i++; continue }
    const rest = text.slice(i)
    const error = errors.exec(rest)
    if (error) { out.push({ type: 'error', value: error[0].toUpperCase() }); i += error[0].length; continue }
    if (rest[0] === '"' || rest[0] === "'") {
      const quote = rest[0]; let value = ''; i++; let closed = false
      while (i < text.length) {
        if (text[i] === quote) {
          if (text[i + 1] === quote) { value += quote; i += 2; continue }
          i++; closed = true; break
        }
        value += text[i++]
      }
      if (!closed) problem('#VALUE!')
      out.push({ type: quote === '"' ? 'string' : 'sheet', value }); continue
    }
    const number = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/u.exec(rest)
    if (number) { out.push({ type: 'number', value: Number(number[0]) }); i += number[0].length; continue }
    const ref = /^\$?[A-Za-z]{1,3}\$?[1-9]\d*(?![\p{L}\p{N}_.])/u.exec(rest)
    if (ref && !/^\s*\(/u.test(rest.slice(ref[0].length))) {
      out.push({ type: 'ref', value: ref[0] }); i += ref[0].length; continue
    }
    const name = identifier.exec(rest)
    if (name) { out.push({ type: 'name', value: name[0] }); i += name[0].length; continue }
    const op = /^(?:<>|<=|>=|[+\-*/^%&=<>(),;:!])/u.exec(rest)
    if (!op) throw new UnsupportedFormula(`暂不支持公式中的「${rest.slice(0, 20)}」`)
    out.push({ type: 'op', value: op[0] === ';' ? ',' : op[0] }); i += op[0].length
  }
  out.push({ type: 'end', value: '' }); return out
}
const precedence = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1, '&': 2, '+': 3, '-': 3, '*': 4, '/': 4, '^': 5, ':': 8 }
export function parseFormula(formula) {
  const tokens = tokenize(String(formula).replace(/^=/u, '')); let at = 0
  const peek = () => tokens[at]
  const take = () => tokens[at++]
  const is = value => peek().type === 'op' && peek().value === value
  const expect = value => { const t = take(); if (t.type !== 'op' || t.value !== value) problem('#VALUE!') }
  function primary() {
    const t = take(); let node
    if (t.type === 'op' && (t.value === '+' || t.value === '-')) node = { type: 'unary', op: t.value, arg: expression(6) }
    else if (t.type === 'op' && t.value === '(') { node = expression(0); expect(')') }
    else if (['number', 'string'].includes(t.type)) node = { type: 'literal', value: t.value }
    else if (t.type === 'error') node = { type: 'error', value: t.value }
    else if (['name', 'sheet', 'ref'].includes(t.type)) {
      if (is('!')) {
        take(); const next = take()
        if (next.type !== 'ref' && next.type !== 'name') problem('#REF!')
        if (t.value.includes('[') || t.value.includes(']')) { node = { type: 'unsupported', detail: '外部工作簿引用由 Excel/WPS 计算' }; return node }
        node = next.type === 'ref' ? { type: 'ref', ref: parseRef(next.value).ref, sheet: t.value } : { type: 'name', name: next.value, sheet: t.value }
      } else if (t.type === 'name' && is('(')) {
        take(); const args = []
        while (!is(')')) {
          if (peek().type === 'end') problem('#VALUE!')
          args.push(is(',') ? { type: 'literal', value: null } : expression(0))
          if (!is(',')) break
          take(); if (is(')')) args.push({ type: 'literal', value: null })
        }
        expect(')'); node = { type: 'call', name: t.value.toUpperCase(), args }
      } else if (t.type === 'ref') node = { type: 'ref', ref: parseRef(t.value).ref }
      else if (/^(TRUE|FALSE)$/iu.test(t.value)) node = { type: 'literal', value: t.value.toUpperCase() === 'TRUE' }
      else node = { type: 'name', name: t.value }
    } else problem('#VALUE!')
    while (is('%')) { take(); node = { type: 'unary', op: '%', arg: node } }
    return node
  }
  function expression(min) {
    let node = primary()
    while (peek().type === 'op' && precedence[peek().value] >= min) {
      const op = take().value; const priority = precedence[op]
      // Excel evaluates operators of equal precedence from left to right, including ^.
      const rhs = expression(priority + 1)
      if (op === ':') {
        if (node.type === 'ref' && rhs.type === 'ref' && (!rhs.sheet || rhs.sheet === node.sheet)) node = { type: 'range', sheet: node.sheet || rhs.sheet, range: `${node.ref}:${rhs.ref}` }
        else node = { type: 'unsupported', detail: '整行、整列、三维或动态区域引用由 Excel/WPS 计算' }
      } else node = { type: 'binary', op, left: node, right: rhs }
    }
    return node
  }
  const tree = expression(0)
  if (peek().type !== 'end') problem('#VALUE!')
  return tree
}
const isRange = value => value && typeof value === 'object' && Array.isArray(value.values)
function scalar(value) { if (value instanceof FormulaError) throw value; if (isRange(value)) { if (value.values.length !== 1) problem('#VALUE!'); return scalar(value.values[0]) }; return value }
function num(value) {
  const v = scalar(value)
  if (v == null || v === '') return 0
  if (typeof v === 'boolean') return Number(v)
  if (typeof v === 'number') { if (!Number.isFinite(v)) problem('#NUM!'); return v }
  if (typeof v === 'string' && /^\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?\s*$/u.test(v)) return Number(v)
  return problem('#VALUE!')
}
function truth(value) { const v = scalar(value); if (typeof v === 'string') { if (/^true$/iu.test(v)) return true; if (/^false$/iu.test(v)) return false; problem('#VALUE!') }; return Boolean(v) }
function text(value) { const v = scalar(value); return v == null ? '' : typeof v === 'boolean' ? (v ? 'TRUE' : 'FALSE') : String(v) }
function compare(a, b) {
  a = scalar(a); b = scalar(b)
  if (a == null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0
  if (b == null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0
  if (typeof a === 'string' && typeof b === 'string') { a = a.toLowerCase(); b = b.toLowerCase() }
  if (typeof a !== typeof b) { const order = { number: 0, string: 1, boolean: 2 }; return (order[typeof a] ?? 0) - (order[typeof b] ?? 0) }
  return a === b ? 0 : a > b ? 1 : -1
}
function criterion(raw) {
  if (typeof raw !== 'string') return v => compare(v, raw) === 0
  const m = /^(<=|>=|<>|=|<|>)(.*)$/u.exec(raw); const op = m?.[1] || '='; const rhs = m?.[2] ?? raw
  const n = rhs.trim() !== '' && Number.isFinite(Number(rhs)) ? Number(rhs) : rhs
  if (typeof n === 'string' && /[?*~]/u.test(n) && ['=', '<>'].includes(op)) {
    let pattern = ''
    for (let i = 0; i < n.length; i++) {
      let c = n[i]
      if (c === '~' && i + 1 < n.length) { c = n[++i]; pattern += c.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&') }
      else pattern += c === '*' ? '.*' : c === '?' ? '.' : c.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&')
    }
    const re = new RegExp(`^${pattern}$`, 'iu'); return v => op === '=' ? re.test(text(v)) : !re.test(text(v))
  }
  return v => {
    // Numeric criteria do not treat arbitrary text as larger than every number.
    if (typeof n === 'number' && typeof v !== 'number') {
      if (typeof v === 'string' && v.trim() && Number.isFinite(Number(v)) && ['=', '<>'].includes(op)) v = Number(v)
      else if (v == null && ['=', '<>'].includes(op)) v = 0
      else return op === '<>'
    }
    const c = compare(v, n); return ({ '=': c === 0, '<>': c !== 0, '<': c < 0, '>': c > 0, '<=': c <= 0, '>=': c >= 0 })[op]
  }
}

/** A pure evaluator. The workbook supplies cell/name lookup; no eval, filesystem or network. */
export function evaluateFormula(tree, ctx) {
  const tick = (cost = 1) => { ctx.tick?.(cost) }
  function evaluate(node) {
    tick()
    if (node.type === 'unsupported') throw new UnsupportedFormula(node.detail)
    if (node.type === 'literal') return node.value
    if (node.type === 'error') return problem(node.value)
    if (node.type === 'ref') return ctx.cell(node.sheet, node.ref)
    if (node.type === 'name') return ctx.name(node.sheet, node.name)
    if (node.type === 'range') {
      const range = parseRange(node.range)
      const size = (range.bottom - range.top + 1) * (range.right - range.left + 1)
      // Reserve range work before allocating or resolving cells; limits are not values.
      if (size > 100000) throw new UnsupportedFormula('公式区域超过 10 万格，请在 Excel/WPS 重算')
      tick(size)
      const values = []
      for (let row = range.top; row <= range.bottom; row++) for (let col = range.left; col <= range.right; col++) {
        try { values.push(ctx.cell(node.sheet, refAt(row, col))) }
        catch (error) { if (error.limit || error.unsupported) throw error; if (error instanceof FormulaError) values.push(error); else throw error }
      }
      return { values, rows: range.bottom - range.top + 1, cols: range.right - range.left + 1 }
    }
    if (node.type === 'unary') { const n = num(evaluate(node.arg)); return node.op === '-' ? -n : node.op === '%' ? n / 100 : n }
    if (node.type === 'binary') {
      const a = evaluate(node.left); const b = evaluate(node.right)
      if (node.op === '&') { const x = text(a), y = text(b); tick(x.length + y.length); if (x.length + y.length > 32767) problem('#VALUE!'); return x + y }
      if (['=', '<>', '<', '>', '<=', '>='].includes(node.op)) { const c = compare(a, b); return ({ '=': c === 0, '<>': c !== 0, '<': c < 0, '>': c > 0, '<=': c <= 0, '>=': c >= 0 })[node.op] }
      const x = num(a); const y = num(b)
      if (node.op === '/' && y === 0) problem('#DIV/0!')
      const out = ({ '+': () => x + y, '-': () => x - y, '*': () => x * y, '/': () => x / y, '^': () => x ** y })[node.op]()
      if (!Number.isFinite(out)) problem('#NUM!')
      return out
    }
    if (node.type !== 'call') problem('#VALUE!')
    const { name, args } = node
    if (!SUPPORTED_FUNCTIONS.includes(name)) throw new UnsupportedFormula(`暂不支持 ${name} 函数`)
    const arity = (min, max = min) => { if (args.length < min || args.length > max) problem('#VALUE!') }
    const arg = i => evaluate(args[i])
    const flat = (nodes = args, { count = false, countAll = false } = {}) => nodes.flatMap(n => {
      let v
      try { v = evaluate(n) } catch (error) { if (error instanceof FormulaError && !error.unsupported && countAll) return [{ value: error, indirect: true }]; if (count && ['ref', 'range', 'name'].includes(n.type) && error instanceof FormulaError && !error.unsupported) return []; throw error }
      const indirect = ['range', 'ref', 'name'].includes(n.type)
      return (isRange(v) ? v.values : [v]).map(value => ({ value, indirect }))
    })
    if (name === 'IF') { arity(2, 3); return truth(arg(0)) ? arg(1) : args[2] ? arg(2) : false }
    if (name === 'IFERROR') { arity(2); try { return scalar(arg(0)) } catch (error) { if (error instanceof FormulaError && !error.unsupported) return arg(1); throw error } }
    if (['SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA'].includes(name)) {
      arity(1, 255)
      const list = flat(args, { count: name === 'COUNT', countAll: name === 'COUNTA' })
      if (name === 'COUNTA') { for (const { value } of list) if (value instanceof UnsupportedFormula) throw value; return list.filter(({ value }) => value !== null && value !== undefined).length }
      const numbers = []
      for (const { value, indirect } of list) {
        if (value instanceof UnsupportedFormula) throw value
        if (value instanceof FormulaError) { if (name === 'COUNT') continue; throw value }
        if (typeof value === 'number') numbers.push(value)
        else if (!indirect && value != null) { try { numbers.push(num(value)) } catch (error) { if (name !== 'COUNT') throw error } }
      }
      if (name === 'COUNT') return numbers.length
      if (name === 'AVERAGE' && !numbers.length) problem('#DIV/0!')
      if (name === 'MIN') return numbers.length ? Math.min(...numbers) : 0
      if (name === 'MAX') return numbers.length ? Math.max(...numbers) : 0
      const sum = numbers.reduce((a, b) => a + b, 0)
      return name === 'AVERAGE' ? sum / numbers.length : sum
    }
    if (['AND', 'OR'].includes(name)) {
      arity(1, 255); const values = flat().filter(({ value, indirect }) => !indirect || typeof value === 'number' || typeof value === 'boolean' || value instanceof FormulaError).map(({ value }) => truth(value))
      if (!values.length) problem('#VALUE!')
      return name === 'AND' ? values.every(Boolean) : values.some(Boolean)
    }
    if (name === 'NOT') { arity(1); return !truth(arg(0)) }
    if (['ROUND', 'ROUNDUP', 'ROUNDDOWN'].includes(name)) {
      arity(2); const n = num(arg(0)); const digits = Math.trunc(num(arg(1)))
      if (Math.abs(digits) > 100) problem('#NUM!')
      const scale = 10 ** digits; const v = Math.abs(n) * scale
      const tolerance = Number.EPSILON * v
      const rounded = name === 'ROUNDUP' ? Math.ceil(v - tolerance) : name === 'ROUNDDOWN' ? Math.floor(v + tolerance) : Math.floor(v + 0.5 + tolerance)
      return Math.sign(n) * rounded / scale
    }
    if (name === 'ABS' || name === 'INT') { arity(1); return name === 'ABS' ? Math.abs(num(arg(0))) : Math.floor(num(arg(0))) }
    if (name === 'MOD') { arity(2); const x = num(arg(0)); const y = num(arg(1)); if (!y) problem('#DIV/0!'); return x - y * Math.floor(x / y) }
    if (name === 'SUMIF' || name === 'COUNTIF') {
      arity(2, name === 'SUMIF' ? 3 : 2); const ranges = arg(0); const values = isRange(ranges) ? ranges.values : [ranges]
      const match = criterion(scalar(arg(1))); const sums = args[2] ? arg(2) : ranges; const sumValues = isRange(sums) ? sums.values : [sums]
      if (sumValues.length !== values.length) throw new UnsupportedFormula('SUMIF 的条件区与求和区需要同样大小')
      let result = 0
      values.forEach((v, i) => { if (v instanceof UnsupportedFormula) throw v; if (v instanceof FormulaError) return; if (!match(v)) return; if (name === 'COUNTIF') result++; else { const s = sumValues[i]; if (s instanceof FormulaError) throw s; if (typeof s === 'number') result += s } })
      return result
    }
    if (name === 'RANK' || name === 'RANK.EQ') {
      arity(2, 3); const n = num(arg(0)); const v = arg(1); const all = isRange(v) ? v.values : [v]; for (const item of all) if (item instanceof FormulaError) throw item; const values = all.filter(x => typeof x === 'number'); const ascending = args[2] ? num(arg(2)) !== 0 : false
      if (!values.includes(n)) problem('#N/A')
      return 1 + values.filter(x => ascending ? x < n : x > n).length
    }
    if (['LEN', 'TRIM', 'UPPER', 'LOWER'].includes(name)) { arity(1); const s = text(arg(0)); return name === 'LEN' ? [...s].length : name === 'TRIM' ? s.trim().replace(/ +/gu, ' ') : name === 'UPPER' ? s.toUpperCase() : s.toLowerCase() }
    if (name === 'CONCAT' || name === 'CONCATENATE') {
      arity(1, 255); const parts = []; let length = 0
      for (const { value } of flat()) { const s = text(value); length += s.length; tick(s.length); if (length > 32767) problem('#VALUE!'); parts.push(s) }
      return parts.join('')
    }
    if (name === 'LEFT' || name === 'RIGHT') { arity(1, 2); const s = [...text(arg(0))]; const n = args[1] ? Math.trunc(num(arg(1))) : 1; if (n < 0) problem('#VALUE!'); return (name === 'LEFT' ? s.slice(0, n) : n ? s.slice(-n) : []).join('') }
    if (name === 'MID') { arity(3); const s = [...text(arg(0))]; const start = Math.trunc(num(arg(1))); const n = Math.trunc(num(arg(2))); if (start < 1 || n < 0) problem('#VALUE!'); return s.slice(start - 1, start - 1 + n).join('') }
    throw new UnsupportedFormula(`暂不支持 ${name} 函数`)
  }
  const evaluated = evaluate(tree)
  const value = ctx.allowRange ? evaluated : scalar(evaluated)
  if (typeof value === 'number' && !Number.isFinite(value)) problem('#NUM!')
  return value
}

/** OOXML comma separators; punctuation inside literals stays exact. */
export function normalizeFormula(input) {
  let out = '', quote = ''
  for (let i = 0; i < input.length; i++) {
    const c = input[i]
    if (quote) {
      out += c
      if (c === quote) { if (input[i + 1] === quote) out += input[++i]; else quote = '' }
    } else if (c === '"' || c === "'") { quote = c; out += c }
    else out += c === ';' ? ',' : c
  }
  return out
}
