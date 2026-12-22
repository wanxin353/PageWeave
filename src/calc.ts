import {
  attr,
  child,
  textOf,
  cellKey,
  sheetIndex,
  xmlPartOf,
  workbookIndex,
  readXlsx,
  saveXlsx,
  tokenizeFormula,
  type Element,
  type XlsxPackage,
  type WorkbookIndex,
  type ReferenceToken,
  type FormulaToken,
} from '@xlsx-editor.dev/core/store'
import { cellValue, type CellValue } from '@xlsx-editor.dev/core/cascade'

// A bounded numeric subset. Unknown syntax or unsupported data types leave Excel's
// original formula and cache untouched. Workbook expressions never run as JS.
type Scalar = number | string | boolean | null
type Arg = Scalar | Scalar[]
const unsupported = (): never => {
  throw Error('无法在本地计算该公式')
}
const num = (v: Arg): number => (v === null ? 0 : typeof v === 'number' ? v : unsupported())
const finite = (n: number) => (Number.isFinite(n) ? n : unsupported())
const precedence = new Map(
  ['= <> < > <= >=', '&', '+ -', '* /', '^'].flatMap((group, i) =>
    group.split(' ').map((op) => [op, i + 1] as const),
  ),
)
function op(a: Arg, k: string, b: Arg): Scalar {
  if (k === '&' && !Array.isArray(a) && !Array.isArray(b)) {
    const out = String(a ?? '') + String(b ?? '')
    return out.length <= 32767 ? out : unsupported()
  }
  const x = num(a),
    y = num(b)
  switch (k) {
    case '+':
      return finite(x + y)
    case '-':
      return finite(x - y)
    case '*':
      return finite(x * y)
    case '/':
      return finite(x / y)
    case '^':
      return finite(x ** y)
    case '=':
      return x === y
    case '<>':
      return x !== y
    case '<':
      return x < y
    case '>':
      return x > y
    case '<=':
      return x <= y
    case '>=':
      return x >= y
    default:
      return unsupported()
  }
}
function call(name: string, args: Arg[]): Arg {
  if (
    name === 'IF' &&
    (args.length === 2 || args.length === 3) &&
    (typeof args[0] === 'boolean' || typeof args[0] === 'number')
  )
    return args[0] ? args[1] : (args[2] ?? false)
  if (name === 'ABS' && args.length === 1) return Math.abs(num(args[0]))
  if (name === 'ROUND' && args.length === 2) {
    const n = num(args[0]),
      scale = 10 ** Math.trunc(num(args[1]))
    return finite((Math.sign(n) * Math.round(Math.abs(n) * scale)) / scale)
  }
  if (name !== 'COUNTA' && args.some((a) => typeof a === 'string' || typeof a === 'boolean'))
    return unsupported()
  const values = args.flat()
  const numbers = values.filter((v): v is number => typeof v === 'number')
  const sum = () => numbers.reduce((a, b) => a + b, 0)
  switch (name) {
    case 'SUM':
      return finite(sum())
    case 'COUNT':
      return numbers.length
    case 'COUNTA':
      return values.filter((v) => v !== null).length
    case 'AVERAGE':
      return finite(sum() / numbers.length)
    case 'MAX':
      return numbers.length ? numbers.reduce((a, b) => Math.max(a, b)) : 0
    case 'MIN':
      return numbers.length ? numbers.reduce((a, b) => Math.min(a, b)) : 0
    case 'PRODUCT':
      return numbers.length ? finite(numbers.reduce((a, b) => a * b)) : 0
    default:
      return unsupported()
  }
}
function evaluate(text: string, read: (t: ReferenceToken) => Arg): Scalar {
  const parsed = tokenizeFormula(text)
  if (!parsed.ok) return unsupported()
  const tokens = parsed.tokens.filter((t) => t.kind !== 'space')
  let cursor = 0
  const peek = (): FormulaToken | undefined => tokens[cursor]
  const take = (s: string) => {
    if (peek()?.text !== s) return false
    cursor++
    return true
  }
  function atom(): Arg {
    const t = tokens[cursor++]
    if (!t) return unsupported()
    if (t.kind === 'number') return finite(Number(t.text))
    if (t.kind === 'string') return t.text.slice(1, -1).replaceAll('""', '"')
    if (t.kind === 'boolean') return t.text.toUpperCase() === 'TRUE'
    if (t.kind === 'reference') return read(t)
    if (t.text === '-' || t.text === '+') return (t.text === '-' ? -1 : 1) * num(atom())
    if (t.kind === 'open') {
      const value = expression(1)
      if (!take(')')) return unsupported()
      return value
    }
    if (t.kind === 'function' && take('(')) {
      const args: Arg[] = []
      do {
        args.push(expression(1))
      } while (take(','))
      if (!take(')')) return unsupported()
      return call(t.text.toUpperCase(), args)
    }
    return unsupported()
  }
  function expression(level: number): Arg {
    let a = atom()
    while (take('%')) a = num(a) / 100
    while (peek()) {
      const k = peek()!.text
      const priority = precedence.get(k) ?? 0
      if (priority < level) break
      cursor++
      a = op(a, k, expression(priority + 1))
    }
    return a
  }
  const result = expression(1)
  return cursor === tokens.length && !Array.isArray(result) ? result : unsupported()
}

function calculator(pkg: XlsxPackage, index: WorkbookIndex) {
  const owners = new Map<Element, number>()
  const sheets = index.sheets.map((s) => {
    const part = xmlPartOf(pkg, s.partName)
    if (!part || s.kind !== 'worksheet') return
    const sheet = sheetIndex(part)
    if (sheet.formulas)
      for (const c of sheet.cells.values()) if (child(c.el, 'x:f')) owners.set(c.el, s.index)
    return sheet
  })
  const memo = new Map<Element, Scalar | undefined>()
  let budget = 600000
  function value(el: Element | undefined, depth: number): Scalar {
    if (!el) return null
    const f = child(el, 'x:f')
    if (!f) {
      const v = cellValue(pkg, index, el, false).value
      if (v.kind === 'empty') return null
      if (v.kind === 'string') return v.text
      return 'value' in v ? v.value : unsupported()
    }
    if (memo.has(el)) {
      const v = memo.get(el)
      return v === undefined ? unsupported() : v
    }
    // Mark in progress before following references to break cycles.
    memo.set(el, undefined)
    if (depth > 64 || --budget < 0 || !owners.has(el) || (attr(f, 't') ?? 'normal') !== 'normal')
      return unsupported()
    const v =
      evaluate(textOf(f), (ref) => {
        if (ref.sheet && (ref.sheet.book || ref.sheet.sheets.length !== 1)) return unsupported()
        const sheetIndex = ref.sheet
          ? index.sheets.findIndex((s) => s.name.toUpperCase() === ref.sheet!.sheets[0].toUpperCase())
          : owners.get(el)!
        const sheet = sheets[sheetIndex]
        if (!sheet || !ref.from.row || !ref.from.col) return unsupported()
        const row = ref.from.row.index,
          col = ref.from.col.index
        const cell = (r: number, c: number) => value(sheet.cells.get(cellKey(r, c))?.el, depth + 1)
        if (ref.shape === 'cell') return cell(row, col)
        if (!ref.to?.row || !ref.to.col) return unsupported()
        const y = ref.to.row.index,
          x = ref.to.col.index
        budget -= (Math.abs(y - row) + 1) * (Math.abs(x - col) + 1)
        if (budget < 0) return unsupported()
        const list: Scalar[] = []
        for (let r = Math.min(row, y); r <= Math.max(row, y); r++)
          for (let c = Math.min(col, x); c <= Math.max(col, x); c++) list.push(cell(r, c))
        return list
      }) ?? 0
    if (typeof v === 'string' && (v.length > 32767 || /_x[\da-f]{4}_/i.test(v))) return unsupported()
    memo.set(el, v)
    return v
  }
  return (el: Element): CellValue | undefined => {
    try {
      const v = value(el, 0)
      if (typeof v === 'number') return { kind: 'number', value: v }
      if (typeof v === 'boolean') return { kind: 'boolean', value: v }
      if (typeof v === 'string') return { kind: 'string', text: v }
    } catch {
      /* A formula outside the supported subset uses the original cache. */
    }
  }
}

const calculators = new WeakMap<XlsxPackage, ReturnType<typeof calculator>>()
export function computedValue(pkg: XlsxPackage, index: WorkbookIndex, cell: Element) {
  if (!child(cell, 'x:f')) return
  let resolve = calculators.get(pkg)
  if (!resolve) {
    resolve = calculator(pkg, index)
    calculators.set(pkg, resolve)
  }
  return resolve(cell)
}

// The original stale flag covers the whole sheet. Warn only for results that
// could not be calculated locally. A grid revision creates a new package.
type SheetPart = Parameters<typeof sheetIndex>[0]
const checks = new WeakMap<XlsxPackage, Map<SheetPart, boolean>>()
export function needsCalculation(pkg: XlsxPackage, index: WorkbookIndex, part: SheetPart) {
  let checked = checks.get(pkg)
  if (!checked) {
    checked = new Map()
    checks.set(pkg, checked)
  }
  const cached = checked.get(part)
  if (cached !== undefined) return cached
  for (const { el } of sheetIndex(part).cells.values()) {
    if (child(el, 'x:f') && !computedValue(pkg, index, el)) {
      checked.set(part, true)
      return true
    }
  }
  checked.set(part, false)
  return false
}

// Update only the formula result (<v>) and its type. Preserve the formula, cell
// style, and all other package parts, without mutating the grid's undo history.
export function withResults(bytes: Uint8Array) {
  const read = readXlsx(bytes)
  if (!read.ok) throw Error('无法校验表格，未写入文件')
  const { pkg } = read,
    index = workbookIndex(pkg)
  if (!index) return bytes
  const parts = new Map(pkg.parts)
  let changed = false
  for (const sheet of index.sheets) {
    const part = sheet.partName && parts.get(sheet.partName)
    if (!part || part.kind !== 'xml' || sheet.kind !== 'worksheet' || !sheetIndex(part.xml).formulas)
      continue
    let nextId = part.xml.nextId
    function update(el: Element): Element {
      if (el.kind === 'cell') {
        const f = child(el, 'x:f')
        if (!f) return el
        const result = computedValue(pkg, index!, el)
        if (!result || !('value' in result || result.kind === 'string')) return el
        const t = result.kind === 'string' ? 'str' : result.kind === 'boolean' ? 'b' : 'n'
        const raw =
          result.kind === 'string'
            ? result.text
            : result.kind === 'boolean'
              ? result.value
                ? '1'
                : '0'
              : String(result.value)
        const old = child(el, 'x:v')
        const v: Element = {
          ...(old || f),
          id: old?.id ?? 'pw' + nextId++,
          kind: 'value',
          local: 'v',
          attrs: [],
          children: [{ type: 'text', id: 'pw' + nextId++, value: raw }],
        }
        const children = el.children.filter((x) => x !== old)
        children.splice(children.indexOf(f) + 1, 0, v)
        const attrs = el.attrs.filter((a) => a.local !== 't' || a.ns !== '')
        attrs.push({ local: 't', ns: '', value: t })
        changed = true
        return { ...el, attrs, children }
      }
      if (!['worksheet', 'sheetData', 'row'].includes(el.kind)) return el
      return { ...el, children: el.children.map((c) => (c.type === 'element' ? update(c) : c)) }
    }
    const root = update(part.xml.root)
    parts.set(part.partName, { ...part, xml: { ...part.xml, root, nextId } })
  }
  return changed ? saveXlsx({ parts }) : bytes
}
