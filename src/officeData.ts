import { unzipSync, strFromU8 } from 'fflate'
import {
  child,
  textOf,
  readXlsx,
  workbookIndex,
  xmlPartOf,
  sheetIndex,
  formatCellRef,
} from '@xlsx-editor.dev/core/store'
import { cellValue } from '@xlsx-editor.dev/core/cascade'
import workbook from '../assets/empty.xlsx'
import deck from '../assets/empty.pptx'
import budget from '../assets/budget.xlsx'
import progress from '../assets/progress.pptx'

type Format = 'xlsx' | 'pptx'
const blanks = { xlsx: workbook, pptx: deck }
const examples = { xlsx: budget, pptx: progress }
export const newOffice = (kind: Format, example = false) => (example ? examples : blanks)[kind].slice()

export function officeWarning(data: Uint8Array, kind: Format) {
  const names = new Set<string>()
  let size = 0
  try {
    unzipSync(data, {
      filter(entry) {
        names.add(entry.name)
        size += entry.originalSize
        return false
      },
    })
  } catch {
    throw Error('无法打开此文件，请确认文件完整且未加密。')
  }
  if (!names.has(kind === 'xlsx' ? 'xl/workbook.xml' : 'ppt/presentation.xml'))
    throw Error('文件内容与扩展名不符，或文件已加密。')
  if (size > 512 * 1024 * 1024 || names.size > 10000) throw Error('文件解压后过大，建议先拆分文件。')
  if (
    [...names].some((n) =>
      /vbaProject\.bin|_xmlsignatures\/|\/(embeddings|activeX|externalLinks|pivotTables|slicers|diagrams|charts|ctrlProps|model)\//i.test(
        n,
      ),
    )
  )
    return '此文件包含复杂对象、链接或签名。请另存副本并核对内容。'
  return ''
}

export type OfficeLine = { text: string; index: number; ref?: string }
export function officeLines(data: Uint8Array, kind: Format): OfficeLine[] {
  officeWarning(data, kind)
  if (kind === 'xlsx') {
    const read = readXlsx(data)
    if (!read.ok) return []
    const { pkg } = read,
      index = workbookIndex(pkg)
    if (!index) return []
    const lines: OfficeLine[] = []
    for (const sheet of index.sheets) {
      const part = xmlPartOf(pkg, sheet.partName)
      if (!part || sheet.state !== 'visible') continue
      lines.push({ text: sheet.name, index: sheet.index })
      for (const { el, row, col } of sheetIndex(part).cells.values()) {
        const { value } = cellValue(pkg, index, el, false)
        const f = textOf(child(el, 'x:f'))
        const s =
          value.kind === 'string'
            ? value.text
            : value.kind === 'date'
              ? value.iso
              : 'value' in value
                ? String(value.value)
                : ''
        if (s || f)
          lines.push({
            text: s + (f ? ' =' + f : ''),
            index: sheet.index,
            ref: formatCellRef({ row, col }),
          })
      }
    }
    return lines
  }
  const files = unzipSync(data, {
    filter: (f) =>
      /^ppt\/(presentation\.xml|_rels\/presentation\.xml\.rels|slides\/[^/]+\.xml)$/.test(f.name),
  })
  const parse = (name: string) => new DOMParser().parseFromString(strFromU8(files[name]), 'text/xml')
  const elements = (name: string, tag: string) =>
    Array.from(parse(name).getElementsByTagNameNS('*', tag))
  const targets = new Map(
    elements('ppt/_rels/presentation.xml.rels', 'Relationship').map((r) => [
      r.getAttribute('Id'),
      r.getAttribute('Target') || '',
    ]),
  )
  // Work in presentation order. Slide filenames don't change when the user reorders slides.
  return elements('ppt/presentation.xml', 'sldId').map((slide, index) => {
    const id = Array.from(slide.attributes).find((a) => a.prefix && a.localName === 'id')?.value
    const target = targets.get(id || '') || ''
    const file = target.startsWith('/') ? target.slice(1) : 'ppt/' + target
    const text = files[file]
      ? elements(file, 'p')
          .map((p) => p.textContent || '')
          .join(' ')
      : ''
    return { index, text }
  })
}
