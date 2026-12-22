import React, { useRef, useState } from 'react'
import { XlsxEditor, type XlsxEditorRef, type EditorSnapshot } from '@xlsx-editor.dev/react'
import {
  PptxEditor,
  type PptxEditorRef,
  usePptxEditor,
  useSlideshow,
  requestFindBar,
} from '@pptx-editor.dev/react'
import { createFontSource } from '@pptx-editor.dev/core/editor'
import { formatCellRef } from '@xlsx-editor.dev/core/store'
import pptChinese from '@pptx-editor.dev/i18n/zh-CN'
import '@xlsx-editor.dev/react/styles.css'
import '@pptx-editor.dev/core/styles/editor.css'
import {
  Search,
  ChevronRight,
  X,
  Plus,
  Copy,
  Trash2,
  TextCursorInput,
  Play,
  Presentation,
  Sigma,
} from 'lucide-react'
import { Btn } from './ui'
import { type UI } from './core'
import { officeLines, type OfficeLine } from './officeData'
import { sheetChinese } from './sheetChinese'
import { withResults } from './calc'

const family = 'Noto Sans SC'
async function readFonts() {
  return Promise.all(
    ['regular.ttf', 'bold.ttf'].map(async (file, i) => {
      const res = await fetch(file)
      if (!res.ok) throw Error('无法加载本地中文字体')
      return {
        family,
        bytes: new Uint8Array(await res.arrayBuffer()),
        bold: i === 1,
        italic: false,
        origin: 'system',
      }
    }),
  )
}
let localFonts: ReturnType<typeof readFonts> | undefined
const sheetFonts = () => (localFonts ??= readFonts())
async function loadDeckFonts() {
  const faces = await sheetFonts()
  const sources = faces.flatMap(({ bytes, bold }) => {
    const f = createFontSource(bytes, { family, weight: bold ? 700 : 400, style: 'normal' })
    return 'source' in f ? [f.source] : []
  })
  return { sources, supportedFamilies: [family] }
}
let fontConfig: ReturnType<typeof loadDeckFonts> | undefined
const deckFonts = () => (fontConfig ??= loadDeckFonts())
const chineseNumbers = { decimal: '.', group: ',', currencySymbol: '¥' }

export function WorkbookPane({ b, p, dirty, mode, tick, act, msg, run }: UI) {
  const ref = useRef<XlsxEditorRef>(null)
  const revision = useRef(0),
    edit = useRef(false)
  const [showFind, setFind] = useState(false)
  const query = useRef<HTMLInputElement>(null)
  const last = useRef({ term: '', pos: -1 })
  const change = (s: EditorSnapshot) => {
    if (s.status !== 'ready') return
    const stats = (s.sheets[s.activeSheet]?.name || '') + '  ·  ' + (s.selectionRef || '').slice(0, 28)
    const zoom = Math.round(s.zoom * 100)
    b.editingCell = !!s.editing
    const moved = b.zoom !== zoom || stats !== b.stats
    b.stats = stats
    b.zoom = zoom
    const changed = s.revision !== revision.current || (s.editChanged && !edit.current)
    revision.current = s.revision
    edit.current = s.editChanged
    if (changed) dirty()
    else if (moved) tick()
  }
  b.commit = () => {
    const ed = ref.current?.getEditor()
    if (ed?.snapshot().editing && !ed.commitEdit().ok) throw Error('请先完成或取消当前单元格的编辑')
  }
  b.serialize = async () => {
    const bytes = ref.current?.save()
    if (!bytes) throw Error('表格尚未就绪或单元格输入无效，未写入文件')
    return withResults(bytes)
  }
  function go(line?: OfficeLine) {
    const ed = ref.current?.getEditor()
    if (!line || !ed?.setActiveSheet(line.index)) return
    ed.selectReference(line.ref || 'A1')
    ed.focus()
  }
  const lines = () => {
    const bytes = ref.current?.save()
    return bytes ? officeLines(bytes, 'xlsx') : []
  }
  function aggregate(fn: 'SUM' | 'AVERAGE') {
    const ed = ref.current?.getEditor()
    if (!ed) return
    b.commit?.()
    const s = ed.snapshot(),
      sel = s.selection
    if (!sel || (sel.ranges?.length ?? 1) > 1) return msg('请先选择一个连续区域')
    const { start, end } = sel.range
    let target = { row: end.row + 1, col: start.col }
    let range = s.selectionRef
    if (start.row === end.row && start.col === end.col) {
      if (s.activeCell?.content || start.row === 0)
        return msg('请框选要计算的数据，或选中下方的空白单元格。')
      target = start
      const cells = new Set(
        lines()
          .filter((x) => x.index === s.activeSheet)
          .map((x) => x.ref),
      )
      let row = start.row
      while (row > 0 && cells.has(formatCellRef({ row: row - 1, col: start.col }))) row--
      if (row === start.row) return msg('上方没有连续数据，请先框选要计算的区域。')
      range =
        formatCellRef({ row, col: start.col }) +
        ':' +
        formatCellRef({ row: start.row - 1, col: start.col })
    } else if (start.row === end.row) target = { row: start.row, col: end.col + 1 }
    if (target.row >= 1048576 || target.col >= 16384 || !ed.select(target))
      return msg('当前区域旁边没有可写的单元格。')
    if (ed.snapshot().activeCell?.content || ed.snapshot().selectionRef !== formatCellRef(target)) {
      ed.select(start, end)
      return msg('结果位置已有内容或包含合并单元格，请预留一个空格。')
    }
    ed.enterValue('=' + fn + '(' + range + ')')
    ed.focus()
  }
  b.jump = (_, i) => go(lines()[i])
  const next = () => {
    const term = query.current?.value.trim().toLowerCase()
    if (!term) return
    const a = lines()
    const skip = last.current.term === term ? last.current.pos : -1
    const hit = (x: OfficeLine) => x.text.toLowerCase().includes(term)
    let pos = a.findIndex((x, i) => i > skip && hit(x))
    if (pos < 0) pos = a.findIndex(hit)
    if (pos < 0) return msg('未找到匹配的单元格')
    last.current = { term, pos }
    go(a[pos])
    query.current?.focus()
  }
  b.action = (cmd) => {
    const ed = ref.current?.getEditor()
    if (cmd === 'find') {
      setFind(true)
      requestAnimationFrame(() => query.current?.select())
    }
    if (cmd === 'undo') ed?.undo()
    if (cmd === 'redo') ed?.redo()
  }
  return (
    <div
      className="officePane workbookPane"
      onKeyDownCapture={(e) => {
        if (e.altKey && e.code === 'Equal' && mode !== '阅读') {
          e.preventDefault()
          e.stopPropagation()
          run(() => aggregate('SUM'))
        }
      }}
    >
      {showFind && (
        <div className="tools bookFind">
          <Search />
          <input
            ref={query}
            autoFocus
            placeholder="查找工作簿"
            onKeyDown={(e) => {
              if (e.key === 'Escape') {
                setFind(false)
                ref.current?.focus()
              }
              if (e.key === 'Enter') run(next)
            }}
          />
          <Btn title="查找下一处" onClick={() => run(next)}>
            <ChevronRight />
            下一处
          </Btn>
          <Btn
            title="关闭查找"
            onClick={() => {
              setFind(false)
              ref.current?.focus()
            }}
          >
            <X />
          </Btn>
        </div>
      )}
      <XlsxEditor
        ref={ref}
        style={{ height: '100%' }}
        document={b.bytes}
        fonts={sheetFonts}
        mode={mode === '阅读' ? 'view' : 'edit'}
        locale={p.lang === 'zh-CN' ? sheetChinese : undefined}
        numberLocale={p.lang === 'zh-CN' ? chineseNumbers : undefined}
        colorMode={p.theme === 'dark' ? 'dark' : 'light'}
        onChange={change}
        onReady={(ed) => change(ed.snapshot())}
        onSave={() => act('save', b)}
        menu={{
          onOpen: () => act('open'),
          children: (
            <div className="sheetShortcuts">
              <Btn
                title="自动求和"
                disabled={mode === '阅读'}
                onClick={() => run(() => aggregate('SUM'))}
              >
                <Sigma size={15} />
                自动求和
              </Btn>
              <Btn
                title="计算平均值"
                disabled={mode === '阅读'}
                onClick={() => run(() => aggregate('AVERAGE'))}
              >
                平均值
              </Btn>
              <Btn title="查找工作簿" onClick={() => b.action?.('find')}>
                <Search size={15} />
              </Btn>
            </div>
          ),
        }}
      />
    </div>
  )
}

function SlideActions() {
  const ed = usePptxEditor(),
    show = useSlideshow()
  const blocked = !ed || ed.snapshot().mode === 'view'
  return (
    <div className="tools deckTools">
      <Btn title="新建幻灯片" disabled={blocked} onClick={() => ed?.exec({ type: 'addSlide' })}>
        <Plus />
        新建幻灯片
      </Btn>
      <Btn
        title="复制当前幻灯片"
        disabled={blocked}
        onClick={() => ed?.exec({ type: 'duplicateSlide', index: ed.snapshot().currentSlide })}
      >
        <Copy />
        复制
      </Btn>
      <Btn
        title="删除当前幻灯片"
        disabled={blocked}
        onClick={() => ed?.exec({ type: 'deleteSlide', index: ed.snapshot().currentSlide })}
      >
        <Trash2 />
      </Btn>
      <i />
      <Btn
        title="插入文本框"
        disabled={blocked}
        onClick={() => {
          ed?.exec({ type: 'insertTextBox' })
          ed?.focus()
        }}
      >
        <TextCursorInput />
        文本框
      </Btn>
      <Btn title="在演示文稿中查找" onClick={() => ed && requestFindBar(ed)}>
        <Search />
      </Btn>
      <div className="spacer" />
      <Btn title="从当前页放映" onClick={() => show.start('current')}>
        <Play />
        从当前页放映
      </Btn>
      <Btn title="从头放映" className="saveBtn" onClick={() => show.start('start')}>
        <Presentation />
        放映
      </Btn>
    </div>
  )
}

export function PresentationPane({ b, p, dirty, mode, tick }: UI) {
  const ref = useRef<PptxEditorRef>(null),
    revision = useRef<number | null>(null)
  b.serialize = async () => {
    const bytes = ref.current?.save()
    if (!bytes) throw Error('幻灯片未加载完成或文件已损坏，未写入文件')
    return bytes
  }
  b.action = (cmd) => {
    const ed = ref.current?.getEditor()
    if (!ed) return
    if (cmd === 'find') requestFindBar(ed)
    if (cmd === 'undo' || cmd === 'redo') ed.exec({ type: cmd })
  }
  b.jump = (text, i) => {
    const ed = ref.current?.getEditor()
    ed?.goToSlide(i)
    ed?.focus()
  }
  return (
    <div className="officePane deckPane">
      <PptxEditor
        ref={ref}
        document={b.bytes}
        mode={mode === '阅读' ? 'view' : 'edit'}
        menu
        fonts={deckFonts}
        locale={p.lang === 'zh-CN' ? pptChinese : undefined}
        colorMode={p.theme === 'dark' ? 'dark' : 'light'}
        onChange={(ed) => {
          const s = ed.snapshot()
          if (s.status !== 'ready') return
          const stats = '幻灯片 ' + (s.slides.length ? s.currentSlide + 1 : 0) + ' / ' + s.slides.length
          const zoom = Math.round(s.zoom * 100)
          const moved = b.zoom !== zoom || stats !== b.stats
          b.zoom = zoom
          b.stats = stats
          const changed = revision.current !== null && revision.current !== s.revision
          revision.current = s.revision
          if (changed) dirty()
          else if (moved) tick()
        }}
      >
        <SlideActions />
      </PptxEditor>
    </div>
  )
}
