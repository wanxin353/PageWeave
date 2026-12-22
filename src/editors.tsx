import React, { useEffect, useState, useRef } from 'react'
import { DocxEditor, type DocxEditorRef } from '@docx-editor.dev/react'
import zhCN from '@docx-editor.dev/i18n/zh-CN'
import '@docx-editor.dev/core/styles/editor.css'
import { Btn } from './ui'
import { printDoc } from './print'
import { wordFontPicker } from './WordFontPicker'
import { api, docInfo, imageURL, ext, stem, type UI } from './core'
import { analyze, modify, renderPage, type Box } from './pdf'
import {
  Search,
  Replace,
  ChevronLeft,
  ChevronRight,
  Undo2,
  Redo2,
  Plus,
  Minus,
  FilePlus,
  Trash2,
  Files,
  Image,
  PenLine,
  Highlighter,
  MousePointer2,
  TextCursorInput,
  MessageSquareText,
  Signature,
  FileDown,
  Check,
  Network,
  Link2,
  ArrowUpRight,
  Type,
  FileSearch,
  Clipboard,
} from 'lucide-react'

// Chromium's native undo stack is shared by inputs across the window. Store
// only changed ranges in the mounted text tab so focus changes cannot redirect undo.
type TextEdit = { at: number; removed: string; inserted: string }
export function TextPane({ b, p, dirty, mode }: UI) {
  const ref = useRef<HTMLTextAreaElement>(null),
    search = useRef<HTMLInputElement>(null)
  const edits = useRef({
    undo: [] as TextEdit[],
    redo: [] as TextEdit[],
    typedAt: 0,
    composition: null as string | null,
  })
  const [q, setQ] = useState(''),
    [val, setVal] = useState(''),
    [wrap, setWrap] = useState(true),
    [pos, setPos] = useState('1 : 1')
  const area = () => ref.current!
  function record(previous: string, next: string, typing: boolean) {
    if (previous === next) return
    let at = 0,
      end = previous.length,
      until = next.length
    while (at < end && at < until && previous[at] === next[at]) at++
    while (end > at && until > at && previous[end - 1] === next[until - 1]) {
      end--
      until--
    }
    const change = { at, removed: previous.slice(at, end), inserted: next.slice(at, until) }
    const h = edits.current,
      last = h.undo.at(-1)
    const time = Date.now()
    if (
      typing &&
      last &&
      time - h.typedAt < 900 &&
      !change.removed &&
      at === last.at + last.inserted.length
    ) {
      last.inserted += change.inserted
    } else {
      h.undo.push(change)
      if (h.undo.length > 100) h.undo.shift()
    }
    h.typedAt = typing ? time : 0
    h.redo.length = 0
  }
  function applyHistory(reverse: boolean) {
    const h = edits.current
    if (h.composition !== null || mode === '阅读') return
    const change = (reverse ? h.undo : h.redo).pop()
    if (!change) return
    const { at, removed, inserted } = change
    const el = area()
    el.setRangeText(reverse ? removed : inserted, at, at + (reverse ? inserted : removed).length, 'end')
    const destination = reverse ? h.redo : h.undo
    destination.push(change)
    h.typedAt = 0
    b.text = el.value
    dirty()
  }
  function find(text = q, offset = area().selectionEnd) {
    if (!text) return
    const el = area(),
      i = el.value.indexOf(text, offset),
      idx = i < 0 ? el.value.indexOf(text) : i
    if (idx < 0) return
    el.focus()
    el.setSelectionRange(idx, idx + text.length)
    el.scrollTop = Math.max(
      0,
      (el.value.slice(0, idx).split('\n').length - 4) * parseFloat(getComputedStyle(el).lineHeight),
    )
  }
  function cmd(s: string, arg?: string) {
    area().focus()
    if (s === 'undo' || s === 'redo') return applyHistory(s === 'undo')
    document.execCommand(s, false, arg)
  }
  b.action = (s) => {
    if (s === 'find') search.current?.focus()
    else cmd(s)
  }
  b.jump = (t, i) => find(t, area().value.split('\n').slice(0, i).join('\n').length)
  b.words = b.text!.length
  return (
    <>
      <div className="tools">
        <Btn title="撤销" onClick={() => cmd('undo')}>
          <Undo2 />
        </Btn>
        <Btn title="重做" onClick={() => cmd('redo')}>
          <Redo2 />
        </Btn>
        <i />
        <Search size={16} />
        <input
          ref={search}
          value={q}
          onChange={(e) => setQ(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') find()
          }}
          placeholder="查找"
        />
        <Btn title="下一处" onClick={() => find()}>
          <ChevronRight />
        </Btn>
        <input placeholder="替换为" value={val} onChange={(e) => setVal(e.target.value)} />
        <Btn
          title="替换"
          disabled={!q}
          onClick={() => {
            const el = area()
            if (el.value.slice(el.selectionStart, el.selectionEnd) !== q) find()
            if (el.value.slice(el.selectionStart, el.selectionEnd) === q) cmd('insertText', val)
          }}
        >
          替换
        </Btn>
        <Btn
          title="全部替换"
          disabled={!q}
          onClick={() => {
            const el = area(),
              v = el.value.split(q).join(val)
            el.select()
            cmd('insertText', v)
          }}
        >
          全部替换
        </Btn>
        <div className="spacer" />
        <Btn title="自动换行" active={wrap} onClick={() => setWrap(!wrap)}>
          自动换行
        </Btn>
        <small>{pos}</small>
      </div>
      <textarea
        aria-label="纯文本编辑区"
        className="plain"
        ref={ref}
        autoFocus
        spellCheck={false}
        readOnly={mode === '阅读'}
        wrap={wrap ? 'soft' : 'off'}
        style={{ fontFamily: p.face, fontSize: (p.size * b.zoom) / 100 + 'pt', lineHeight: p.line }}
        defaultValue={b.text}
        onCompositionStart={(e) => {
          edits.current.composition = e.currentTarget.value
        }}
        onCompositionEnd={(e) => {
          const previous = edits.current.composition
          edits.current.composition = null
          if (previous !== null) record(previous, e.currentTarget.value, false)
        }}
        onBlur={() => {
          edits.current.typedAt = 0
        }}
        onSelect={(e) => {
          let a = e.currentTarget
          const lines = a.value.slice(0, a.selectionStart).split('\n')
          setPos(lines.length + ' : ' + (lines.at(-1)!.length + 1))
        }}
        onInput={(e) => {
          if (edits.current.composition === null)
            record(
              b.text!.replace(/\r\n?/g, '\n'),
              e.currentTarget.value,
              (e.nativeEvent as InputEvent).inputType === 'insertText',
            )
          b.text = e.currentTarget.value
          dirty()
        }}
      />
    </>
  )
}
const noFonts = [] as const
export function WordPane({ b, p, dirty, tick, msg, act, mode, run }: UI) {
  const ref = useRef<DocxEditorRef>(null),
    root = useRef<HTMLDivElement>(null)
  const selected = () => ref.current?.getEditor()?.query({ type: 'selectedText' }) || ''
  const stats = (ed: any) => {
    if (ed) {
      b.stats = '第 ' + ed.getCurrentPage() + ' / ' + ed.getTotalPages() + ' 页'
      tick()
    }
  }
  b.serialize = async () => {
    const arr = await ref.current?.save()
    if (!arr) throw Error('文档还未准备好，请稍后再保存')
    return new Uint8Array(arr)
  }
  b.jump = (s, idx) => {
    const ed = ref.current?.getEditor()
    if (!ed || !s) return
    const lines = ed.query({ type: 'paragraphs' })
    const matches = (v: string) => v.toLowerCase().includes(s.toLowerCase())
    const n = lines[idx] && matches(lines[idx].text) ? idx : lines.findIndex((t) => matches(t.text))
    const paraId = lines[n]?.paraId
    if (paraId && ed.scrollToAnchor({ paraId })) {
      ed.highlightAnchor({ paraId }, { timeoutMs: 2500 })
      return
    }
    const find = () =>
      Array.from(root.current?.querySelectorAll<HTMLElement>('.docx-paragraph-fragment') || []).find(
        (el) => matches(el.textContent || ''),
      )
    const highlight = () => {
      const el = find()
      if (!el) return false
      el.scrollIntoView({ block: 'center' })
      el.animate([{ backgroundColor: '#f6d13d99' }, { backgroundColor: 'transparent' }], {
        duration: 2600,
      })
      return true
    }
    if (highlight()) return
    if (n >= 0 && ed.scrollToBlock('/word/document.xml#0.0.' + n)) {
      setTimeout(highlight, 200)
      return
    }
    msg('未找到对应段落，请在文档内查找')
  }
  b.action = (cmd) => {
    const ed = ref.current?.getEditor()
    if (!ed) return
    if (cmd === 'cite') {
      const quote = selected().trim()
      if (!quote) {
        msg('先在 Word 中选中要引用的文字')
        return
      }
      act('cite', b, { file: b.path, index: 0, quote })
    } else if (cmd === 'print')
      run(async () => {
        const bytes = await printDoc(root.current!, ref.current?.getEditor())
        await act('output', b, { name: stem(b.name) + '.pdf', bytes })
      })
    else if (cmd === 'find') {
      root.current?.querySelector<HTMLButtonElement>('[title*="查找"],[aria-label*="查找"]')?.click()
    } else ed.exec({ type: cmd } as any)
  }
  return (
    <div
      className="word"
      ref={root}
      onDoubleClickCapture={(e) => {
        if (b.embed && (e.target as Element).closest('img,[data-drawing-id], [data-image-id]'))
          act('embed', b)
      }}
      onDragStart={(e) => {
        let quote = selected().trim()
        if (quote)
          e.dataTransfer.setData('application/x-pageweave', JSON.stringify({ id: b.id, quote }))
      }}
    >
      <div className="tools wordTools">
        <Btn
          title="将选中文字引用到导图"
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => b.action?.('cite')}
        >
          <Link2 />
          引用到导图
        </Btn>
        <Btn title={b.embed ? '编辑内嵌导图' : '插入导图'} onClick={() => act('embed', b)}>
          <Network />
          {b.embed ? '编辑内嵌导图' : '插入导图'}
        </Btn>
        <div className="spacer" />
        <Btn title="导出 PDF" onClick={() => b.action?.('print')}>
          <FileDown />
          导出 PDF
        </Btn>
      </div>
      <div
        className="wordInner"
        onKeyUp={() => {
          stats(ref.current?.getEditor())
        }}
        onMouseUp={() => stats(ref.current?.getEditor())}
      >
        <DocxEditor
          ref={ref}
          {...{ toolbarChildren: wordFontPicker(p.lang) }}
          document={b.bytes}
          fonts={noFonts}
          locale={p.lang}
          i18n={p.lang === 'zh-CN' ? (zhCN as any) : undefined}
          title={b.name}
          mode={mode === '阅读' ? 'view' : 'edit'}
          menu={true}
          navigation={false}
          rulers={false}
          fontNotice={false}
          colorMode={p.theme as any}
          onOpen={() => act('open')}
          onSave={() => act('save', b)}
          onReady={stats}
          onChange={(change) => {
            if (!change.source) {
              dirty()
              clearTimeout((b as any).countJob)
              ;(b as any).countJob = setTimeout(
                () =>
                  run(async () => {
                    if (!ref.current) return
                    b.words = docInfo(await b.serialize!()).lines.join('').length
                    tick()
                  }),
                1400,
              )
            }
          }}
        />
      </div>
    </div>
  )
}
type Page = Awaited<ReturnType<typeof analyze>>[number]
function Sheet({
  bytes,
  page,
  idx,
  zoom,
  tool,
  onApply,
  onEdit,
  onFocus,
  onSelect,
  q,
  run,
  bookId,
}: any) {
  const canvas = useRef<HTMLCanvasElement>(null),
    layer = useRef<HTMLCanvasElement>(null),
    points = useRef<any[]>([])
  const scale = zoom / 75
  useEffect(() => {
    const c = canvas.current!
    const ob = new IntersectionObserver(
      (entries) => {
        if (entries.some((e) => e.isIntersecting)) {
          ob.disconnect()
          run(() => renderPage(bytes, idx, c, Math.max(1.8, scale * 1.4)))
        }
      },
      { rootMargin: '500px' },
    )
    ob.observe(c)
    return () => ob.disconnect()
  }, [bytes, idx, zoom])
  const point = (e) => {
    const r = canvas.current!.getBoundingClientRect()
    return { x: (e.clientX - r.left) / scale, y: page.h - (e.clientY - r.top) / scale }
  }
  const pen = tool === 'ink' || tool === 'signature' || tool === 'highlight'
  const pick = tool === 'edit' || tool === 'swap'
  return (
    <div
      className={'sheet ' + (tool === 'select' ? 'selectable' : pick ? 'picking' : 'placing')}
      data-index={idx}
      style={{ width: page.w * scale, height: page.h * scale }}
      onPointerDown={(e) => {
        onFocus(idx)
        if (pen) {
          e.currentTarget.setPointerCapture(e.pointerId)
          points.current = [point(e)]
        }
      }}
      onPointerMove={(e) => {
        if (!pen || !points.current.length) return
        const a = points.current[0],
          b = point(e),
          prev = points.current.at(-1),
          c = layer.current!,
          ctx = c.getContext('2d')!
        if (tool === 'highlight') {
          ctx.clearRect(0, 0, c.width, c.height)
          ctx.fillStyle = '#f8d40d70'
          ctx.fillRect(a.x, page.h - a.y, b.x - a.x, a.y - b.y)
        } else {
          ctx.beginPath()
          ctx.lineWidth = 1.8
          ctx.strokeStyle = '#144972'
          ctx.moveTo(prev.x, page.h - prev.y)
          ctx.lineTo(b.x, page.h - b.y)
          ctx.stroke()
        }
        points.current.push(b)
      }}
      onPointerUp={(e) => {
        if (pen && points.current.length) {
          const a = points.current[0],
            b = point(e),
            c = layer.current!
          c.getContext('2d')!.clearRect(0, 0, c.width, c.height)
          if (points.current.length > 1)
            onApply(
              idx,
              tool === 'highlight'
                ? {
                    kind: tool,
                    x: Math.min(a.x, b.x),
                    y: Math.min(a.y, b.y),
                    w: Math.abs(a.x - b.x),
                    h: Math.abs(a.y - b.y),
                  }
                : { kind: 'ink', points: points.current },
            )
          points.current = []
        } else if (tool === 'select')
          setTimeout(() => {
            const s = getSelection()?.toString().trim()
            if (s) onSelect(s, idx)
          }, 15)
        else if (!pick) onEdit(idx, point(e))
      }}
      onDragStart={(e) => {
        const quote = getSelection()?.toString().trim()
        if (quote)
          e.dataTransfer.setData(
            'application/x-pageweave',
            JSON.stringify({ id: bookId, quote, page: idx }),
          )
      }}
    >
      <canvas ref={canvas} />
      <canvas ref={layer} width={Math.round(page.w)} height={Math.round(page.h)} />
      {!page.rot &&
        page.objects.map((o: Box) => {
          if (o.type !== 1 && tool !== 'swap') return null
          if (pick && o.type !== (tool === 'swap' ? 3 : 1)) return null
          const h = Math.max(o.h, o.size * 0.92),
            style = {
              left: o.x * scale,
              top: (page.h - o.y - h) * scale,
              width: Math.max(3, o.w) * scale,
              height: h * scale,
              fontSize: h * scale,
              letterSpacing: 0,
            }
          return (
            <span
              key={o.index}
              title={pick ? o.text || '替换图片' : undefined}
              className={q && o.text.includes(q) ? 'found' : ''}
              style={style}
              onClick={(e) => {
                if (pick) {
                  e.stopPropagation()
                  onEdit(idx, { x: o.x, y: o.y }, o)
                }
              }}
            >
              {o.text}
            </span>
          )
        })}
    </div>
  )
}
const pdfTools = [
  ['select', '选择文字', MousePointer2],
  ['edit', '修改原文', TextCursorInput],
  ['text', '添加文字', Type],
  ['highlight', '高亮', Highlighter],
  ['note', '批注', MessageSquareText],
  ['ink', '手写', PenLine],
  ['signature', '签名', Signature],
  ['image', '插入图片', Image],
  ['swap', '替换图片', Replace],
] as const
export function PdfPane({ b, p, dirty, tick, msg, act, ask, run, mode }: UI) {
  const [pages, setPages] = useState<Page[]>([]),
    [page, setPage] = useState(0),
    [tool, setTool] = useState('select'),
    [q, setQ] = useState(''),
    [layout, setLayout] = useState(p.layout),
    [error, setError] = useState('')
  const view = useRef<HTMLDivElement>(null),
    undo = useRef<Uint8Array[]>([]),
    redo = useRef<Uint8Array[]>([]),
    busy = useRef(false),
    search = useRef<HTMLInputElement>(null)
  useEffect(() => {
    let ok = true
    analyze(b.bytes)
      .then((ps) => {
        if (ok) {
          setPages(ps)
          setPage((i) => Math.max(0, Math.min(i, ps.length - 1)))
        }
      })
      .catch((e) => setError(e.message))
    return () => {
      ok = false
    }
  }, [b.bytes])
  b.stats = pages.length ? '第 ' + (page + 1) + ' / ' + pages.length + ' 页' : ''
  const go = (i) => {
    const to = Math.min(Math.max(i, 0), pages.length - 1)
    setPage(to)
    setTimeout(
      () =>
        view.current?.querySelector('[data-index="' + to + '"]')?.scrollIntoView({ block: 'start' }),
      30,
    )
  }
  const apply = (i, op) =>
    run(async () => {
      if (busy.current) return msg('正在写入页面，请稍候')
      if (pages[i]?.rot && !['add', 'delete', 'merge'].includes(op.kind))
        return msg('旋转页暂不支持可靠编辑，请另存副本')
      busy.current = true
      try {
        const old = b.bytes,
          result = await modify(old, i, op)
        undo.current = [...undo.current.slice(-7), old]
        redo.current = []
        b.bytes = result
        if (op.kind === 'add') setPage(i + 1)
        if (op.kind === 'delete') setPage(Math.max(0, i - 1))
        if (op.kind === 'merge') setPage(pages.length)
        dirty()
      } finally {
        busy.current = false
      }
    })
  function edit(i, pos, o?: Box) {
    run(async () => {
      if (tool === 'edit' && (!o?.text || o.text.includes('\ufffd')))
        return msg('无法可靠识别此文字对象')
      if (tool === 'image' || tool === 'swap') {
        const [file] = await api('pick', { ext: ['png', 'jpg', 'jpeg'] })
        if (!file) return
        const { bytes } = await api('read', file)
        let x = pos.x,
          y = pos.y
        if (o) {
          const dest = await ask(
            '图片左上角坐标 X, Y（PDF 点，从左下起）',
            Math.round(o.x) + ',' + Math.round(o.y + o.h),
          )
          if (!dest) return
          ;[x, y] = dest.split(/[,，]/).map(Number)
          if (!Number.isFinite(x + y)) return
        }
        apply(i, { kind: 'image', obj: o, x, y, width: o?.w, bytes, png: ext(file) === 'png' })
        return
      }
      const text = await ask(
        o ? '替换文字对象 · 将使用内置中文字体' : tool === 'note' ? '输入页面批注' : '输入文字',
        o?.text || '',
      )
      if (text === null || (!o && !text)) return
      apply(i, {
        kind: tool,
        obj: o,
        x: pos.x,
        y: pos.y + (o ? o.size * 0.08 : 0),
        text,
        size: o?.size || 15,
      })
    })
  }
  function step(a, c) {
    if (a.length && !busy.current) {
      c.push(b.bytes)
      b.bytes = a.pop()
      dirty()
    }
  }
  const searchNext = () => {
    const i = pages.findIndex((x, i) => i > page && x.text.includes(q)),
      j = i < 0 ? pages.findIndex((x) => x.text.includes(q)) : i
    if (j < 0) msg('未找到文字')
    else go(j)
  }
  b.jump = pages.length
    ? (s, i) => {
        setQ(s)
        go(i)
      }
    : undefined
  b.action = (cmd) => {
    if (cmd === 'undo') step(undo.current, redo.current)
    if (cmd === 'redo') step(redo.current, undo.current)
    if (cmd === 'find') search.current?.focus()
    if (cmd === 'cite') b.selection ? act('cite', b, b.selection) : msg('先在 PDF 中选择一段文字')
  }
  if (error) return <div className="empty">{error}</div>
  return (
    <>
      <div className="tools pdfnav">
        <Btn title="上一页" disabled={page <= 0} onClick={() => go(page - 1)}>
          <ChevronLeft />
        </Btn>
        <span>
          {page + 1} / {pages.length}
        </span>
        <Btn title="下一页" disabled={page + 1 >= pages.length} onClick={() => go(page + 1)}>
          <ChevronRight />
        </Btn>
        <select value={layout} onChange={(e) => setLayout(e.target.value)}>
          <option value="single">单页</option>
          <option value="flow">连续</option>
          <option value="pair">双页</option>
        </select>
        <Btn
          title="缩小"
          onClick={() => {
            b.zoom = Math.max(30, b.zoom - 10)
            tick()
          }}
        >
          <Minus />
        </Btn>
        <span>{b.zoom}%</span>
        <Btn
          title="放大"
          onClick={() => {
            b.zoom = Math.min(250, b.zoom + 10)
            tick()
          }}
        >
          <Plus />
        </Btn>
        <i />
        <input
          placeholder="搜索 PDF"
          ref={search}
          value={q}
          onChange={(e) => setQ(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') searchNext()
          }}
        />
        <Btn title="查找" onClick={searchNext}>
          <Search />
        </Btn>
        <div className="spacer" />
        <Btn title="将选中文字引用到导图" onClick={() => b.action?.('cite')}>
          <Link2 />
          引用
        </Btn>
      </div>
      <div className="tools">
        {pdfTools.map(([id, title, I]) => (
          <Btn
            key={id}
            title={title}
            active={tool === id}
            onClick={() => {
              setTool(id)
              if (
                (id === 'edit' || id === 'swap') &&
                !pages[page]?.objects.some((o) => o.type === (id === 'edit' ? 1 : 3))
              )
                msg('此页没有可直接修改的' + (id === 'edit' ? '文字，扫描页不支持原文编辑' : '图片'))
              else if (id !== 'select')
                msg(
                  id === 'edit' || id === 'swap'
                    ? '点击页面上需要修改的对象'
                    : id === 'ink' || id === 'highlight' || id === 'signature'
                      ? '按住鼠标在页面上绘制'
                      : '点击页面选择插入位置',
                )
            }}
          >
            <I />
            {['edit', 'text', 'highlight'].includes(id) && title}
          </Btn>
        ))}
        <i />
        <Btn title="插入空白页" onClick={() => apply(page, { kind: 'add' })}>
          <FilePlus />
        </Btn>
        <Btn
          title="删除本页"
          onClick={() =>
            run(async () => {
              if (await ask('删除当前页？', undefined, ['删除'])) apply(page, { kind: 'delete' })
            })
          }
        >
          <Trash2 />
        </Btn>
        <Btn
          title="合并 PDF"
          onClick={() =>
            run(async () => {
              const [f] = await api('pick', { ext: ['pdf'] })
              if (f) apply(page, { kind: 'merge', bytes: (await api('read', f)).bytes })
            })
          }
        >
          <Files />
          合并
        </Btn>
        <Btn title="撤销" onClick={() => b.action?.('undo')}>
          <Undo2 />
        </Btn>
        <Btn title="重做" onClick={() => b.action?.('redo')}>
          <Redo2 />
        </Btn>
      </div>
      <div
        className={'pdfview scroll ' + layout}
        style={{ background: mode === '阅读' ? '#d9e7d9' : p.bg }}
        ref={view}
        onScroll={(e) => {
          if (layout === 'flow') {
            const el = e.currentTarget
            const n = Array.from(el.children).findIndex(
              (x: any) => x.offsetTop + x.offsetHeight > el.scrollTop + 50,
            )
            if (n >= 0) setPage(n)
          }
        }}
      >
        {pages.map((v, i) =>
          layout === 'flow' ||
          (layout === 'pair' ? Math.floor(page / 2) === Math.floor(i / 2) : page === i) ? (
            <Sheet
              key={i}
              idx={i}
              page={v}
              zoom={layout === 'pair' ? b.zoom * 0.55 : b.zoom}
              bytes={b.bytes}
              tool={mode === '阅读' ? 'select' : tool}
              onApply={apply}
              onEdit={edit}
              onFocus={setPage}
              onSelect={(quote, j) => {
                b.selection = { file: b.path, index: j, quote, page: j }
              }}
              q={q}
              run={run}
              bookId={b.id}
            />
          ) : null,
        )}
      </div>
    </>
  )
}
