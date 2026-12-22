import React, { useEffect, useReducer, useRef, useState } from 'react'
import { createRoot } from 'react-dom/client'
import {
  X,
  Square,
  Minus,
  Search,
  Columns2,
  Star,
  Save,
  ChevronDown,
  Files,
  Check,
  HardDrive,
  FolderOpen,
  History,
  Link2,
  Plus,
  ArrowLeft,
  Info,
  Eye,
  Layout,
  Maximize2,
  CloudOff,
  LayoutDashboard,
  CheckCheck,
  PanelRightOpen,
} from 'lucide-react'
import {
  api,
  ext,
  decode,
  editableKinds,
  types,
  imageURL,
  embedMap,
  encode,
  uid,
  nameOf,
  type Book,
  type Kind,
} from './core'
import { Btn, Home, Sidebar, FoldButton, Dialog, SymbolIcon } from './ui'
import { chord, isHistoryKey, menuKeys, shortcutAction } from './shortcuts'
import { MapPane, drawMap } from './map'
import { WordPane, TextPane, PdfPane } from './editors'
import { WorkbookPane, PresentationPane } from './office'
import { Workspace } from './workspace'
import './app.css'
const w = new Workspace()
const menus = {
  文件: [
    ['docx', '新建 Word 文档'],
    ['xlsx', '新建 Excel 表格'],
    ['pptx', '新建 PowerPoint 演示文稿'],
    ['pdf', '新建 PDF 文档'],
    ['txt', '新建纯文本'],
    ['pwmap', '新建思维导图'],
    ['open', '打开文件'],
    ['folder', '打开工作空间'],
    ['save', '保存'],
    ['as', '另存为'],
    ['history', '历史版本'],
    ['close', '关闭当前文件'],
  ],
  编辑: [
    ['undo', '撤销'],
    ['redo', '恢复（重做）'],
    ['findHere', '文档内查找'],
    ['find', '全局搜索'],
    ['设置', '设置'],
  ],
  插入: [
    ['embed', '插入或编辑内嵌导图'],
    ['cite', '引用选中文字'],
    ['node', '新建导图节点'],
  ],
  视图: [
    ['标准', '标准模式'],
    ['专注', '专注模式'],
    ['阅读', '阅读模式'],
    ['画布', '画布模式'],
    ['split', '切换分屏'],
    ['toggle', '收起侧边栏'],
    ['toggleTop', '收起顶部工具栏'],
    ['theme', '切换主题'],
  ],
}
const search = React.createRef<HTMLInputElement>()
let embedded: { parent: Book; child: Book } | undefined
async function perform(a: string, b = w.active, d?: any) {
  w.menu = ''
  if (editableKinds.includes(a as Kind)) return w.create(a as Kind)
  if (a === 'open') return w.pick()
  if (a === '设置' || a === '恢复草稿') w.dialog = a
  if (a === 'home') w.select()
  if (['files', 'find', 'maps', 'stars'].includes(a)) {
    w.side = a
    w.mode = '标准'
    w.setSidebar(false)
    if (a === 'find') {
      if (w.p.topHidden) w.settings({ topHidden: false })
      requestAnimationFrame(() => search.current?.focus())
    }
  }
  if (a === 'folder') return w.folder()
  if (a === 'theme') w.settings({ theme: w.p.theme === 'dark' ? 'light' : 'dark' })
  if (a === 'toggle') w.setSidebar(!w.sideHidden)
  if (a === 'toggleTop') w.settings({ topHidden: !w.p.topHidden })
  if (a === 'quit') return w.quit()
  if (a === 'output') return w.output(d.name, d.bytes)
  if (a === 'reorder') {
    let i = w.tabs.indexOf(b!),
      j = w.tabs.indexOf(d)
    if (i >= 0 && j >= 0) w.tabs.splice(j, 0, ...w.tabs.splice(i, 1))
  }
  if (a === 'split') {
    if (w.other) w.other = ''
    else if (b && w.tabs.length > 1) w.other = w.tabs.find((t) => t.id !== b.id)!.id
    else w.msg('先打开两个文件，再选择分屏')
  }
  if (['标准', '专注', '阅读', '画布'].includes(a)) {
    if (a === '画布' && b?.kind !== 'pwmap') {
      const m = w.tabs.find((t) => t.graph)
      if (m) w.select(m)
      else await w.create('pwmap')
    }
    w.mode = a
    w.other = ''
    w.modeSidebar = false
  }
  if (b) {
    if (a === 'save' || a === 'as') return w.save(b, a === 'as')
    if (a === 'close') return w.close(b)
    if (a === 'history') {
      if (!b.path) return w.msg('保存文件后可查看历史版本')
      w.history = await api('history', b.path)
      if (!w.history.length) return w.msg('此文件还没有早期版本')
      w.dialog = '历史版本'
    }
    if (a === 'back') {
      if (!w.refs.some((x) => x.file === b.path))
        return w.msg('保存引用此文档的思维导图后可查看关联节点')
      w.dialog = '关联节点'
    }
    if (a === 'findHere') {
      if (w.p.topHidden) w.settings({ topHidden: false })
      requestAnimationFrame(() => b.action?.('find'))
    }
    if (['undo', 'redo', 'node'].includes(a)) b.action?.(a)
    if (a === 'source') return w.source(b, d)
    if (a === 'cite') return d ? w.cite(b, d) : b.action?.('cite')
    if (a === 'dropQuote') {
      const from = w.tabs.find((t) => t.id === d.id)
      if (from) return w.cite(from, { ...d, index: d.page || 0 })
    }
    if (a === 'embed') {
      if (b.kind !== 'docx') return w.msg('请在 Word 文档中插入导图')
      if (embedded && w.tabs.includes(embedded.child)) {
        w.select(embedded.child)
        return
      }
      let g = b.embed
      if (!g) {
        const map = w.tabs.find((t) => t.graph)
        const opt = await w.ask('选择插入文档的思维导图', undefined, [
          ...(map ? ['使用 ' + map.name] : []),
          '新建导图',
          '打开导图文件',
        ])
        if (!opt) return
        if (opt === '打开导图文件') {
          const [file] = await api('pick', { ext: ['pwmap'] })
          if (!file) return
          g = JSON.parse(decode((await api('read', file)).bytes))
        } else if (opt !== '新建导图') g = map?.graph
      }
      const child = await w.create('pwmap', undefined, g ? structuredClone(g) : undefined)
      child.name = '文档内导图.pwmap'
      embedded = { parent: b, child }
      child.saved = child.rev
    }
    if (a === 'applyMap' && embedded) {
      const { parent, child } = embedded
      if (!w.tabs.includes(parent)) return w.msg('原文档已关闭，可将导图另存为文件')
      const g = structuredClone(child.graph!),
        out = await drawMap(g)
      const data = embedMap(await w.bytes(parent), g, out.bytes, out.ratio)
      parent.embed = g
      parent.bytes = data
      parent.editKey++
      w.dirty(parent)
      child.saved = child.rev
      w.drafts = await api('discard', child.id)
      await w.close(child)
      embedded = undefined
      w.select(parent)
    }
  }
  w.tick()
}
function act(a: string, b?: Book, d?: any) {
  w.menu = ''
  w.tick()
  return perform(a, b, d).catch((e) => {
    console.error(e)
    w.msg(e.message)
  })
}
function keyDown(e: KeyboardEvent) {
  if (e.isComposing || e.keyCode === 229) return
  if (e.key === 'Escape') {
    if (w.prompt) w.answer(null)
    else if (w.dialog) w.dialog = ''
    else if (w.menu) w.menu = ''
    else if (w.mode !== '标准') act('标准')
    w.tick()
    return
  }
  if (w.prompt || w.dialog || e.defaultPrevented) return
  const key = chord(e)
  if (!key) return
  const a = shortcutAction(w.p, key)
  if (a === 'undo' || a === 'redo' || (!a && isHistoryKey(key))) {
    const b = w.active
    const target = e.target instanceof HTMLElement ? e.target : null
    // A find box, a formatting field, or a cell being typed into has its own
    // text history. Never redirect its undo to a document behind it.
    if (!b || !editableKinds.includes(b.kind) || target?.closest('[role="dialog"]')) return
    const field = target?.closest(
      'input,textarea,select,[contenteditable="true"],[contenteditable="plaintext-only"]',
    )
    if (field && !field.matches('.plain,.wordInner .docx-pages,.pptx-surface__input,.pptx-notes__text'))
      return
    if (b.editingCell || document.querySelector('.pptx-show')) return
    e.preventDefault()
    e.stopPropagation()
    if (a && w.mode !== '阅读') act(a, b)
    return
  }
  if (a && !(a === 'findHere' && ['docx', 'pptx'].includes(w.active?.kind || ''))) {
    e.preventDefault()
    e.stopPropagation()
    act(a)
  }
}
window.desk.on((command) => {
  if (command.file) w.run(() => w.open(command.file))
  else act(command)
})
window.addEventListener('keydown', keyDown, true)
window.addEventListener('unhandledrejection', (e) => w.msg(e.reason?.message || '操作未完成'))
class Boundary extends React.Component<any, { error: string }> {
  state = { error: '' }
  static getDerivedStateFromError(e) {
    return { error: String(e.message) }
  }
  render() {
    return this.state.error ? (
      <div className="empty">
        此文件无法显示，原件未更改。<small>{this.state.error}</small>
      </div>
    ) : (
      this.props.children
    )
  }
}
function Pane({ b }: { b: Book }) {
  const props = {
    b,
    p: w.p,
    dirty: () => w.dirty(b),
    tick: w.tick,
    msg: w.msg,
    ask: w.ask,
    act,
    mode: w.mode,
    run: w.run,
  }
  return b.kind === 'txt' ? (
    <TextPane {...props} />
  ) : b.kind === 'docx' ? (
    <WordPane {...props} />
  ) : b.kind === 'xlsx' ? (
    <WorkbookPane {...props} />
  ) : b.kind === 'pptx' ? (
    <PresentationPane {...props} />
  ) : b.kind === 'pdf' ? (
    <PdfPane {...props} />
  ) : b.kind === 'pwmap' ? (
    <MapPane {...props} />
  ) : (
    <div className="imageView">
      <img src={imageURL(b.bytes, b.kind)} alt={b.name} />
    </div>
  )
}
function App() {
  const [, tick] = useReducer((x) => x + 1, 0)
  w.tick = tick
  const b = w.active,
    p = w.p
  const [drag, setDrag] = useState(''),
    [ratio, setRatio] = useState(50)
  const box = useRef<HTMLDivElement>(null)
  useEffect(() => {
    w.run(() => w.boot())
  }, [])
  const keys = menuKeys(p)
  const full = !!b && w.mode !== '标准'
  const visible = w.tabs.filter((t) => t === b || t === w.split)
  return (
    <main
      className={'shell ' + p.theme + (p.motion ? '' : ' still') + (full ? ' focused' : '')}
      data-mode={w.mode}
      data-top-hidden={p.topHidden}
      style={{ '--a': p.accent, '--ui': p.font } as any}
      onMouseDown={(e) => {
        if (!(e.target as Element).closest('.menu') && w.menu) {
          w.menu = ''
          tick()
        }
      }}
      onDragOver={(e) => e.preventDefault()}
      onDrop={(e) => {
        e.preventDefault()
        setDrag('')
        const files = [...e.dataTransfer.files]
        w.run(async () => {
          for (const f of files) await w.open(await window.desk.drop(f))
        })
      }}
    >
      <header className="title">
        <div className="brand" onDoubleClick={() => api('window', 'max')}>
          <img src="icon.png" alt="" />
          <b>页间</b>
          <span>PageWeave</span>
        </div>
        {Object.entries(menus).map(([name, items]) => (
          <div className="menu" key={name}>
            <Btn
              active={w.menu === name}
              onClick={() => {
                w.menu = w.menu === name ? '' : name
                tick()
              }}
            >
              {name}
            </Btn>
            {w.menu === name && (
              <div className="dropdown">
                {items.map(([a, t]) => (
                  <button
                    key={a}
                    disabled={
                      (!b &&
                        [
                          'save',
                          'as',
                          'history',
                          'close',
                          'undo',
                          'redo',
                          'findHere',
                          'embed',
                          'cite',
                          'node',
                          '阅读',
                          '专注',
                        ].includes(a)) ||
                      (a === 'embed' && b?.kind !== 'docx') ||
                      ((a === 'undo' || a === 'redo') && (w.mode === '阅读' || !b?.action)) ||
                      (a === 'cite' && !['docx', 'pdf'].includes(b?.kind || '')) ||
                      (a === 'node' && !b?.graph)
                    }
                    onClick={() => act(a)}
                  >
                    {a === 'toggle' && w.sideHidden ? '展开侧边栏' : t}
                    <kbd>{keys[a]}</kbd>
                  </button>
                ))}
              </div>
            )}
          </div>
        ))}
        <div className="spacer" />
        <div className="topSearch">
          <Search size={15} />
          <input
            ref={search}
            aria-label="全局搜索"
            value={w.query}
            onFocus={() => {
              w.side = 'find'
              w.mode = '标准'
              w.setSidebar(false)
              tick()
            }}
            onChange={(e) => {
              // Set the controlled value synchronously to preserve native undo in this input.
              w.search(e.target.value).catch((error) => w.msg(error.message))
            }}
            placeholder="搜索文件和内容"
          />
          {w.query ? (
            <Btn title="清空" onClick={() => w.search('')}>
              <X size={14} />
            </Btn>
          ) : (
            <kbd>{p.searchKey}</kbd>
          )}
        </div>
        <div className="spacer" />
        <FoldButton axis="top" hidden={p.topHidden} onClick={() => act('toggleTop')} />
        <div className="wincontrols">
          {[
            ['min', Minus, '最小化'],
            ['max', Square, '最大化'],
            ['close', X, '关闭窗口'],
          ].map(([k, I, s]: any) => (
            <button title={s} key={k} onClick={() => api('window', k)}>
              <I size={k === 'max' ? 13 : 17} />
            </button>
          ))}
        </div>
      </header>
      <div className="middle" data-grid={visible[0]?.kind === 'xlsx'}>
        <Sidebar w={w} act={act} />
        <section className="centre">
          {w.tabs.length > 0 && (
            <div className="tabrow">
              {full && (
                <Btn title="返回标准模式" onClick={() => act('标准')}>
                  <ArrowLeft size={16} />
                  {w.mode}
                </Btn>
              )}
              <div className="tabs">
                {w.tabs.map((t) => (
                  <div
                    key={t.id}
                    draggable
                    className={'tab ' + (t === b ? 'current' : w.split === t ? 'second' : '')}
                    title={t.path || t.name}
                    onDragStart={(e) => {
                      setDrag(t.id)
                      e.dataTransfer.setData('tab', t.id)
                    }}
                    onDrop={() => {
                      const item = w.tabs.find((x) => x.id === drag)
                      if (item) act('reorder', item, t)
                    }}
                    onDragEnd={() => setDrag('')}
                  >
                    <button onClick={() => w.select(t)}>
                      <SymbolIcon kind={t.kind} />
                      <span>{t.name}</span>
                      {t.rev > t.saved && <em />}
                    </button>
                    <Btn title="关闭标签页" onClick={() => act('close', t)}>
                      <X size={13} />
                    </Btn>
                  </div>
                ))}
              </div>
              <Btn title="新建文档" onClick={() => act('docx')}>
                <Plus size={17} />
              </Btn>
              <div className="spacer" />
              {b && (
                <>
                  {b === embedded?.child && (
                    <Btn className="primary" onClick={() => act('applyMap', b)}>
                      <Check size={15} />
                      应用到文档
                    </Btn>
                  )}
                  {b.path && (
                    <Btn title="收藏" active={w.stars.includes(b.path)} onClick={() => w.star(b.path)}>
                      <Star size={16} />
                    </Btn>
                  )}
                  {['docx', 'pdf'].includes(b.kind) && (
                    <Btn title="关联节点" onClick={() => act('back')}>
                      <Link2 size={16} />
                    </Btn>
                  )}
                  <Btn title="历史版本" onClick={() => act('history')}>
                    <History size={16} />
                  </Btn>
                  <Btn title="分屏" active={!!w.other} onClick={() => act('split')}>
                    <Columns2 size={16} />
                  </Btn>
                  {editableKinds.includes(b.kind) && (
                    <Btn title="保存" className="saveBtn" onClick={() => act('save')}>
                      <Save size={16} />
                      保存
                    </Btn>
                  )}
                </>
              )}
            </div>
          )}
          {!b && <Home w={w} />}
          <div className="panes" ref={box} style={{ display: b ? 'flex' : 'none' }}>
            {w.tabs.map((t) => (
              <React.Fragment key={t.id}>
                <div
                  className={'pane ' + (t === b ? 'activePane' : '')}
                  style={{
                    display: visible.includes(t) ? 'flex' : 'none',
                    flex: visible[0] === t && w.split ? '0 0 ' + ratio + '%' : '1',
                  }}
                  onMouseDownCapture={() => {
                    if (b !== t) w.select(t)
                  }}
                  onDrop={(e) => {
                    const item = w.tabs.find((t) => t.id === drag)
                    if (item && item !== t) {
                      w.select(t)
                      w.select(item, true)
                      setDrag('')
                    }
                  }}
                >
                  <Boundary key={t.editKey}>
                    <Pane b={t} />
                  </Boundary>
                </div>
                {visible.length === 2 && visible[0] === t && (
                  <div
                    className="divider"
                    onPointerDown={(e) => e.currentTarget.setPointerCapture(e.pointerId)}
                    onPointerMove={(e) => {
                      if (e.currentTarget.hasPointerCapture(e.pointerId)) {
                        const r = box.current!.getBoundingClientRect()
                        setRatio(Math.max(26, Math.min(74, ((e.clientX - r.x) / r.width) * 100)))
                      }
                    }}
                  />
                )}
              </React.Fragment>
            ))}
          </div>
        </section>
      </div>
      <footer className="status">
        <HardDrive size={14} />
        {b
          ? b.conflict
            ? '磁盘文件已更改'
            : b.saving
              ? '正在保存…'
              : b.rev === b.saved
                ? b.path
                  ? '已保存'
                  : '未写入原件'
                : b.rev === b.draft
                  ? '恢复草稿已保存'
                  : '未保存的修改'
          : '本地工作空间'}
        {b?.path && (
          <button title={b.path} onClick={() => api('reveal', b.path)}>
            {b.path}
          </button>
        )}
        <div className="spacer" />
        {b?.words !== undefined && <span>{b.words} 字</span>}
        {b?.stats && <span>{b.stats}</span>}
        {b?.graph && (
          <span>
            {b.graph.nodes.length} 个节点　{b.graph.edges.length} 条连线
          </span>
        )}
        {b && b.kind !== 'docx' && <span>{b.zoom}%</span>}
        <button
          onClick={() => {
            w.dialog = '设置'
            tick()
          }}
        >
          <CheckCheck size={15} />
          {p.autosave
            ? (p.target === 'draft' ? '草稿自动保存' : '自动写回') +
              ' · ' +
              (p.period % 60 ? p.period + ' 秒' : p.period / 60 + ' 分钟')
            : '自动保存已关闭'}
        </button>
      </footer>
      <Dialog w={w} />
      {w.tip && (
        <div
          className="toast"
          role="status"
          onClick={() => {
            w.tip = ''
            tick()
          }}
        >
          <Info size={16} />
          {w.tip}
        </div>
      )}
    </main>
  )
}
createRoot(document.getElementById('root')!).render(<App />)
