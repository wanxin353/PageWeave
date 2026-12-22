import React, { useState, useRef, useEffect } from 'react'
import { useChineseFonts, chineseFonts } from './wordFonts'
import {
  FileText,
  Sheet,
  Presentation,
  FileType2,
  File,
  Network,
  Image,
  Search,
  FolderOpen,
  Plus,
  Star,
  Settings2,
  Sun,
  Moon,
  House,
  Clock3,
  Folder,
  RotateCcw,
  LayoutGrid,
  List,
  ChevronRight,
  ChevronDown,
  History,
  Check,
  FilePlus2,
  BookOpen,
  NotebookPen,
  ClipboardList,
  ChartNoAxesCombined,
  Lightbulb,
  CalendarDays,
  Maximize2,
  X,
  ArrowUpRight,
  RefreshCw,
  FolderPlus,
  FolderTree,
} from 'lucide-react'
import {
  defaults,
  editableKinds,
  templates,
  types,
  api,
  ext,
  fmt,
  nameOf,
  stem,
  type Kind,
  type Prefs,
} from './core'
import type { Workspace } from './workspace'
import {
  chord,
  fixedShortcuts,
  redoAlternative,
  shortcutBindings,
  shortcutConflict,
  shortcutDefaults,
  type ShortcutKey,
} from './shortcuts'
export function Btn({ title, children, onClick, active, className = '', ...props }: any) {
  return (
    <button
      type="button"
      title={title}
      aria-label={title}
      className={'btn ' + className + (active ? ' active' : '')}
      onClick={onClick}
      {...props}
    >
      {children}
    </button>
  )
}
export function SymbolIcon({ kind, size = 17 }: { kind: Kind; size?: number }) {
  const Icon =
    (
      {
        docx: FileText,
        xlsx: Sheet,
        pptx: Presentation,
        pdf: FileType2,
        txt: File,
        pwmap: Network,
      } as any
    )[kind] || Image
  return <Icon size={size} className={'fileicon ' + kind} />
}
function DocumentArt({ kind }: { kind: Kind }) {
  const i = ['docx', 'pdf', 'txt', 'pwmap', 'xlsx', 'pptx'].indexOf(kind)
  return (
    <svg className="art" viewBox="0 0 124 100">
      <g transform="translate(12 1) rotate(12 60 50)">
        <rect x="29" y="17" width="63" height="81" rx="7" fill="currentColor" opacity=".32" />
      </g>
      <g transform="rotate(-9 57 57)">
        <path fill="#fff" d="M35 9h36l18 18v60q0 7-7 7H35q-7 0-7-7V16q0-7 7-7" />
        <path fill="currentColor" opacity=".28" d="M71 9v12q0 6 6 6h12" />
        {i === 4 ? (
          <g fill="currentColor">
            <rect x="38" y="31" width="42" height="8" rx="1.5" opacity=".8" />
            {[42, 51, 60, 69].map((y) => (
              <g key={y}>
                {[38, 53, 68].map((x) => (
                  <rect
                    key={x}
                    x={x}
                    y={y}
                    width="12"
                    height="6"
                    rx="1"
                    opacity={x === 38 ? 0.48 : 0.25}
                  />
                ))}
              </g>
            ))}
          </g>
        ) : i === 5 ? (
          <g fill="currentColor">
            <path d="M58 32a15 15 0 1 0 15 15H58Z" opacity=".72" />
            <path d="M61 29a15 15 0 0 1 15 15H61Z" opacity=".38" />
            <rect x="48" y="68" width="30" height="3" rx="1.5" opacity=".5" />
            <rect x="48" y="74" width="21" height="3" rx="1.5" opacity=".32" />
          </g>
        ) : i === 3 ? (
          <g stroke="currentColor" fill="none" strokeWidth="2">
            <path d="M46 50h9q4 0 4-5v-7q0-3 4-3h9M59 43v20q0 4 5 4h10M59 50h14" />
            {[
              [41, 50],
              [73, 35],
              [73, 50],
              [73, 67],
            ].map(([x, y], j) => (
              <rect
                x={x - 7}
                y={y - 4}
                width="15"
                height="8"
                rx="3"
                key={j}
                fill={j ? '#fff' : 'currentColor'}
              />
            ))}
          </g>
        ) : (
          <g fill="currentColor">
            {[33, 43, 53, 63, 73].map((y, j) => (
              <rect
                key={j}
                x="39"
                y={y}
                width={j === 4 ? 25 : j === 0 ? 29 : 38}
                height={j === 0 ? 5 : 3}
                rx="1.5"
                opacity={j === 0 ? 0.7 : 0.31}
              />
            ))}
          </g>
        )}
      </g>
      <rect
        x={i === 1 ? 6 : 10}
        y="50"
        width={i === 1 ? 48 : 40}
        height="36"
        fill="currentColor"
        rx="7"
      />
      {i === 3 ? (
        <g stroke="white" fill="none" strokeWidth="2" strokeLinejoin="round">
          <path d="M30 65v5m-8 4v-5h16v5" />
          <rect x="26" y="58" width="8" height="6" rx="1.5" />
          <rect x="19" y="73" width="6" height="5" rx="1" />
          <rect x="35" y="73" width="6" height="5" rx="1" />
        </g>
      ) : (
        <text
          x="30"
          y={i === 1 ? 74 : 76}
          textAnchor="middle"
          fontFamily="Segoe UI"
          fontWeight="700"
          fontSize={i === 1 ? 16 : 23}
          fill="white"
        >
          {['W', 'PDF', 'T', '', 'X', 'P'][i]}
        </text>
      )}
    </svg>
  )
}
const previewIcons = [ClipboardList, Network, BookOpen, CalendarDays, ChartNoAxesCombined, Lightbulb]
function Template({ i: index, w }: { i: number; w: Workspace }) {
  const t = templates[index],
    i = t.design,
    I = previewIcons[i]
  return (
    <button className={'template t' + i} onClick={() => w.run(() => w.create(t.kind, index))}>
      <div className="preview">
        {t.kind === 'xlsx' ? (
          <svg viewBox="0 0 288 142" width="100%" height="100%">
            <rect x="30" y="22" width="228" height="133" fill="white" rx="5" />
            <rect x="43" y="36" width="202" height="26" rx="2" fill="#12433c" />
            <text x="53" y="53" fontWeight="bold" fill="white" fontSize="12">
              {t.title}
            </text>
            <rect x="43" y="67" width="202" height="17" fill="#187865" />
            {t.sections.map((s, j) => (
              <g key={s}>
                <text x={69 + j * 50} y="79" fontSize="8" textAnchor="middle" fill="white">
                  {s}
                </text>
                {[0, 1, 2, 3].map((r) => (
                  <g key={r}>
                    <rect
                      x={43 + j * 50.6}
                      y={85 + r * 16}
                      width="50"
                      height="15"
                      fill={r % 2 ? '#f6fbf9' : '#e7f4ee'}
                    />
                    <rect
                      x={57 + j * 50.6 + (r % 2) * 5}
                      y={91 + r * 16}
                      width={28 - (r % 2) * 5}
                      height="3"
                      rx="1"
                      fill={j < 2 ? '#8daec8' : '#7db6a7'}
                    />
                  </g>
                ))}
              </g>
            ))}
          </svg>
        ) : t.kind === 'pptx' ? (
          <svg viewBox="0 0 288 142" width="100%" height="100%">
            <rect x="44" y="15" width="200" height="112" rx="3" fill="#12433c" />
            <circle cx="60" cy="31" r="2.5" fill="#ffb576" />
            <text x="66" y="33" fontSize="6" fill="#dcf2e7">
              项目月报
            </text>
            <text x="57" y="64" fontWeight="bold" fontSize="14" fill="white">
              {t.title}
            </text>
            <text x="57" y="79" fontSize="6.3" fill="#dcf2e7">
              本月成果、关键进度与下阶段安排
            </text>
            <rect x="57" y="104" width="22" height="1.5" fill="#ffb576" />
            <circle cx="198" cy="44" r="12.5" fill="#ffb576" />
            {['#186351', '#219783', '#7fd0ae', '#dcf2e7'].map((fill, j) => (
              <rect
                key={fill}
                x={164 + j * 20}
                y={101 - j * 18}
                width="20"
                height={26 + j * 18}
                fill={fill}
              />
            ))}
          </svg>
        ) : t.kind === 'pwmap' ? (
          <svg viewBox="0 0 288 142" width="100%" height="100%">
            {t.sections.map((s, j) => {
              const x = j < 2 ? 16 : 202,
                y = j % 2 ? 88 : 26
              return (
                <g key={s}>
                  <path
                    d={
                      'M144 71 C' +
                      (j < 2 ? '87 71 119 ' : '201 71 169 ') +
                      (y + 13) +
                      ' ' +
                      (x + 35) +
                      ' ' +
                      (y + 13)
                    }
                    stroke="currentColor"
                    strokeWidth="1.7"
                    fill="none"
                  />
                  <rect
                    width="70"
                    height="26"
                    rx="6"
                    fill="white"
                    x={x}
                    y={y}
                    stroke="currentColor"
                    strokeOpacity=".32"
                  />
                  <text fontSize="10" textAnchor="middle" x={x + 35} y={y + 17} fill="#304143">
                    {s}
                  </text>
                </g>
              )
            })}
            <rect x="105" y="55" width="78" height="32" fill="currentColor" rx="8" />
            <text x="144" y="75" fontSize="12" fill="white" textAnchor="middle" fontWeight="bold">
              {t.title}
            </text>
          </svg>
        ) : (
          <div className="miniPage">
            <div className="miniHead">
              <I size={17} />
              <strong>{t.title}</strong>
            </div>
            {t.sections.slice(0, 3).map((s, j) => (
              <div className="miniSection" key={s}>
                {i === 3 && <span>□　</span>}
                {s}
                <div style={{ width: 85 + (j % 2) * 14 + '%' }} />
              </div>
            ))}
            {i === 4 && (
              <div className="bars">
                {[9, 22, 14, 28, 20, 35].map((h, j) => (
                  <b key={j} style={{ height: h }} />
                ))}
              </div>
            )}
          </div>
        )}
      </div>
      <div className="templateTitle">
        <SymbolIcon kind={t.kind} />
        {t.title}
        <ArrowUpRight size={15} />
      </div>
    </button>
  )
}
function FileItem({ w, path, small = false, time, rel, hit }: any) {
  const file = path || hit?.name || '',
    fav = w.stars.includes(path)
  return (
    <div
      className={
        'fileRow ' + (small ? 'small ' : '') + (path && w.active?.path === path ? 'opened' : '')
      }
    >
      <button
        className="rowOpen"
        title={file}
        onClick={() => w.run(() => (hit ? w.locate(hit) : w.open(file)))}
      >
        <SymbolIcon kind={ext(file)} size={small ? 16 : 21} />
        <span>
          <strong>{rel || nameOf(file)}</strong>
          {hit?.excerpt ? <small>{hit.excerpt}</small> : !small ? <small>{file}</small> : null}
        </span>
      </button>
      {time && <time>{fmt(time)}</time>}
      {path && (
        <Btn
          title={fav ? '取消收藏' : '收藏'}
          active={fav}
          className="star"
          onClick={() => w.star(path)}
        >
          <Star size={15} fill={fav ? 'currentColor' : 'none'} />
        </Btn>
      )}
    </div>
  )
}
export function Home({ w }: { w: Workspace }) {
  const [tab, setTab] = useState(w.recent.length ? '最近打开' : '文档模板'),
    [list, setList] = useState(false)
  const files = tab === '我的收藏' ? w.stars.map((path) => ({ path, time: 0 })) : w.recent
  return (
    <div className="home scroll">
      <div className="homeInner">
        <div className="sectionhead">
          <h1>开始创作</h1>
          <div className="spacer" />
          {!!w.last.length && (
            <Btn title="恢复上次工作" onClick={() => w.run(() => w.restore())}>
              <RotateCcw size={16} />
              恢复上次工作
            </Btn>
          )}
          <Btn className="primary" title="打开文件" onClick={() => w.run(() => w.pick())}>
            <FolderOpen size={17} />
            打开文件<kbd>{w.p.openKey}</kbd>
          </Btn>
        </div>
        <div className="newGrid">
          {editableKinds.map((kind) => (
            <button
              key={kind}
              data-new={kind}
              onClick={() => w.run(() => w.create(kind))}
              className={'create ' + kind}
            >
              <DocumentArt kind={kind} />
              <span>
                <strong>{types[kind]}</strong>
                <small>.{kind}</small>
              </span>
              <Plus className="createPlus" size={16} />
            </button>
          ))}
        </div>
        <div className="homeTabs">
          {['最近打开', '我的收藏', '文档模板'].map((t) => (
            <button value={t} key={t} className={tab === t ? 'current' : ''} onClick={() => setTab(t)}>
              {t}
            </button>
          ))}
          <div className="spacer" />
          {tab === '文档模板' ? (
            <>
              <Btn title="网格视图" active={!list} onClick={() => setList(false)}>
                <LayoutGrid size={17} />
              </Btn>
              <Btn title="列表视图" active={list} onClick={() => setList(true)}>
                <List size={18} />
              </Btn>
            </>
          ) : tab === '最近打开' && files.length > 0 ? (
            <Btn
              title="清除最近记录"
              onClick={() => {
                w.recent = []
                localStorage.removeItem('recent')
                w.tick()
              }}
            >
              清除记录
            </Btn>
          ) : null}
        </div>
        {tab === '文档模板' ? (
          <div className={list ? 'tplList' : 'templates'}>
            {templates.map((_, i) => (
              <Template i={i} key={i} w={w} />
            ))}
          </div>
        ) : files.length ? (
          files.map((f) => <FileItem key={f.path} w={w} {...f} />)
        ) : (
          <div className="empty">
            {tab === '最近打开' ? <Clock3 /> : <Star />}
            {tab === '最近打开' ? '打开或保存的本地文件会列在这里' : '点击文件旁的星标即可收藏'}
            <Btn onClick={() => w.run(() => w.pick())}>打开文件</Btn>
          </div>
        )}
      </div>
    </div>
  )
}
export function FoldButton({
  axis,
  hidden,
  onClick,
}: {
  axis: 'side' | 'top'
  hidden: boolean
  onClick: () => void
}) {
  const label = (hidden ? '展开' : '收起') + (axis === 'side' ? '侧边栏' : '顶部工具栏')
  return (
    <button
      type="button"
      className={'foldButton ' + axis}
      aria-label={label}
      title={label}
      aria-expanded={!hidden}
      onMouseDown={(e) => e.preventDefault()}
      onClick={onClick}
    />
  )
}

const minSide = 150
const maxSide = 360
export function Sidebar({ w, act }: { w: Workspace; act: (action: string) => void }) {
  const [preview, setPreview] = useState<number | null>(null)
  const offset = useRef(0)
  const hidden = preview === null ? w.sideHidden : preview === 0
  const width = preview ?? w.p.sideWidth
  function resize(x: number) {
    if (x < minSide - 12) return 0
    return Math.max(minSide, Math.min(Math.round(x), maxSide, Math.floor(window.innerWidth * 0.38)))
  }
  function commit(next: number) {
    if (next === 0) w.setSidebar(true)
    else if (next !== w.p.sideWidth) w.settings({ sideWidth: next })
    setPreview(null)
  }
  return (
    <div className="sideDock" data-hidden={hidden} style={{ width: hidden ? 0 : width }}>
      <SidebarContents w={w} act={act} />
      {!w.sideHidden && (
        <div
          className="sideGrip"
          role="separator"
          aria-label="调整侧边栏宽度"
          aria-orientation="vertical"
          aria-valuenow={hidden ? 0 : width}
          aria-valuemin={0}
          aria-valuemax={maxSide}
          title="拖动调整宽度，向左拖到底收起"
          tabIndex={0}
          onPointerDown={(e) => {
            if (e.button !== 0 || !e.isPrimary) return
            e.preventDefault()
            offset.current = e.clientX - e.currentTarget.parentElement!.offsetWidth
            e.currentTarget.setPointerCapture(e.pointerId)
          }}
          onPointerMove={(e) => {
            if (e.currentTarget.hasPointerCapture(e.pointerId))
              setPreview(resize(e.clientX - offset.current))
          }}
          onPointerUp={(e) => {
            if (e.currentTarget.hasPointerCapture(e.pointerId))
              commit(resize(e.clientX - offset.current))
          }}
          onLostPointerCapture={() => setPreview(null)}
          onKeyDown={(e) => {
            if (e.key === 'Home') commit(0)
            if (e.key === 'ArrowLeft') commit(width <= minSide ? 0 : Math.max(minSide, width - 16))
            if (e.key === 'ArrowRight') commit(resize(width + 16))
          }}
        />
      )}
      <FoldButton axis="side" hidden={hidden} onClick={() => act('toggle')} />
    </div>
  )
}

function SidebarContents({ w, act }) {
  const [fold, setFold] = useState(false)
  const nav = [
    ['home', House, '首页'],
    ['files', Folder, '文件'],
    ['find', Search, '全局搜索'],
    ['maps', Network, '思维导图'],
    ['stars', Star, '我的收藏'],
  ] as const
  const items =
    w.side === 'stars'
      ? w.stars.map((path) => ({ path }))
      : w.side === 'maps'
        ? [...w.files, ...w.recent.filter((x) => !w.files.some((f) => f.path === x.path))].filter(
            (f) => ext(f.path) === 'pwmap',
          )
        : w.files
  return (
    <aside>
      <nav>
        {nav.map(([key, I, label]) => (
          <Btn key={key} title={label} active={w.side === key} onClick={() => act(key)}>
            <I size={18} />
            {label}
            {key === 'find' && <kbd>{w.p.searchKey}</kbd>}
          </Btn>
        ))}
      </nav>
      <div className="sidehead">
        {w.side === 'find'
          ? '搜索结果'
          : w.side === 'stars'
            ? '已收藏'
            : w.side === 'maps'
              ? '导图文件'
              : '工作空间'}
        <div className="spacer" />
        {w.root && (
          <Btn title="刷新" onClick={() => w.run(() => w.refresh())}>
            <RefreshCw size={13} />
          </Btn>
        )}
        <Btn
          title={w.side === 'maps' ? '新建思维导图' : '打开工作空间'}
          onClick={() => act(w.side === 'maps' ? 'pwmap' : 'folder')}
        >
          <Plus size={16} />
        </Btn>
      </div>
      <div className="sidelist scroll">
        {w.side === 'find' ? (
          <>
            {w.busy && <div className="sidehint">{w.busy}</div>}
            {!w.query && <div className="sidehint">搜索工作空间和已打开的文件</div>}
            {w.hits.slice(0, 400).map((hit, i) => (
              <FileItem key={i} w={w} path={hit.path} small hit={hit} />
            ))}
          </>
        ) : (
          <>
            {w.root && w.side !== 'stars' && (
              <Btn className="rootName" title={w.root} onClick={() => setFold(!fold)}>
                {fold ? <ChevronRight size={14} /> : <ChevronDown size={14} />}
                <FolderOpen size={16} />
                <span>{nameOf(w.root)}</span>
              </Btn>
            )}
            {(!fold || w.side === 'stars') &&
              items.map((x) => <FileItem key={x.path} {...x} w={w} small />)}
            {!items.length &&
              (w.side === 'stars' ? (
                <div className="sidehint">还没有收藏的文件</div>
              ) : w.side === 'maps' ? (
                <Btn onClick={() => act('pwmap')}>
                  <Plus size={16} />
                  新建思维导图
                </Btn>
              ) : (
                <button className="folderBtn" onClick={() => act('folder')}>
                  <FolderPlus size={17} />
                  {w.root ? '切换文件夹' : '打开文件夹'}
                </button>
              ))}
          </>
        )}
      </div>
      <div className="spacer" />
      {w.drafts.length > 0 && (
        <Btn title="恢复草稿" onClick={() => act('恢复草稿')}>
          <History size={18} />
          恢复草稿 ({w.drafts.length})
        </Btn>
      )}
      <div className="sideFoot">
        <Btn title="设置" onClick={() => act('设置')}>
          <Settings2 size={18} />
          设置
        </Btn>
        <div className="spacer" />
        <Btn
          title="切换主题"
          onClick={() => w.settings({ theme: w.p.theme === 'dark' ? 'light' : 'dark' })}
        >
          {w.p.theme === 'dark' ? <Sun size={17} /> : <Moon size={17} />}
        </Btn>
      </div>
    </aside>
  )
}
const fonts = {
  'Microsoft YaHei': chineseFonts['Microsoft YaHei'],
  SimSun: chineseFonts.SimSun,
  SimHei: chineseFonts.SimHei,
  KaiTi: chineseFonts.KaiTi,
  Arial: 'Arial',
  'Times New Roman': 'Times New Roman',
}
const fields: Record<string, any[]> = {
  常规: [
    ['restore', '启动时恢复上次标签页'],
    ['openAs', '默认打开方式', { tab: '新标签页', split: '左右分屏' }],
    ['lang', '文档编辑器语言', { 'zh-CN': '简体中文', en: 'English' }],
    ['count', '最近文件数量', 1, 100],
  ],
  外观: [
    ['theme', '界面主题', { light: '浅色', dark: '深色' }],
    ['accent', '主题色', 'color'],
    ['scale', '界面缩放 (%)', 75, 140],
    ['font', '界面字体', { 'Microsoft YaHei UI': '系统默认', ...fonts }],
    ['motion', '界面动效'],
  ],
  保存与备份: [
    ['autosave', '启用自动保存'],
    ['period', '自动保存间隔', 'timer'],
    ['target', '自动保存到', { draft: '恢复草稿', file: '原文件' }],
    ['backup', '备份路径', 'dir'],
    ['keep', '历史版本数量', 1, 1000],
  ],
  文档编辑: [
    ['face', '默认字体', fonts],
    ['size', '字号 (pt)', 8, 72],
    ['line', '行距', 1, 4, 0.1],
    ['paper', '纸张大小', { A4: 'A4', Letter: 'Letter' }],
    ['margin', '页边距 (mm)', 5, 60],
  ],
  'PDF 阅读': [
    ['zoom', '默认缩放 (%)', 40, 220],
    ['layout', '阅读布局', { single: '单页', flow: '连续阅读', pair: '双页' }],
    ['bg', '阅读背景', 'color'],
  ],
  思维导图: [
    ['grid', '显示网格'],
    ['snap', '网格吸附'],
    ['node', '默认节点颜色', 'color'],
    ['lineStyle', '默认连线', { default: '曲线', straight: '直线', step: '折线' }],
  ],
  快捷键: [
    ...shortcutBindings.map(([id, label]) => [id, label, 'key']),
    ...fixedShortcuts.map(([label, value]) => [value, label, 'fixed']),
  ],
  工作空间: [
    ['start', '默认目录', 'dir'],
    ['deep', '索引子文件夹'],
    ['ignore', '忽略名称（逗号分隔）', 'text'],
  ],
  隐私: [
    ['recent', '最近打开记录', 'clear'],
    ['cache', '工作空间搜索缓存', 'clear'],
    ['data', '本地数据位置', 'show'],
  ],
}
function Settings({ w }: { w: Workspace }) {
  const localFonts = useChineseFonts()
  const [group, setGroup] = useState('常规'),
    [q, setQ] = useState(''),
    [custom, setCustom] = useState(![10, 30, 60, 300, 600].includes(w.p.period))
  const [keyError, setKeyError] = useState('')
  function bind(id: ShortcutKey, next: string) {
    const conflict = shortcutConflict(w.p, id, next)
    if (conflict) {
      setKeyError(next + ' 已用于「' + conflict + '」，请换一个组合键。')
      return
    }
    setKeyError('')
    w.settings({ [id]: next })
  }
  function row([k, label, t, max, step]: any[]) {
    if (k === 'face') t = { ...t, ...Object.fromEntries(localFonts.map(f => [f.family, f.label])) }
    const value = w.p[k],
      change = (v: any) => w.settings({ [k]: v })
    const num = (lo, hi, inc = 1) => (
      <input
        aria-label={label}
        type="number"
        defaultValue={value}
        min={lo}
        max={hi}
        step={inc}
        onBlur={(e) => {
          let v = Math.min(hi, Math.max(lo, Number(e.target.value) || value))
          if (inc === 1) v = Math.round(v)
          e.target.value = String(v)
          change(v)
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter') e.currentTarget.blur()
        }}
      />
    )
    const pick = (options: any, val = value, set = change) => (
      <select aria-label={label} value={String(val)} onChange={(e) => set(e.target.value)}>
        {Object.entries(options).map(([key, v]) => (
          <option key={key} value={key}>
            {String(v)}
          </option>
        ))}
      </select>
    )
    return (
      <div className={'settingRow' + (t === 'key' ? ' shortcutRow' : '')} key={k}>
        <span title={k === 'redoKey' ? '重新执行刚刚撤销的操作' : undefined}>{label}</span>
        {k === 'redoKey' && !shortcutBindings.some(([id]) => w.p[id] === redoAlternative) && (
          <small className="muted">也可按 {redoAlternative}</small>
        )}
        <div className="spacer" />
        {t === undefined ? (
          <button role="switch" aria-label={label} aria-checked={value} onClick={() => change(!value)}>
            <i />
          </button>
        ) : typeof t === 'object' ? (
          pick(t)
        ) : typeof t === 'number' ? (
          num(t, max, step)
        ) : t === 'timer' ? (
          <>
            {pick(
              {
                10: '10 秒',
                30: '30 秒',
                60: '1 分钟',
                300: '5 分钟',
                600: '10 分钟',
                custom: '自定义',
              },
              custom ? 'custom' : value,
              (v) => {
                setCustom(v === 'custom')
                if (v !== 'custom') change(+v)
              },
            )}
            {custom && <>{num(1, 86400)} 秒</>}
          </>
        ) : t === 'dir' ? (
          <>
            <Btn
              title={value || '选择文件夹'}
              onClick={() =>
                w.run(async () => {
                  const [dir] = await api('pick', { folder: true })
                  if (dir) change(dir)
                })
              }
            >
              <FolderOpen size={15} />
              {nameOf(value) || '选择文件夹'}
            </Btn>
            {value && (
              <Btn title="清除目录" onClick={() => change('')}>
                <X size={14} />
              </Btn>
            )}
          </>
        ) : t === 'fixed' ? (
          <kbd>{k}</kbd>
        ) : t === 'key' ? (
          <>
            {value !== defaults[k] && (
              <Btn title={'重置' + label} onClick={() => bind(k, defaults[k])}>
                <RotateCcw size={14} />
              </Btn>
            )}
            <input
              readOnly
              aria-label={label}
              title="点击后按下新的组合键"
              className="shortcut"
              value={value}
              onFocus={() => setKeyError('')}
              onKeyDown={(e) => {
                if (e.key === 'Tab' || e.key === 'Escape') return
                e.preventDefault()
                e.stopPropagation()
                if (e.repeat || e.nativeEvent.isComposing) return
                const v = chord(e)
                if (v && v !== value) bind(k, v)
              }}
            />
          </>
        ) : t === 'clear' ? (
          <Btn
            onClick={() =>
              w.run(async () => {
                if (k === 'recent') {
                  w.recent = []
                  localStorage.removeItem('recent')
                } else await api('clear')
                w.msg('已清除，不影响原文件')
              })
            }
          >
            清除
          </Btn>
        ) : t === 'show' ? (
          <small title={w.dataDir}>{w.dataDir}</small>
        ) : (
          <input aria-label={label} type={t} value={value} onChange={(e) => change(e.target.value)} />
        )}
      </div>
    )
  }
  const groups = Object.entries(fields)
    .map(([name, rows]) => ({
      name,
      rows: q
        ? rows.filter(([k, label, t]) => {
            const hint =
              t === 'key'
                ? w.p[k] + (k === 'undoKey' ? '撤回' : k === 'redoKey' ? redoAlternative : '')
                : t === 'fixed'
                  ? k
                  : ''
            return (name + label + hint).toLowerCase().includes(q.trim().toLowerCase())
          })
        : name === group
          ? rows
          : [],
    }))
    .filter((x) => x.rows.length)
  return (
    <div className="settings">
      <div>
        <input placeholder="搜索设置" value={q} onChange={(e) => setQ(e.target.value)} />
        {Object.keys(fields).map((name) => (
          <Btn
            key={name}
            active={!q && name === group}
            onClick={() => {
              setGroup(name)
              setQ('')
              setKeyError('')
            }}
          >
            {name}
          </Btn>
        ))}
      </div>
      <div className="scroll">
        {groups.map((g) => (
          <div key={g.name}>
            <h3>{g.name}</h3>
            {g.name === '快捷键' ? (
              <>
                {g.rows.some((r) => r[2] === 'key') && (
                  <>
                    <p className="shortcutHelp muted">
                      点击右侧按键框，再按下包含 Ctrl 或 Alt 的组合键。
                    </p>
                    {keyError && (
                      <p className="shortcutError" role="alert">
                        {keyError}
                      </p>
                    )}
                    {g.rows.filter((r) => r[2] === 'key').map(row)}
                  </>
                )}
                {g.rows.some((r) => r[2] === 'fixed') && (
                  <>
                    <h4 className="shortcutSub">常用固定快捷键</h4>
                    <div className="fixedKeys">{g.rows.filter((r) => r[2] === 'fixed').map(row)}</div>
                  </>
                )}
              </>
            ) : (
              g.rows.map(row)
            )}
            {g.name === '保存与备份' && (
              <p className="muted">恢复草稿不会覆盖原件。未命名文件始终先存为草稿。</p>
            )}
          </div>
        ))}
        {!groups.length && '没有匹配的设置'}
        {group === '快捷键' && !q ? (
          <Btn
            className="reset"
            onClick={() => {
              setKeyError('')
              w.settings(shortcutDefaults)
              w.msg('已恢复默认快捷键')
            }}
          >
            <RotateCcw size={15} />
            恢复默认快捷键
          </Btn>
        ) : (
          <Btn
            className="reset"
            onClick={() =>
              w.run(async () => {
                if (await w.ask('恢复所有默认设置？', undefined, ['恢复默认'])) {
                  w.settings(defaults)
                  setCustom(false)
                  setGroup('常规')
                  setQ('')
                }
              })
            }
          >
            <RotateCcw size={15} />
            恢复默认设置
          </Btn>
        )}
      </div>
    </div>
  )
}
export function Dialog({ w }: { w: Workspace }) {
  const close = () => {
    if (w.dialog === '设置' && w.root) w.run(() => w.refresh())
    w.dialog = ''
    w.tick()
  }
  const d = w.dialog,
    p = w.prompt
  return (
    <>
      {d && (
        <div
          className="veil"
          onMouseDown={(e) => {
            if (e.target === e.currentTarget) close()
          }}
        >
          <div className={'modal ' + (d === '设置' ? 'wide' : '')} role="dialog">
            <div className="modalHead">
              {d}
              <div className="spacer" />
              <Btn title="关闭" onClick={close}>
                <X size={18} />
              </Btn>
            </div>
            {d === '设置' ? (
              <Settings w={w} />
            ) : (
              <div className="choices scroll">
                {d === '恢复草稿'
                  ? w.drafts.map((x) => (
                      <div key={x.id}>
                        <span>
                          {x.name}
                          <small>{fmt(x.stamp)}</small>
                        </span>
                        <Btn onClick={() => w.run(() => w.recover(x))}>恢复</Btn>
                        <Btn
                          onClick={() =>
                            w.run(async () => {
                              if (await w.ask('删除这份恢复草稿？', undefined, ['删除']))
                                w.drafts = await api('discard', x.id)
                              w.tick()
                            })
                          }
                        >
                          删除
                        </Btn>
                      </div>
                    ))
                  : d === '历史版本'
                    ? w.history.map((x) => (
                        <div key={x.id}>
                          <span>{new Date(x.stamp).toLocaleString()}</span>
                          <Btn
                            onClick={() =>
                              w.run(async () => {
                                const b = w.active!
                                w.add(
                                  w.make(
                                    b.kind,
                                    stem(b.name) + ' - 历史版本.' + b.kind,
                                    await api('version', x.id),
                                  ),
                                )
                                close()
                              })
                            }
                          >
                            作为副本恢复
                          </Btn>
                        </div>
                      ))
                    : w.refs
                        .filter((x) => x.file === w.active?.path)
                        .map((x, i) => (
                          <div key={i}>
                            <span>
                              {x.label}
                              <small>{nameOf(x.map)}</small>
                            </span>
                            <Btn
                              onClick={() => {
                                close()
                                w.run(() => w.locate({ path: x.map, index: x.index, split: true }))
                              }}
                            >
                              查看节点
                            </Btn>
                          </div>
                        ))}
              </div>
            )}
          </div>
        </div>
      )}
      {p && (
        <div className="veil top">
          <form
            className="modal prompt"
            role="dialog"
            onSubmit={(e) => {
              e.preventDefault()
              w.answer(p.opts?.[0] || String(new FormData(e.currentTarget).get('value') ?? '确定'))
            }}
          >
            <h3>{p.title}</h3>
            {p.v !== undefined && (
              <input name="value" autoFocus onFocus={(e) => e.target.select()} defaultValue={p.v} />
            )}
            <div className="footBtns">
              <Btn onClick={() => w.answer(null)}>取消</Btn>
              {(p.opts || ['确定']).map((x, i) => (
                <Btn
                  type={i ? 'button' : 'submit'}
                  className={i ? '' : 'primary'}
                  key={x}
                  onClick={i ? () => w.answer(x) : undefined}
                >
                  {x}
                </Btn>
              ))}
            </div>
          </form>
        </div>
      )}
    </>
  )
}
