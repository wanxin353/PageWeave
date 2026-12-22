import React, { useRef, useState, useEffect } from 'react'
import { officeLines } from './officeData'
import {
  ReactFlow,
  Handle,
  Position,
  Controls,
  Background,
  applyNodeChanges,
  applyEdgeChanges,
  MarkerType,
  ConnectionMode,
} from '@xyflow/react'
import '@xyflow/react/dist/style.css'
import {
  Plus,
  Workflow,
  Image,
  Trash2,
  AlignStartVertical,
  Undo2,
  Redo2,
  Group,
  ChevronDown,
  StickyNote,
  Maximize,
  Link2,
  ArrowLeftRight,
  Paperclip,
  ArrowDownToLine,
} from 'lucide-react'
import { Btn } from './ui'
import {
  api,
  uid,
  ext,
  encode,
  imageURL,
  nameOf,
  escapeXml,
  stem,
  docInfo,
  decode,
  type Graph,
  type UI,
} from './core'
import { renderPage } from './pdf'
const colors = ['#dff3eb', '#deedfb', '#fcdfde', '#fff0c9', '#e5e8ef', '#ffffff']
function Idea({ data, selected }: any) {
  const nodeShape = data.shape === 'round' ? 36 : data.shape === 'square' ? 2 : 12
  return (
    <div
      className={'idea ' + (selected ? 'selected' : '')}
      style={{ background: data.color, borderRadius: nodeShape, borderColor: data.border || '#8ab9af' }}
    >
      <Handle type="target" position={Position.Left} />
      {data.image && /^data:image\//.test(data.image) && <img alt="" src={data.image} />}
      {data.source && (
        <small>
          <Link2 size={12} />
          {nameOf(data.source.file)}
          {data.source.page !== undefined ? ' · ' + (data.source.page + 1) : ''}
        </small>
      )}
      <strong>{data.label || '未命名节点'}</strong>
      {data.note && <p>{data.note}</p>}
      {data.collapsed && <small>已折叠</small>}
      <Handle type="source" position={Position.Right} />
    </div>
  )
}
const nodeTypes = { idea: Idea }
function layout(g: Graph) {
  const roots = g.nodes.filter((n) => !g.edges.some((e) => e.target === n.id)),
    seen = new Set(),
    pos = {}
  let y = 0
  function visit(n: any, i: number) {
    seen.add(n.id)
    const order: number[] = []
    for (const e of g.edges.filter((e) => e.source === n.id)) {
      const child = g.nodes.find((t) => t.id === e.target)
      if (child && !seen.has(child.id)) order.push(visit(child, i + 1))
    }
    const value = order.length ? (order[0] + order.at(-1)!) / 2 : y
    if (!order.length) y += Math.max(130, (n.measured?.height || 90) + 40)
    pos[n.id] = { x: 290 * i, y: value }
    return value
  }
  for (const n of [...roots, ...g.nodes]) if (!seen.has(n.id)) visit(n, 0)
  g.nodes = g.nodes.map((n) => ({ ...n, position: pos[n.id] }))
}
export async function drawMap(g: Graph, fmt = 'png') {
  const nodes = g.nodes.filter((n) => !n.hidden)
  if (!nodes.length) throw Error('请先添加节点')
  const at = (n: any) => ({ x: n.position.x, y: n.position.y, w: 196, h: n.measured?.height || 100 })
  const boxes = nodes.map(at)
  const x = Math.min(...boxes.map((o) => o.x)) - 36,
    y = Math.min(...boxes.map((o) => o.y)) - 36
  const w = Math.max(...boxes.map((o) => o.x + o.w)) - x + 36,
    h = Math.max(...boxes.map((o) => o.y + o.h)) - y + 36
  const parts = [
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="' +
      [x, y, w, h].join(' ') +
      '" width="' +
      w +
      '" height="' +
      h +
      '"><rect x="' +
      x +
      '" y="' +
      y +
      '" width="' +
      w +
      '" height="' +
      h +
      '" fill="white"/>',
  ]
  const txt = (x, y, s, size = 14) =>
    '<text x="' +
    x +
    '" y="' +
    y +
    '" font-size="' +
    size +
    '" font-family="Microsoft YaHei, sans-serif" fill="#253637" text-anchor="middle">' +
    escapeXml(String(s)) +
    '</text>'
  for (const e of g.edges) {
    const a = nodes.find((n) => n.id === e.source),
      b = nodes.find((n) => n.id === e.target)
    if (!a || !b) continue
    const f = at(a),
      t = at(b),
      p = f.x + f.w,
      q = f.y + f.h / 2,
      r = t.x,
      s = t.y + t.h / 2,
      m = (p + r) / 2
    const path =
      e.type === 'straight'
        ? 'L' + r + ' ' + s
        : e.type === 'step'
          ? 'H' + m + ' V' + s + ' H' + r
          : 'C' + m + ' ' + q + ' ' + m + ' ' + s + ' ' + r + ' ' + s
    parts.push('<path d="M' + p + ' ' + q + path + '" fill="none" stroke="#608e89" stroke-width="2"/>')
    if (e.markerEnd)
      parts.push(
        '<path fill="#608e89" d="M' + r + ' ' + s + 'l-10 -6v12z M' + p + ' ' + q + 'l10 -6v12z"/>',
      )
    if (e.label) parts.push(txt(m, (q + s) / 2 - 5, e.label, 12))
  }
  for (const n of nodes) {
    const o = at(n),
      d = n.data,
      c = /^#[a-f0-9]{6}$/i.test(d.color) ? d.color : colors[0]
    parts.push(
      '<rect x="' +
        o.x +
        '" y="' +
        o.y +
        '" width="' +
        o.w +
        '" height="' +
        o.h +
        '" fill="' +
        c +
        '" rx="' +
        (d.shape === 'round' ? 32 : d.shape === 'square' ? 1 : 12) +
        '" stroke="#9cbcb9"/>',
    )
    if (/^data:image\/(png|jpeg|svg\+xml);base64,/.test(d.image))
      parts.push(
        '<image href="' +
          escapeXml(d.image) +
          '" x="' +
          (o.x + 12) +
          '" y="' +
          (o.y + 6) +
          '" width="172" height="' +
          Math.max(1, o.h - 40) +
          '"/>',
      )
    const lines = [d.label, d.note].filter(Boolean).flatMap((s) => s.match(/.{1,12}/gu) || [])
    lines.forEach((line, i) =>
      parts.push(
        txt(o.x + 98, o.y + (d.image ? o.h - 13 : o.h / 2 - (lines.length - 1) * 9 + 5) + i * 18, line),
      ),
    )
  }
  parts.push('</svg>')
  const svg = parts.join(''),
    ratio = h / w
  if (fmt === 'svg') return { bytes: encode(svg), ratio }
  const img = new window.Image()
  img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg)
  await img.decode()
  const canvas = document.createElement('canvas'),
    s = Math.min(2, 6000 / Math.max(w, h))
  canvas.width = w * s
  canvas.height = h * s
  canvas.getContext('2d')!.drawImage(img, 0, 0, canvas.width, canvas.height)
  const blob = await new Promise<Blob>((r, j) =>
    canvas.toBlob(
      (b) => (b ? r(b) : j(Error('导出失败'))),
      fmt === 'jpg' ? 'image/jpeg' : 'image/png',
      0.94,
    ),
  )
  return { bytes: new Uint8Array(await blob.arrayBuffer()), ratio }
}
export function MapPane({ b, p, dirty, tick, msg, ask, act, run, mode }: UI) {
  const g = b.graph!,
    flow = useRef<any>(null),
    undo = useRef<Graph[]>([]),
    redo = useRef<Graph[]>([])
  const [chosen, setChosen] = useState(''),
    [link, setLink] = useState(''),
    [fmt, setFmt] = useState('png')
  const n = g.nodes.find((t) => t.id === chosen),
    edge = g.edges.find((t) => t.id === link)
  const checkpoint = () => {
    undo.current = [...undo.current.slice(-39), structuredClone(g)]
    redo.current = []
  }
  const change = (fn: () => void) => {
    checkpoint()
    fn()
    dirty()
  }
  const surface = useRef<HTMLDivElement>(null)
  const fit = (target?: any) =>
    setTimeout(() => {
      const el = surface.current
      if (!el || !el.clientWidth || !flow.current) return
      const all = g.nodes.filter((n) => !n.hidden)
      if (!all.length) return
      const minX = Math.min(...all.map((n) => n.position.x)),
        minY = Math.min(...all.map((n) => n.position.y))
      const maxX = Math.max(...all.map((n) => n.position.x + (n.measured?.width || 196))),
        maxY = Math.max(...all.map((n) => n.position.y + (n.measured?.height || 85)))
      const zoom = Math.max(
        0.08,
        Math.min(1.12, (el.clientWidth - 90) / (maxX - minX), (el.clientHeight - 124) / (maxY - minY)),
      )
      const focus = target && zoom < 0.62
      const z = focus ? 1 : zoom
      flow.current.setViewport({
        x: el.clientWidth / 2 - (focus ? target.position.x + 98 : (minX + maxX) / 2) * z,
        y: el.clientHeight / 2 - (focus ? target.position.y + 44 : (minY + maxY) / 2) * z,
        zoom: z,
      })
    }, 80)
  useEffect(() => {
    let before = 0
    const observer = new ResizeObserver(([e]) => {
      const width = e.contentRect.width
      if (width && width !== before) fit()
      before = width
    })
    observer.observe(surface.current!)
    return () => observer.disconnect()
  }, [])
  const pick = (id: string) => {
    setChosen(id)
    setLink('')
  }
  const edit = (patch: any) =>
    change(() => {
      g.nodes = g.nodes.map((v) => (v.id === chosen ? { ...v, data: { ...v.data, ...patch } } : v))
    })
  const edgeEdit = (patch: any) =>
    change(() => {
      g.edges = g.edges.map((v) => (v.id === link ? { ...v, ...patch } : v))
    })
  const create = (data: any, pt?: any, connect = true) =>
    change(() => {
      const parent = n || g.nodes[0],
        id = uid(),
        position =
          pt ||
          (parent
            ? {
                x: parent.position.x + 290,
                y: parent.position.y + g.edges.filter((e) => e.source === parent.id).length * 117,
              }
            : { x: 0, y: 0 })
      g.nodes = g.nodes
        .map((x) => ({ ...x, selected: false }))
        .concat({
          id,
          type: 'idea',
          position,
          selected: true,
          data: { label: '新节点', color: p.node, ...data },
        })
      if (parent && connect)
        g.edges = g.edges.concat({ id: uid(), source: parent.id, target: id, type: p.lineStyle })
      pick(id)
      fit()
    })
  const discard = () =>
    change(() => {
      const ids = g.nodes.filter((t) => t.selected || t.id === chosen).map((t) => t.id)
      g.nodes = g.nodes.filter((t) => !ids.includes(t.id))
      g.edges = g.edges.filter(
        (e) => !e.selected && e.id !== link && !ids.includes(e.source) && !ids.includes(e.target),
      )
      pick('')
    })
  const travel = (a, b) => {
    const v = a.pop()
    if (v) {
      b.push(structuredClone(g))
      Object.assign(g, v)
      pick('')
      dirty()
    }
  }
  const toggled = () =>
    change(() => {
      const hidden = new Set<string>()
      const walk = (id: string) => {
        for (const e of g.edges) {
          if (e.source === id && !hidden.has(e.target) && e.target !== chosen) {
            hidden.add(e.target)
            walk(e.target)
          }
        }
      }
      const nodes = g.nodes.map((t) =>
        t.id === chosen ? { ...t, data: { ...t.data, collapsed: !t.data.collapsed } } : t,
      )
      for (const t of nodes) if (t.data.collapsed) walk(t.id)
      g.nodes = nodes.map((t) => ({ ...t, hidden: hidden.has(t.id) }))
    })
  async function attach(file: string, pt?: any) {
    const { bytes } = await api('read', file),
      kind = ext(file)
    const data: any = { label: nameOf(file) }
    if (kind === 'pdf') {
      const num = await ask('插入第几页？', '1')
      if (!num) return
      const c = document.createElement('canvas')
      await renderPage(bytes, Number(num) - 1, c, 1)
      data.image = c.toDataURL()
      data.label += ' · ' + num
    } else if (kind === 'docx') data.note = docInfo(bytes).lines.join(' ').slice(0, 90)
    else if (kind === 'xlsx' || kind === 'pptx')
      data.note = officeLines(bytes, kind)
        .map((x) => x.text)
        .join(' ')
        .slice(0, 90)
    else if (kind === 'txt') data.note = decode(bytes).slice(0, 90)
    else if (kind !== 'pwmap') data.image = imageURL(bytes, kind)
    create(data, pt)
  }
  b.jump = (_, idx) => {
    const v = g.nodes[idx]
    if (v) {
      pick(v.id)
      fit(v)
    }
  }
  b.action = (cmd) => {
    if (cmd === 'undo') travel(undo.current, redo.current)
    if (cmd === 'redo') travel(redo.current, undo.current)
    if (cmd === 'node') create({})
    if (cmd === 'fit') fit()
  }
  const editLabel = async (n: any) => {
    const label = await ask('节点文字', n.data.label)
    if (label !== null)
      change(() => {
        g.nodes = g.nodes.map((v) => (v.id === n.id ? { ...v, data: { ...v.data, label } } : v))
      })
  }
  return (
    <>
      <div className="tools">
        <Btn title="添加子节点" onClick={() => create({})}>
          <Plus />
          节点
        </Btn>
        <Btn
          title="添加便签"
          onClick={() => create({ label: '便签', color: '#fff0c9' }, undefined, false)}
        >
          <StickyNote />
          便签
        </Btn>
        <Btn
          title="插入图片、PDF 页或文档"
          onClick={() =>
            run(async () => {
              const [f] = await api('pick', {})
              if (f) await attach(f)
            })
          }
        >
          <Paperclip />
          插入
        </Btn>
        <i />
        <Btn
          title="自动整理为树状布局"
          onClick={() =>
            change(() => {
              layout(g)
              fit()
            })
          }
        >
          <Workflow />
          整理
        </Btn>
        <Btn
          title="左对齐所选节点"
          onClick={() =>
            change(() => {
              const min = Math.min(...g.nodes.filter((x) => x.selected).map((x) => x.position.x))
              g.nodes = g.nodes.map((t) =>
                t.selected ? { ...t, position: { ...t.position, x: min } } : t,
              )
            })
          }
        >
          <AlignStartVertical />
        </Btn>
        <Btn
          title="将选中节点编组或解组"
          onClick={() =>
            change(() => {
              const group = uid(),
                s = g.nodes.filter((t) => t.selected)
              if (s.length < 2) {
                msg('按住 Shift 框选至少两个节点')
                return
              }
              const remove = s.every((v) => v.data.group)
              g.nodes = g.nodes.map((v) =>
                v.selected ? { ...v, data: { ...v.data, group: remove ? null : group } } : v,
              )
            })
          }
        >
          <Group />
        </Btn>
        <Btn title="折叠或展开分支" disabled={!n} onClick={toggled}>
          <ChevronDown />
        </Btn>
        <Btn
          title="删除所选"
          disabled={!n && !edge && !g.nodes.some((t) => t.selected)}
          onClick={discard}
        >
          <Trash2 />
        </Btn>
        <i />
        <Btn title="撤销" onClick={() => b.action?.('undo')}>
          <Undo2 />
        </Btn>
        <Btn title="重做" onClick={() => b.action?.('redo')}>
          <Redo2 />
        </Btn>
        <div className="spacer" />
        <select value={fmt} onChange={(e) => setFmt(e.target.value)}>
          <option value="png">PNG</option>
          <option value="jpg">JPG</option>
          <option value="svg">SVG</option>
        </select>
        <Btn
          title="导出图片"
          onClick={() =>
            run(async () =>
              act('output', b, {
                name: stem(b.name) + '.' + fmt,
                bytes: (await drawMap(g, fmt)).bytes,
              }),
            )
          }
        >
          <ArrowDownToLine />
          导出
        </Btn>
      </div>
      <div
        ref={surface}
        className="graph"
        onDragOver={(e) => e.preventDefault()}
        onDrop={(e) => {
          e.preventDefault()
          e.stopPropagation()
          const pt = flow.current.screenToFlowPosition({ x: e.clientX, y: e.clientY }),
            file = e.dataTransfer.files[0],
            text = e.dataTransfer.getData('text/plain'),
            source = e.dataTransfer.getData('application/x-pageweave')
          if (file) run(async () => attach(await window.desk.drop(file), pt))
          else if (source) act('dropQuote', b, JSON.parse(source))
          else if (text) create({ label: text }, pt, false)
        }}
      >
        <ReactFlow
          nodes={g.nodes}
          edges={g.edges}
          nodeTypes={nodeTypes}
          onInit={(x) => {
            flow.current = x
            fit()
          }}
          fitView
          fitViewOptions={{ maxZoom: 1.12 }}
          minZoom={0.08}
          maxZoom={3}
          deleteKeyCode={null}
          snapToGrid={p.snap}
          connectionMode={ConnectionMode.Loose}
          onNodesChange={(changes) => {
            g.nodes = applyNodeChanges(changes, g.nodes)
            if (changes.some((c) => c.type === 'position')) dirty()
            else tick()
          }}
          onEdgesChange={(changes) => {
            g.edges = applyEdgeChanges(changes, g.edges)
            tick()
          }}
          onNodeDragStart={() => checkpoint()}
          onConnect={(c) =>
            change(() => {
              g.edges = g.edges.concat({ ...c, type: p.lineStyle, id: uid() })
            })
          }
          onPaneClick={() => pick('')}
          onNodeClick={(_, v) => {
            pick(v.id)
            if (v.data.group) {
              g.nodes = g.nodes.map((x) => ({ ...x, selected: v.data.group === x.data.group }))
              tick()
            }
          }}
          onNodeDoubleClick={(_, v) => run(() => (v.data.source ? act('source', b, v) : editLabel(v)))}
          onEdgeClick={(_, e) => {
            pick('')
            setLink(e.id)
          }}
          onEdgeDoubleClick={(_, e) =>
            run(async () => {
              const label = await ask('连线文字', String(e.label || ''))
              if (label !== null)
                change(() => {
                  g.edges = g.edges.map((v) => (v.id === e.id ? { ...v, label } : v))
                })
            })
          }
          onMoveEnd={(_, v) => {
            b.zoom = Math.round(v.zoom * 100)
            tick()
          }}
          defaultEdgeOptions={{ style: { stroke: '#6e9e97', strokeWidth: 2 } }}
        >
          {p.grid && <Background color="#b5c8c5" gap={20} size={1.1} />}
          <Controls showInteractive={false} />
        </ReactFlow>
        {n && (
          <div className="floatEdit">
            <Btn title="编辑文字" onClick={() => run(() => editLabel(n))}>
              编辑
            </Btn>
            <Btn
              onClick={() =>
                run(async () => {
                  const note = await ask('个人笔记', n.data.note || '')
                  if (note !== null) edit({ note })
                })
              }
            >
              笔记
            </Btn>
            {colors.map((c) => (
              <button
                key={c}
                title="节点颜色"
                className="swatch"
                style={{ background: c }}
                onClick={() => edit({ color: c })}
              />
            ))}
            <input
              type="color"
              title="边框色"
              value={n.data.border || '#8ab9af'}
              onChange={(e) => edit({ border: e.target.value })}
            />
            <select
              title="节点形状"
              value={n.data.shape || 'soft'}
              onChange={(e) => edit({ shape: e.target.value })}
            >
              <option value="soft">圆角</option>
              <option value="round">胶囊</option>
              <option value="square">方形</option>
            </select>
          </div>
        )}
        {edge && (
          <div className="floatEdit">
            <input
              key={edge.id}
              placeholder="连线文字"
              defaultValue={edge.label || ''}
              onChange={(e) => edgeEdit({ label: e.target.value })}
            />
            <select value={edge.type} onChange={(e) => edgeEdit({ type: e.target.value })}>
              <option value="default">曲线</option>
              <option value="straight">直线</option>
              <option value="step">折线</option>
            </select>
            <Btn
              active={edge.markerEnd}
              onClick={() => {
                const arrow = edge.markerEnd ? undefined : { type: MarkerType.ArrowClosed }
                edgeEdit({ markerStart: arrow, markerEnd: arrow })
              }}
            >
              <ArrowLeftRight size={16} />
              双向
            </Btn>
          </div>
        )}
        {!n && !edge && <small className="mapTip">双击编辑节点 · 拖动端点连线 · Shift 框选</small>}
      </div>
    </>
  )
}
