import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate'
import { shortcutDefaults } from './shortcuts'
declare global {
  interface Window {
    desk: {
      call: (name: string, val?: any) => Promise<any>
      on: (cb: (x: any) => void) => void
      drop: (file: File) => Promise<string>
    }
  }
}
export const api = window.desk.call
export const types = {
  docx: 'Word 文档',
  xlsx: 'Excel 表格',
  pptx: 'PowerPoint 演示',
  pdf: 'PDF 文档',
  txt: '纯文本',
  pwmap: '思维导图',
  png: '图片',
  jpg: '图片',
  jpeg: '图片',
  svg: '矢量图',
}
export type Kind = keyof typeof types
export const editableKinds: Kind[] = ['docx', 'xlsx', 'pptx', 'pdf', 'txt', 'pwmap']
export const ext = (f: string) => f.split('.').pop()!.toLowerCase() as Kind
export const nameOf = (f: string) => f.split(/[\\/]/).pop()!
export const stem = (f: string) => nameOf(f).replace(/\.[^.]+$/, '')
export const uid = () => crypto.randomUUID()
export const fmt = (t: number) =>
  new Date(t).toLocaleString('zh-CN', {
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
  })
export const defaults = {
  theme: 'light',
  accent: '#197e72',
  scale: 100,
  font: 'Microsoft YaHei UI',
  motion: true,
  sideWidth: 184,
  sideHidden: false,
  topHidden: false,
  restore: false,
  count: 18,
  autosave: true,
  period: 30,
  target: 'draft',
  backup: '',
  keep: 10,
  face: 'Microsoft YaHei',
  size: 12,
  line: 1.5,
  paper: 'A4',
  margin: 22,
  zoom: 100,
  layout: 'single',
  bg: '#e7ebed',
  grid: true,
  snap: false,
  node: '#dff3eb',
  lineStyle: 'default',
  start: '',
  ignore: '',
  deep: true,
  ...shortcutDefaults,
  lang: 'zh-CN',
  openAs: 'tab',
}
export type Prefs = typeof defaults
export type Source = { file: string; quote: string; index: number; page?: number; context?: string }
export type Graph = { nodes: any[]; edges: any[] }
export type Book = {
  id: string
  kind: Kind
  name: string
  path: string
  base: string | null
  bytes: Uint8Array
  rev: number
  saved: number
  draft: number
  text?: string
  graph?: Graph
  embed?: Graph
  unsafe?: string
  editKey: number
  conflict?: boolean
  zoom: number
  selection?: Source
  serialize?: () => Promise<Uint8Array>
  commit?: () => void
  editingCell?: boolean
  jump?: (text: string, index: number) => void
  action?: (cmd: string) => void
  words?: number
  stats?: string
  saving?: boolean
  encoding?: string
}
export type UI = {
  b: Book
  p: Prefs
  dirty: () => void
  tick: () => void
  msg: (s: string) => void
  ask: (title: string, v?: string, opts?: string[]) => Promise<string | null>
  act: (a: string, b?: Book, d?: any) => any
  mode: string
  run: (fn: () => any) => void
}
export const templates = [
  {
    kind: 'docx',
    title: '会议纪要',
    sections: ['会议主题与参与人', '讨论要点', '决议与行动项', '跟进时间'],
    design: 0,
  },
  {
    kind: 'xlsx',
    design: 6,
    title: '月度预算',
    sections: ['预算金额', '实际支出', '剩余预算', '使用率'],
  },
  { kind: 'pptx', design: 7, title: '项目进展汇报', sections: ['本月成果', '关键进度', '下阶段安排'] },
  {
    kind: 'pwmap',
    design: 1,
    title: '项目规划',
    sections: ['目标与范围', '时间安排', '团队分工', '风险管理'],
  },
  {
    kind: 'docx',
    design: 2,
    title: '读书笔记',
    sections: ['书名与作者', '核心观点', '原文摘录', '我的思考'],
  },
  {
    kind: 'txt',
    design: 3,
    title: '每周计划',
    sections: ['本周目标', '优先处理', '日程安排', '回顾与总结'],
  },
  {
    kind: 'docx',
    design: 4,
    title: '研究报告',
    sections: ['摘要', '研究背景', '方法与发现', '结论与建议'],
  },
  { kind: 'pwmap', design: 5, title: '头脑风暴', sections: ['问题', '灵感', '资源', '下一步'] },
] as const
export function graph(title = '中心主题', labels: readonly string[] = [], p: Prefs = defaults): Graph {
  const nodes = [title, ...labels].map((label, i) => ({
    id: uid(),
    type: 'idea',
    position: { x: i ? 315 : 0, y: i ? (i - (labels.length + 1) / 2) * 116 : 0 },
    data: { label, color: i ? ['#dff3eb', '#dfebfa', '#fae8d5', '#f8dfdf'][(i - 1) % 4] : p.node },
  }))
  return {
    nodes,
    edges: nodes
      .slice(1)
      .map((n) => ({ id: uid(), source: nodes[0].id, target: n.id, type: p.lineStyle })),
  }
}
export const encode = (s: string) => strToU8(s)
export function decode(bytes: Uint8Array) {
  return new TextDecoder().decode(bytes)
}
export function imageURL(bytes: Uint8Array, k: Kind) {
  let t = ''
  for (let i = 0; i < bytes.length; i += 32000)
    t += String.fromCharCode(...bytes.subarray(i, i + 32000))
  return 'data:image/' + (k === 'svg' ? 'svg+xml' : k === 'jpg' ? 'jpeg' : k) + ';base64,' + btoa(t)
}
export const escapeXml = (s: string) =>
  s.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;')
export const xml = (s: string) => encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + s)
export const ns = 'http://schemas.openxmlformats.org/'
export function docx(p: Prefs, title = '', sections: readonly string[] = []) {
  const margin = Math.round(p.margin * 56.693),
    page = p.paper === 'A4' ? [11906, 16838] : [12240, 15840]
  const para = (t = '', size = p.size, col = '202a2b') =>
    '<w:p><w:pPr><w:spacing w:after="170" w:line="' +
    Math.round(p.line * 240) +
    '"/></w:pPr><w:r><w:rPr><w:color w:val="' +
    col +
    '"/><w:sz w:val="' +
    size * 2 +
    '"/></w:rPr><w:t>' +
    escapeXml(t) +
    '</w:t></w:r></w:p>'
  return zipSync({
    '[Content_Types].xml': xml(
      '<Types xmlns="' +
        ns +
        'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>',
    ),
    '_rels/.rels': xml(
      '<Relationships xmlns="' +
        ns +
        'package/2006/relationships"><Relationship Id="rId1" Type="' +
        ns +
        'officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
    ),
    'word/_rels/document.xml.rels': xml(
      '<Relationships xmlns="' +
        ns +
        'package/2006/relationships"><Relationship Id="rId1" Type="' +
        ns +
        'officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
    ),
    'word/styles.xml': xml(
      '<w:styles xmlns:w="' +
        ns +
        'wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="' +
        p.face +
        '" w:eastAsia="' +
        p.face +
        '" w:hAnsi="' +
        p.face +
        '"/><w:sz w:val="' +
        p.size * 2 +
        '"/></w:rPr></w:style></w:styles>',
    ),
    'word/document.xml': xml(
      '<w:document xmlns:w="' +
        ns +
        'wordprocessingml/2006/main"><w:body>' +
        (title
          ? para(title, 22) + sections.map((x) => para(x, 15, '197E72') + para()).join('')
          : para()) +
        '<w:sectPr><w:pgSz w:w="' +
        page[0] +
        '" w:h="' +
        page[1] +
        '"/><w:pgMar w:top="' +
        margin +
        '" w:bottom="' +
        margin +
        '" w:left="' +
        margin +
        '" w:right="' +
        margin +
        '"/></w:sectPr></w:body></w:document>',
    ),
  })
}
export function docInfo(bytes: Uint8Array) {
  const files = unzipSync(bytes, {
    filter: (f) =>
      /^word\/(document|pageweave|comments)\.xml$/.test(f.name) && f.originalSize < 50000000,
  })
  if (!files['word/document.xml']) throw Error('无法读取此 DOCX 的正文')
  const body = strFromU8(files['word/document.xml'])
  const extract = (xml: string) =>
    Array.from(
      new DOMParser().parseFromString(xml, 'text/xml').getElementsByTagName('w:p'),
      (n) => n.textContent || '',
    )
  const lines = extract(body)
  if (files['word/comments.xml']) lines.push(...extract(strFromU8(files['word/comments.xml'])))
  const embed = files['word/pageweave.xml']
    ? JSON.parse(
        new DOMParser().parseFromString(strFromU8(files['word/pageweave.xml']), 'text/xml')
          .documentElement.textContent!,
      )
    : undefined
  return {
    lines,
    embed,
    unsafe:
      /<w:(?:object|altChunk|ins |del |sdt>|cols [^>]*w:num="[2-9])|<wp:anchor|<mc:AlternateContent/.test(
        body,
      )
        ? '检测到复杂版式、修订或嵌入对象，建议另存副本并核对分页。'
        : '',
  }
}
export function embedMap(bytes: Uint8Array, g: Graph, png: Uint8Array, ratio: number) {
  const z = unzipSync(bytes),
    rel = 'word/_rels/document.xml.rels'
  const replace = (key: string, fn: (s: string) => string) => (z[key] = encode(fn(decode(z[key]))))
  z['word/pageweave.xml'] = xml('<map>' + escapeXml(JSON.stringify(g)) + '</map>')
  z['word/media/pageweave.png'] = new Uint8Array(png)
  replace('[Content_Types].xml', (s) =>
    s.includes('Extension="png"')
      ? s
      : s.replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>'),
  )
  if (!z[rel])
    z[rel] = xml('<Relationships xmlns="' + ns + 'package/2006/relationships"></Relationships>')
  replace(rel, (s) =>
    s.includes('Id="rIdPWMap"')
      ? s
      : s
          .replace(/<Relationships([^>]*)\/>/, '<Relationships$1></Relationships>')
          .replace(
            '</Relationships>',
            '<Relationship Id="rIdPWMap" Type="' +
              ns +
              'officeDocument/2006/relationships/image" Target="media/pageweave.png"/></Relationships>',
          ),
  )
  const cx = Math.round(Math.min(5143500, 6300000 / ratio)),
    cy = Math.round(cx * ratio),
    dim = 'cx="' + cx + '" cy="' + cy + '"'
  const drawing =
    '<w:p><w:r><w:drawing xmlns:wp="' +
    ns +
    'drawingml/2006/wordprocessingDrawing" xmlns:a="' +
    ns +
    'drawingml/2006/main" xmlns:pic="' +
    ns +
    'drawingml/2006/picture" xmlns:r="' +
    ns +
    'officeDocument/2006/relationships"><wp:inline><wp:extent ' +
    dim +
    '/><wp:docPr id="930101" name="PageWeave" descr="PageWeave"/><a:graphic><a:graphicData uri="' +
    ns +
    'drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="PageWeave"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPWMap"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ' +
    dim +
    '/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
  replace('word/document.xml', (s) =>
    s.includes('rIdPWMap')
      ? s.replace(/<w:drawing\b[\s\S]*?<\/w:drawing>/g, (x) =>
          x.includes('rIdPWMap') ? x.replace(/(?:cx="\d+" cy="\d+")/g, dim) : x,
        )
      : s.replace(/(<w:sectPr\b(?:(?!<w:sectPr)[\s\S])*?<\/w:sectPr>\s*)?<\/w:body>/, drawing + '$&'),
  )
  return zipSync(z)
}
