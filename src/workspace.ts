import {
  api,
  defaults,
  docInfo,
  docx,
  encode,
  decode,
  ext,
  editableKinds,
  graph,
  nameOf,
  types,
  uid,
  templates,
  stem,
  type Book,
  type Kind,
  type Graph,
  type Source,
  type Prefs,
} from './core'
import { analyze, blankPdf } from './pdf'
import { newOffice, officeWarning, officeLines } from './officeData'
const read = (key: string, init: any) => {
  try {
    return JSON.parse(localStorage.getItem(key) || 'null') ?? init
  } catch {
    return init
  }
}
const write = (key: string, data: any) => localStorage.setItem(key, JSON.stringify(data))
const pause = (ms = 100) => new Promise((r) => setTimeout(r, ms))
export class Workspace {
  p: Prefs = { ...defaults, ...read('prefs', {}) }
  tabs: Book[] = []
  chosen = ''
  other = ''
  side = 'home'
  mode = '标准'
  modeSidebar = false
  get sideHidden() {
    return this.mode === '标准' ? this.p.sideHidden : !this.modeSidebar
  }
  setSidebar(hidden: boolean) {
    if (this.sideHidden === hidden) return
    if (this.mode === '标准') this.settings({ sideHidden: hidden })
    else {
      this.modeSidebar = !hidden
      this.tick()
    }
  }
  dialog = ''
  menu = ''
  prompt: any = null
  tip = ''
  toast: any
  root = read('root', '')
  recent: { path: string; time: number }[] = read('recent', [])
  stars: string[] = read('stars', [])
  last: string[] = read('last', [])
  files: any[] = []
  drafts: any[] = []
  history: any[] = []
  hits: any[] = []
  query = ''
  busy = ''
  indexJob = 0
  refs: any[] = read('refs', [])
  dataDir = ''
  tick = () => {}
  get active() {
    return this.tabs.find((t) => t.id === this.chosen)
  }
  get split() {
    return this.tabs.find((t) => t.id === this.other)
  }
  msg = (s: string) => {
    this.tip = s
    clearTimeout(this.toast)
    this.toast = setTimeout(() => {
      this.tip = ''
      this.tick()
    }, 4400)
    this.tick()
  }
  run = (fn: () => any) => {
    Promise.resolve()
      .then(fn)
      .catch((e) => {
        console.error(e)
        this.msg(String(e.message || e).replace(/^Error invoking remote method 'desk': Error: /, ''))
      })
  }
  settings = (patch: Partial<Prefs>) => {
    this.p = { ...this.p, ...patch }
    write('prefs', this.p)
    if (patch.scale) api('zoom', this.p.scale / 100)
    if ('period' in patch || 'autosave' in patch) this.schedule()
    this.tick()
  }
  timer: any
  schedule() {
    clearInterval(this.timer)
    if (this.p.autosave)
      this.timer = setInterval(
        () => {
          for (const b of this.tabs)
            if (b.rev > b.saved && !b.saving && !b.conflict && !b.editingCell)
              this.run(() =>
                this.p.target === 'file' && b.path && !b.unsafe
                  ? this.save(b, false, true)
                  : this.draft(b),
              )
        },
        Math.max(1, this.p.period) * 1000,
      )
  }
  ask = (title: string, v?: string, opts?: string[]) =>
    new Promise<string | null>((resolve) => {
      if (this.prompt) {
        resolve(null)
        return
      }
      this.prompt = { title, v, opts, resolve }
      this.tick()
    })
  answer = (s: string | null) => {
    const x = this.prompt
    this.prompt = null
    this.tick()
    x?.resolve(s)
  }
  dirty = (b: Book) => {
    b.rev++
    this.tick()
  }
  remember(path: string) {
    if (!path) return
    this.recent = [{ path, time: Date.now() }, ...this.recent.filter((f) => f.path !== path)].slice(
      0,
      this.p.count,
    )
    write('recent', this.recent)
  }
  star(path: string) {
    this.stars = this.stars.includes(path)
      ? this.stars.filter((x) => x !== path)
      : [...this.stars, path]
    write('stars', this.stars)
    this.tick()
  }
  select = (b?: Book, split = false) => {
    if (!b) {
      this.side = 'home'
      this.chosen = ''
      this.other = ''
      this.mode = '标准'
    } else {
      if (this.other === b.id) {
        this.other = this.chosen
      } else if (split && this.chosen !== b.id) this.other = this.chosen
      this.chosen = b.id
      if (this.side === 'home') this.side = 'files'
      if (this.mode === '画布' && b.kind !== 'pwmap') this.mode = '标准'
    }
    this.menu = ''
    this.tick()
  }
  add = (b: Book, split = false) => {
    this.tabs.push(b)
    this.select(b, split || this.p.openAs === 'split')
    return b
  }
  make(kind: Kind, name: string, bytes: Uint8Array, path = '', base: string | null = null): Book {
    let b: Book = {
      kind,
      id: uid(),
      path,
      base,
      name,
      bytes,
      rev: path ? 0 : 1,
      draft: -1,
      saved: 0,
      editKey: 0,
      zoom: kind === 'pdf' ? this.p.zoom : 100,
    }
    if (kind === 'txt') {
      if (bytes[0] === 255 && bytes[1] === 254) {
        b.text = new TextDecoder('utf-16le').decode(bytes)
        b.encoding = 'utf16'
      } else {
        try {
          b.text = new TextDecoder('utf-8', { fatal: true }).decode(bytes)
          if (bytes[0] === 239 && bytes[1] === 187 && bytes[2] === 191) b.encoding = 'bom'
        } catch {
          b.text = new TextDecoder('gb18030').decode(bytes)
          b.unsafe = '文件并非 UTF-8，将以 UTF-8 另存副本。'
        }
      }
      if (b.text.includes('\r\n')) b.encoding = (b.encoding || '') + '-crlf'
      b.text = b.text.replaceAll('\r\n', '\n')
    }
    if (kind === 'pwmap') {
      const g = JSON.parse(decode(bytes))
      if (!Array.isArray(g.nodes) || !Array.isArray(g.edges)) throw Error('无效的思维导图')
      b.graph = g
    }
    if (kind === 'docx') {
      const info = docInfo(bytes)
      b.unsafe = info.unsafe
      b.embed = info.embed
      b.words = info.lines.join('').length
    }
    if (kind === 'xlsx' || kind === 'pptx') b.unsafe = officeWarning(bytes, kind)
    return b
  }
  async create(kind: Kind, index?: number, g?: Graph) {
    const t = index === undefined ? null : templates[index]
    const prefix =
      t?.title ||
      '未命名' + ({ pwmap: '导图', txt: '文本', xlsx: '表格', pptx: '演示文稿' }[kind] || '文档')
    let n = 1
    while (this.tabs.some((x) => x.name === prefix + (n === 1 ? '' : ' ' + n) + '.' + kind)) n++
    const name = prefix + (n === 1 ? '' : ' ' + n) + '.' + kind
    const bytes =
      kind === 'xlsx' || kind === 'pptx'
        ? newOffice(kind, !!t)
        : kind === 'docx'
          ? docx(this.p, t?.title, t?.sections)
          : kind === 'pdf'
            ? await blankPdf(this.p.paper === 'Letter')
            : kind === 'pwmap'
              ? encode(JSON.stringify(g || graph(t?.title, t?.sections, this.p)))
              : encode(t ? t.title + '\n\n' + t.sections.map((x) => '□ ' + x).join('\n\n') : '')
    return this.add(this.make(kind, name, bytes))
  }
  async open(file: string, split = false) {
    const old = this.tabs.find((b) => b.path.toLowerCase() === file.toLowerCase())
    if (old) {
      this.select(old, split)
      return old
    }
    const record = await api('read', file)
    const b = this.make(ext(file), nameOf(file), record.bytes, file, record.hash)
    this.remember(file)
    this.add(b, split)
    if (b.unsafe) this.msg(b.unsafe)
    if (b.graph) this.references(b)
    return b
  }
  async pick() {
    for (const file of await api('pick', { multiple: true, start: this.root || this.p.start }))
      await this.open(file)
  }
  async folder() {
    const [folder] = await api('pick', { folder: true, start: this.root || this.p.start })
    if (!folder) return
    this.root = folder
    write('root', folder)
    this.side = 'files'
    this.setSidebar(false)
    this.tick()
    await this.refresh()
  }
  async refresh() {
    this.files = this.root
      ? await api('list', { folder: this.root, ignore: this.p.ignore, deep: this.p.deep })
      : []
    this.tick()
  }
  async bytes(b: Book) {
    if (b.kind === 'txt') {
      const str = b.encoding?.includes('crlf') ? b.text!.replaceAll('\n', '\r\n') : b.text!
      if (b.encoding?.startsWith('utf16'))
        return new Uint8Array(
          Uint16Array.from(('\ufeff' + str).split(''), (x) => x.charCodeAt(0)).buffer,
        )
      return encode((b.encoding?.startsWith('bom') ? '\ufeff' : '') + str)
    }
    if (b.graph) return encode(JSON.stringify(b.graph))
    if (b.serialize) return b.serialize()
    return b.bytes
  }
  async draft(b: Book) {
    if (b.rev === b.draft || b.saving) return
    b.commit?.()
    const { id, kind, path, name, rev, base } = b
    b.saving = true
    try {
      this.drafts = await api('draft', {
        id,
        meta: { kind, path, name, base },
        bytes: await this.bytes(b),
      })
      b.draft = rev
    } finally {
      b.saving = false
      this.tick()
    }
  }
  async save(b = this.active, as = false, auto = false) {
    if (!b || !editableKinds.includes(b.kind)) return false
    if (b.saving) {
      if (!auto) this.msg('正在保存，请稍后再试')
      return false
    }
    b.commit?.()
    const rev = b.rev
    b.saving = true
    this.tick()
    try {
      if (b.path && b.unsafe && !as) {
        if (auto) return false
        if (!(await this.ask(b.unsafe, undefined, ['另存副本']))) return false
        as = true
      }
      const options = {
        keep: this.p.keep,
        backup: this.p.backup,
        base: b.base,
        start: b.path?.slice(0, -b.name.length) || this.root || this.p.start,
      }
      const bytes = await this.bytes(b)
      const result = await api('save', {
        ...options,
        bytes,
        name: as && b.path ? stem(b.name) + ' - 副本.' + b.kind : b.name,
        file: as ? '' : b.path,
        avoid: as ? b.path : '',
      })
      if (!result) return false
      if (result.conflict) {
        b.conflict = true
        b.saving = false
        await this.draft(b)
        if (
          await this.ask('磁盘上的文件已被修改。已保留本地草稿，另存副本可保留两份内容。', undefined, [
            '另存副本',
          ])
        )
          return this.save(b, true)
        return false
      }
      b.path = result.path
      b.name = nameOf(result.path)
      b.base = result.hash
      b.saved = rev
      b.conflict = false
      this.remember(b.path)
      if (b.graph) this.references(b)
      this.drafts = await api('discard', b.id)
      if (this.root) this.run(() => this.refresh())
      if (!auto) this.msg('已保存  ' + b.name)
      return true
    } finally {
      b.saving = false
      this.tick()
    }
  }
  async output(name: string, bytes: Uint8Array) {
    const result = await api('save', {
      name,
      bytes,
      keep: this.p.keep,
      backup: this.p.backup,
      start: this.root || this.p.start,
    })
    if (result?.conflict) throw Error('导出目标已被修改')
    if (result) {
      this.msg('已导出  ' + nameOf(result.path))
      if (this.root) await this.refresh()
    }
  }
  async recover(d: any) {
    const old = this.tabs.find((b) => b.id === d.id)
    this.dialog = ''
    if (old) return this.select(old)
    const b = this.make(d.kind, d.name, await api('recover', d.id), d.path, d.base)
    b.id = d.id
    b.rev = 1
    b.draft = 1
    if (this.tabs.some((t) => t.path === d.path)) {
      b.path = ''
      b.base = null
    }
    this.add(b)
  }
  async close(b: Book) {
    if (b.saving) {
      this.msg('文件正在保存')
      return false
    }
    if (b.rev > b.saved) {
      const a = await this.ask('保存对“' + b.name + '”的修改？', undefined, [
        '保存',
        '保留草稿',
        '放弃修改',
      ])
      if (!a) return false
      if (a === '保存' && (!(await this.save(b)) || b.rev > b.saved)) return false
      if (a === '保留草稿') await this.draft(b)
      if (a === '放弃修改') this.drafts = await api('discard', b.id)
    }
    this.tabs = this.tabs.filter((t) => t.id !== b.id)
    if (this.other === b.id) this.other = ''
    if (this.chosen === b.id) {
      this.chosen = this.other || this.tabs.at(-1)?.id || ''
      this.other = ''
    }
    if (!this.chosen) {
      this.mode = '标准'
      this.side = 'home'
    }
    this.tick()
    return true
  }
  async quit() {
    const last = this.tabs.map((x) => x.path).filter(Boolean)
    for (const b of this.tabs.filter((x) => x.rev > x.saved || x.saving)) {
      if (!(await this.close(b))) return
      if (b.path && !last.includes(b.path)) last.push(b.path)
    }
    if (last.length) write('last', last)
    await api('window', 'quit')
  }
  async restore() {
    for (const f of this.last) {
      try {
        await this.open(f)
      } catch {
        this.msg('无法恢复 ' + nameOf(f))
      }
    }
  }
  async boot() {
    const info = await api('boot')
    this.dataDir = info.dir
    this.drafts = info.drafts
    this.schedule()
    await api('zoom', this.p.scale / 100)
    if (!this.root) this.root = this.p.start
    if (this.root) this.run(() => this.refresh())
    if (info.files.length) for (const f of info.files) await this.open(f)
    else if (this.p.restore) await this.restore()
    if (this.drafts.length) this.dialog = '恢复草稿'
    this.tick()
  }
  async lines(f: string, bytes?: Uint8Array): Promise<string[]> {
    const kind = ext(f)
    if (!editableKinds.includes(kind)) return []
    const data = bytes || (await api('read', f)).bytes
    if (kind === 'txt') return this.make(kind, '', data).text!.split('\n')
    if (kind === 'docx') return docInfo(data).lines
    if (kind === 'xlsx' || kind === 'pptx') return officeLines(data, kind).map((x) => x.text)
    if (kind === 'pdf') return (await analyze(data)).map((p) => p.text)
    return JSON.parse(decode(data)).nodes.map((n) =>
      [n.data.label, n.data.note, n.data.source?.quote].join(' '),
    )
  }
  async search(q: string) {
    this.query = q
    this.hits = []
    const job = ++this.indexJob
    this.busy = ''
    this.tick()
    if (!q.trim()) return
    await pause(220)
    if (job !== this.indexJob) return
    const term = q.toLowerCase(),
      files = [...this.files]
    for (const t of this.tabs)
      if (!files.some((f) => f.path && f.path === t.path))
        files.push({ name: t.name, path: t.path, id: t.id })
    this.busy = '正在搜索'
    for (const f of files) {
      if (job !== this.indexJob) return
      const b = this.tabs.find((t) => t.id === f.id || (f.path && t.path === f.path))
      try {
        const hit = f.name.toLowerCase().includes(term)
        let lines: string[] = !b && f.stamp ? await api('cache', f) : null
        if (!lines) {
          lines = await this.lines(f.name, b ? await this.bytes(b) : (await api('read', f.path)).bytes)
          if (!b && f.stamp) await api('cache', { ...f, lines })
        }
        if (job !== this.indexJob) return
        if (hit) this.hits.push({ ...f, index: -1 })
        lines.forEach((s, index) => {
          const pos = s.toLowerCase().indexOf(term)
          if (pos >= 0)
            this.hits.push({ ...f, index, excerpt: s.slice(Math.max(0, pos - 12), pos + 40), text: q })
        })
      } catch {
        if (job === this.indexJob && f.name.toLowerCase().includes(term))
          this.hits.push({ ...f, index: -1 })
      }
      this.tick()
    }
    if (job === this.indexJob) {
      this.busy = this.hits.length ? '' : '没有匹配的内容'
      this.tick()
    }
  }
  async locate(hit: any) {
    const b = hit.id ? this.tabs.find((t) => t.id === hit.id) : await this.open(hit.path, !!hit.split)
    if (!b) return
    if (hit.id) this.select(b, !!hit.split)
    if (hit.index >= 0) {
      for (let i = 0; !b.jump && i < 30; i++) await pause()
      await pause(90)
      b.jump?.(hit.text, hit.index)
    }
  }
  references(b: Book) {
    if (!b.path || !b.graph) return
    this.refs = this.refs.filter((r) => r.map !== b.path)
    b.graph.nodes.forEach((n, index) => {
      if (n.data.source) this.refs.push({ map: b.path, index, label: n.data.label, ...n.data.source })
    })
    write('refs', this.refs)
  }
  async cite(b: Book, s: Source) {
    if (!b.path || b.rev > b.saved) {
      if (!(await this.save(b))) return
    }
    const lines = await this.lines(b.name, await this.bytes(b))
    if (s.page === undefined)
      s.index = Math.max(
        0,
        lines.findIndex((l) => l.includes(s.quote)),
      )
    s.file = b.path
    s.context = lines[s.index]
    let map = this.tabs.find((t) => t.id === this.other && t.graph) || this.tabs.find((t) => t.graph)
    if (!map) {
      map = await this.create('pwmap')
      this.other = b.id
    } else this.select(map, true)
    const g = map.graph!,
      parent = g.nodes[0]
    const id = uid()
    g.nodes = g.nodes.concat({
      id,
      type: 'idea',
      position: {
        x: (parent?.position.x || 0) + 300,
        y: (parent?.position.y || 0) + Math.max(0, g.nodes.length - 1) * 132,
      },
      data: { source: s, label: s.quote.slice(0, 48), color: '#deedfb' },
    })
    if (parent)
      g.edges = g.edges.concat({ id: uid(), source: parent.id, target: id, type: this.p.lineStyle })
    this.dirty(map)
    setTimeout(() => map?.action?.('fit'), 240)
  }
  async source(b: Book, n: any) {
    const s: Source = n.data.source
    const f = await this.open(s.file, true)
    const lines = await this.lines(s.file, await this.bytes(f))
    let index = s.index
    if (!lines[index]?.includes(s.quote)) {
      let next = lines.findIndex((x) => x.includes(s.quote))
      if (next >= 0) index = next
      else if (lines[index]) {
        const updated = await this.ask(
          '原文已变化。核对新摘录后确认更新，取消可保留原文。',
          lines[index],
        )
        if (updated) {
          if (n.data.label === s.quote.slice(0, 48)) n.data.label = updated.slice(0, 48)
          s.quote = updated
          s.context = lines[index]
          this.dirty(b)
        }
      } else this.msg('找不到对应段落，已保留原摘录')
    }
    await this.locate({ id: f.id, index, text: s.quote, split: true })
  }
}
