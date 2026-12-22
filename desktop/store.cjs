const { DatabaseSync } = require('node:sqlite')
const { randomUUID, createHash } = require('node:crypto')
const fs = require('node:fs')
const path = require('node:path')
const hash = (bytes) => createHash('sha256').update(bytes).digest('hex')
const supported = /\.(?:txt|docx|xlsx|pptx|pdf|pwmap|png|jpg|jpeg|svg)$/i
class Store {
  constructor(dir) {
    this.dir = dir
    fs.mkdirSync(dir, { recursive: true })
    this.db = new DatabaseSync(path.join(dir, 'pageweave.sqlite'))
    this.db.exec(
      'PRAGMA journal_mode=WAL; CREATE TABLE IF NOT EXISTS access(path TEXT PRIMARY KEY,folder INTEGER);CREATE TABLE IF NOT EXISTS history(id TEXT PRIMARY KEY,src TEXT,location TEXT,stamp INTEGER); CREATE TABLE IF NOT EXISTS drafts(id TEXT PRIMARY KEY,meta TEXT,bytes BLOB,stamp INTEGER);CREATE TABLE IF NOT EXISTS idx(path TEXT PRIMARY KEY,stamp TEXT,lines TEXT);',
    )
  }
  grant(f, folder = false) {
    const full = path.resolve(f)
    if (!folder && !supported.test(full)) throw Error('不支持该文件格式')
    this.db.prepare('INSERT OR REPLACE INTO access VALUES(?,?)').run(full, +folder)
    return full
  }
  check(f, folder = false) {
    const full = path.resolve(f)
    if (!this.db.prepare('SELECT path FROM access WHERE path=? AND folder=?').get(full, +folder))
      throw Error('请在打开对话框中选择文件或文件夹')
    return full
  }
  read(f) {
    f = this.check(f)
    const bytes = fs.readFileSync(f)
    return { path: f, bytes, hash: hash(bytes) }
  }
  save({ file, bytes, base, keep = 10, backup }) {
    const f = this.check(file),
      cur = fs.existsSync(f) ? fs.readFileSync(f) : null
    if ((cur ? hash(cur) : null) !== base) return { conflict: true }
    const id = randomUUID(),
      tmp = path.join(path.dirname(f), '.pw-' + id + '.tmp')
    try {
      fs.writeFileSync(tmp, bytes, { flag: 'wx', flush: true })
      if (cur) {
        const dir = backup ? this.check(backup, true) : path.join(this.dir, 'backups')
        fs.mkdirSync(dir, { recursive: true })
        const location = path.join(dir, 'pw-' + id + '.bak')
        fs.writeFileSync(location, cur, { flag: 'wx' })
        this.db.prepare('INSERT INTO history VALUES(?,?,?,?)').run(id, f, location, Date.now())
        if (!fs.existsSync(f) || hash(fs.readFileSync(f)) !== base) return { conflict: true }
        fs.renameSync(tmp, f)
      } else {
        fs.copyFileSync(tmp, f, fs.constants.COPYFILE_EXCL)
      }
      for (const old of this.history(f).slice(Math.max(1, keep))) {
        try {
          if (path.basename(old.location) === 'pw-' + old.id + '.bak')
            fs.rmSync(old.location, { force: true })
          this.db.prepare('DELETE FROM history WHERE id=?').run(old.id)
        } catch {}
      }
      this.db.prepare('DELETE FROM idx WHERE path=?').run(f)
      return { path: f, hash: hash(bytes) }
    } finally {
      fs.rmSync(tmp, { force: true })
    }
  }
  history(f) {
    return this.db
      .prepare('SELECT * FROM history WHERE src=? ORDER BY stamp DESC,rowid DESC')
      .all(this.check(f))
  }
  version(id) {
    const row = this.db.prepare('SELECT * FROM history WHERE id=?').get(id)
    return fs.readFileSync(row.location)
  }
  draft({ id, meta, bytes }) {
    this.db
      .prepare('INSERT OR REPLACE INTO drafts VALUES(?,?,?,?)')
      .run(id, JSON.stringify(meta), bytes, Date.now())
  }
  drafts() {
    return this.db
      .prepare('SELECT id,meta,stamp FROM drafts ORDER BY stamp DESC')
      .all()
      .map((x) => ({ ...x, ...JSON.parse(x.meta) }))
  }
  recover(id) {
    return this.db.prepare('SELECT bytes FROM drafts WHERE id=?').get(id)?.bytes
  }
  discard(id) {
    this.db.prepare('DELETE FROM drafts WHERE id=?').run(id)
  }
  list({ folder, ignore = '', deep = true }) {
    const root = this.check(folder, true),
      out = []
    const skip = [
      'node_modules',
      '.git',
      ...ignore
        .toLowerCase()
        .split(/[,，;\n]/)
        .map((i) => i.trim())
        .filter(Boolean),
    ]
    const walk = (dir) => {
      let items
      try {
        items = fs.readdirSync(dir, { withFileTypes: true })
      } catch {
        return
      }
      for (const item of items) {
        if (
          item.isSymbolicLink() ||
          item.name.startsWith('~$') ||
          skip.some((i) => item.name.toLowerCase().includes(i))
        )
          continue
        const file = path.join(dir, item.name)
        if (item.isDirectory() && deep) walk(file)
        else if (item.isFile() && supported.test(item.name)) {
          try {
            let stat = fs.statSync(file)
            out.push({
              path: this.grant(file),
              name: item.name,
              rel: path.relative(root, file),
              stamp: stat.size + '-' + stat.mtimeMs,
              size: stat.size,
              time: stat.mtimeMs,
            })
          } catch {}
        }
      }
    }
    this.db.exec('BEGIN')
    try {
      walk(root)
    } finally {
      this.db.exec('COMMIT')
    }
    return out
  }
  cache({ path: f, stamp, lines }) {
    this.check(f)
    if (lines) {
      this.db.prepare('INSERT OR REPLACE INTO idx VALUES(?,?,?)').run(f, stamp, JSON.stringify(lines))
      return
    }
    const x = this.db.prepare('SELECT lines FROM idx WHERE path=? AND stamp=?').get(f, stamp)
    return x && JSON.parse(x.lines)
  }
}
module.exports = { Store, hash, supported }
