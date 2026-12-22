const { Store } = require('../desktop/store.cjs')
const assert = require('node:assert/strict'),
  fs = require('node:fs'),
  path = require('node:path'),
  os = require('node:os')
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'pageweave-'))
const store = new Store(dir)
try {
  const file = store.grant(path.join(dir, '样例.txt')),
    bytes = (s) => Buffer.from(s)
  const save = (base, s) => store.save({ file, base, bytes: bytes(s), keep: 2 })
  const a = save(null, '甲')
  store.draft({ id: 'one', bytes: bytes('乙'), meta: { name: '例' } })
  assert.equal(store.read(file).bytes.toString(), '甲')
  const b = save(a.hash, '乙')
  assert.equal(String(store.version(store.history(file)[0].id)), '甲')
  fs.writeFileSync(file, '外部')
  assert.equal(save(b.hash, '丙').conflict, true)
  assert.equal(store.read(file).bytes.toString(), '外部')
  save(store.read(file).hash, '一')
  save(store.read(file).hash, '二')
  assert.equal(store.history(file).length, 2)
  store.db.close()
  const reopen = new Store(dir)
  assert.equal(Buffer.from(reopen.recover('one')).toString(), '乙')
  reopen.discard('one')
  assert.equal(reopen.drafts().length, 0)
  reopen.db.close()
  console.log('OK: draft persistence, manual save, external change, history rotation')
} finally {
  fs.rmSync(dir, { recursive: true, force: true })
}
