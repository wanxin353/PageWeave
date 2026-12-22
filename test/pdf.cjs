const fs = require('node:fs'),
  assert = require('node:assert/strict')
fs.mkdirSync('work', { recursive: true })
global.fetch = async (url) =>
  new Response(
    fs.readFileSync(
      url.endsWith('.ttf')
        ? 'node_modules/@reogrid/font-sc/NotoSansSC-Regular.ttf'
        : 'node_modules/@embedpdf/pdfium/dist/pdfium.wasm',
    ),
  )
require('esbuild').buildSync({
  entryPoints: ['src/pdf.ts'],
  bundle: true,
  platform: 'node',
  packages: 'external',
  outfile: 'work/engine.cjs',
})
const { analyze, modify, blankPdf } = require('../work/engine.cjs')
;(async () => {
  const b = await blankPdf()
  const a = await modify(b, 0, { kind: 'text', x: 80, y: 700, text: '周一开会' })
  const page = (await analyze(a))[0]
  console.log(page)
  const obj = page.objects[0]
  const c = await modify(a, 0, { kind: 'edit', obj, x: 80, y: 700, text: '周三开会' })
  const latest = (await analyze(c))[0]
  console.log(latest)
  assert.match(latest.text, /周三开会/)
  assert.doesNotMatch(latest.text, /周一开会/)
  const merged = await modify(c, 0, { kind: 'merge', bytes: b })
  assert.equal((await analyze(merged)).length, 2)
  fs.writeFileSync('work/sample.pdf', c)
})()
