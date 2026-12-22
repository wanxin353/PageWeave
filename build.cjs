const fs = require('node:fs'),
  esbuild = require('esbuild')
fs.mkdirSync('dist', { recursive: true })
const assets = {
  'index.html': 'src/index.html',
  'regular.ttf': 'node_modules/@reogrid/font-sc/NotoSansSC-Regular.ttf',
  'bold.ttf': 'node_modules/@reogrid/font-sc/NotoSansSC-Bold.ttf',
  'OFL.txt': 'node_modules/@reogrid/font-sc/OFL.txt',
  'pdfium.wasm': 'node_modules/@embedpdf/pdfium/dist/pdfium.wasm',
  'harfbuzz.wasm': 'node_modules/@docx-editor.dev/core/dist/harfbuzz.wasm',
  'icon.png': 'assets/icon.png',
}
for (const [target, source] of Object.entries(assets)) fs.copyFileSync(source, 'dist/' + target)
const fontRoot = 'node_modules/@docx-editor.dev/fonts'
fs.mkdirSync('dist/assets', { recursive: true })
for (const f of fs.readdirSync(fontRoot + '/assets').filter((n) => /\.(ttf|otf)$/.test(n)))
  fs.copyFileSync(fontRoot + '/assets/' + f, 'dist/assets/' + f)
// The pinned grid only reads stored values. Feed the same calculation to painting,
// copying and search as we use when writing OOXML. Never edit node_modules.
const gridValues = {
  name: 'pageweave-formulas',
  setup(build) {
    let patched = 0,
      notices = 0
    const calc = JSON.stringify(require('path').resolve('src/calc.ts').replaceAll('\\', '/'))
    build.onLoad(
      { filter: /[\\/]@xlsx-editor\.dev[\\/]core[\\/]dist[\\/]chunk-.*\.js$/ },
      ({ path }) => {
        let code = fs.readFileSync(path, 'utf8')
        const warning =
          'sheetStale(index, part.root) && (sheetIndex(part).formulas > 0 || sheetMayHoldFormula(part))'
        if (code.includes(warning)) {
          notices++
          code =
            'import { needsCalculation } from ' +
            calc +
            ';\n' +
            code.replace(
              warning,
              '(sheetIndex(part).formulas > 0 ? needsCalculation(pkg,index,part) : sheetStale(index, part.root) && sheetMayHoldFormula(part))',
            )
        }
        const marker = 'function cellValue(pkg, index2, cell, stale) {'
        if (!code.includes(marker)) return { contents: code }
        patched++
        return {
          contents:
            'import { computedValue } from ' +
            calc +
            ';\n' +
            code.replace(
              marker,
              marker +
                '\n if (cellHasFormula(cell)) { const result=computedValue(pkg,index2,cell); if (result) return {value:result,formula:true,stale:false}; }',
            ),
        }
      },
    )
    build.onEnd(() => {
      if (patched !== 1 || notices !== 1) throw Error('请检查表格引擎的公式显示接口')
    })
  },
}
// The full editor in 2.46.0 does not forward children to its public Toolbar.
// Expose the slot without replacing the rest of the packaged editing UI.
// Also set the East Asian slot when the user explicitly applies a Chinese
// family. Leave imported runs, styles and Latin-only commands untouched.
const wordFonts = {
  name: 'pageweave-word-fonts',
  setup(build) {
    const fonts = JSON.stringify(require('path').resolve('src/wordFonts.ts').replaceAll('\\', '/'))
    let toolbar = 0,
      command = 0
    build.onLoad(
      { filter: /[\\/]@docx-editor\.dev[\\/](react|core)[\\/]dist[\\/]chunk-.*\.m?js$/ },
      ({ path }) => {
        const src = fs.readFileSync(path, 'utf8')
        const props = 'writeLockStatus:Be===false'
        const mark = 'localName:"rFonts",attributes:{\nascii:n,hAnsi:n}'
        if (src.includes(props)) {
          toolbar++
          return { contents: src.replace(props, props + ',children:t.toolbarChildren') }
        }
        if (src.includes(mark)) {
          command++
          return {
            contents:
              'import { chineseFont as pwChineseFont } from ' +
              fonts +
              ';\n' +
              src.replace(
                mark,
                'localName:"rFonts",attributes:{ascii:n,hAnsi:n,...(pwChineseFont(n)?{eastAsia:n}:{})}',
              ),
          }
        }
      },
    )
    build.onEnd(() => {
      if (toolbar !== 1 || command !== 1) throw Error('请检查 Word 编辑器的字体菜单和东亚字体接口')
    })
  },
}
async function build() {
  const result = await esbuild.build({
    plugins: [gridValues, wordFonts],
    entryPoints: ['src/app.tsx'],
    bundle: true,
    minify: true,
    metafile: true,
    format: 'esm',
    target: 'chrome140',
    outdir: 'dist',
    loader: {
      '.xlsx': 'binary',
      '.pptx': 'binary',
      '.woff2': 'dataurl',
      '.svg': 'dataurl',
      '.wasm': 'file',
    },
    external: ['node:*'],
    legalComments: 'eof',
    define: { 'process.env.NODE_ENV': '"production"' },
  })
  const pkgs = new Set(
    Object.keys(result.metafile.inputs)
      .filter((p) => p.startsWith('node_modules/'))
      .map((p) => p.match(/^node_modules\/(?:@[^/]+\/)?[^/]+/)[0]),
  )
  let notices = ''
  for (const dir of [...pkgs].sort()) {
    if (!fs.existsSync(dir + '/package.json')) continue
    const pkg = JSON.parse(fs.readFileSync(dir + '/package.json', 'utf8'))
    notices += '\n\n' + pkg.name + ' ' + pkg.version + '  ' + pkg.license + '\n'
    for (const f of fs
      .readdirSync(dir)
      .filter((f) => /^(licen[sc]e|notice|third_party_notices)(\.md|\.txt)?$/i.test(f)))
      notices += fs.readFileSync(dir + '/' + f, 'utf8') + '\n'
  }
  for (const file of [
    '@embedpdf/pdfium/LICENSE.pdfium',
    '@docx-editor.dev/core/licenses/HarfBuzz-COPYING.txt',
    '@docx-editor.dev/core/licenses/MaterialSymbols-NOTICE.md',
    '@docx-editor.dev/core/licenses/ECMA-376.md',
  ])
    notices += '\n' + file + '\n' + fs.readFileSync('node_modules/' + file, 'utf8')
  for (const kind of ['xlsx', 'pptx']) {
    const folder = 'node_modules/@' + kind + '-editor.dev/core/licenses/'
    for (const f of fs.readdirSync(folder).filter((n) => n.endsWith('.txt')))
      notices += '\n' + folder + f + '\n' + fs.readFileSync(folder + f, 'utf8')
  }
  fs.writeFileSync('dist/NOTICES.txt', notices)
  for (const f of fs.readdirSync(fontRoot + '/licenses'))
    fs.appendFileSync(
      'dist/NOTICES.txt',
      '\n' + f + '\n' + fs.readFileSync(fontRoot + '/licenses/' + f, 'utf8'),
    )
  fs.appendFileSync(
    'dist/NOTICES.txt',
    '\nPageWeave extends @xlsx-editor.dev/core at build time to calculate a subset of spreadsheet formulas.\n' +
      'PageWeave adapts @docx-editor.dev/react and @docx-editor.dev/core at build time for toolbar customization and East Asian font selection.\n',
  )
}
build().catch((e) => {
  console.error(e)
  process.exitCode = 1
})
