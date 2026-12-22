const fs = require('fs'),
  path = require('path'),
  crypto = require('crypto')
const R = require('resedit'),
  asar = require('@electron/asar'),
  { execFileSync } = require('child_process')
const zip = require('7zip-bin').path7za
const meta = require('./package.json')
const stage = 'release/PageWeave',
  runtime = 'node_modules/electron/dist'
async function pack() {
  fs.mkdirSync(stage, { recursive: true })
  if (
    fs
      .readdirSync(stage)
      .some(
        (name) =>
          !['PageWeave.exe', 'NOTICES.txt', 'OFL.txt'].includes(name) &&
          !fs.existsSync(path.join(runtime, name)),
      )
  )
    throw Error('请使用独立的 release/PageWeave 构建目录')
  fs.mkdirSync('work/bundle', { recursive: true })
  for (const folder of ['desktop', 'dist'])
    fs.cpSync(folder, 'work/bundle/' + folder, { recursive: true })
  const { name, productName, version, main } = meta
  fs.writeFileSync('work/bundle/package.json', JSON.stringify({ name, productName, version, main }))
  fs.cpSync(runtime, stage, {
    recursive: true,
    filter: (src) => !['electron.exe', 'default_app.asar'].includes(path.basename(src)),
  })
  await asar.createPackage('work/bundle', stage + '/resources/app.asar')
  const exe = R.NtExecutable.from(fs.readFileSync(runtime + '/electron.exe'), { ignoreCert: true })
  const res = R.NtExecutableResource.from(exe)
  const ico = R.Data.IconFile.from(fs.readFileSync('assets/icon.ico'))
  R.Resource.IconGroupEntry.replaceIconsForResource(
    res.entries,
    1,
    1033,
    ico.icons.map((i) => i.data),
  )
  const vi = R.Resource.VersionInfo.fromEntries(res.entries)[0]
  const [major, minor, patch] = version.split('.').map(Number)
  vi.setFileVersion(major, minor, patch, 0, 1033)
  vi.setProductVersion(major, minor, patch, 0, 1033)
  vi.setStringValues(
    { lang: 1033, codepage: 1200 },
    {
      FileDescription: '页间 PageWeave',
      ProductName: 'PageWeave',
      CompanyName: 'PageWeave',
      InternalName: 'PageWeave',
      OriginalFilename: 'PageWeave.exe',
    },
  )
  vi.outputToResourceEntries(res.entries)
  res.outputResource(exe)
  fs.writeFileSync(stage + '/PageWeave.exe', Buffer.from(exe.generate()))
  await new Promise((resolve) => setTimeout(resolve, 500))
  if (process.argv.includes('--dir')) return
  for (const file of ['OFL.txt', 'NOTICES.txt']) fs.copyFileSync('dist/' + file, stage + '/' + file)
  const files = fs.readdirSync(stage, { recursive: true })
  const output = files
    .filter((f) => fs.statSync(path.join(stage, f)).isFile())
    .map((f) => 'Delete "$INSTDIR\\' + f + '"')
  for (const f of files.reverse())
    if (fs.statSync(path.join(stage, f)).isDirectory()) output.push('RMDir "$INSTDIR\\' + f + '"')
  fs.writeFileSync('work/uninstall-files.nsh', '\ufeff' + output.join('\r\n'))
  execFileSync(zip, ['a', '-tzip', '-mx=3', 'PageWeave-Portable-x64.zip', 'PageWeave'], {
    cwd: 'release',
    stdio: 'inherit',
  })
  if (!fs.existsSync('work/nsis/makensis.exe')) {
    if (!fs.existsSync('work/nsis.7z')) {
      const r = await fetch(
        'https://npmmirror.com/mirrors/electron-builder-binaries/nsis-3.0.4.1/nsis-3.0.4.1.7z',
      )
      fs.writeFileSync('work/nsis.7z', Buffer.from(await r.arrayBuffer()))
    }
    if (
      crypto.createHash('sha256').update(fs.readFileSync('work/nsis.7z')).digest('hex') !==
      '9877df902530f96357d13a7a31ae2b9df67f48b11ffc9a1700a7c961574ec5fa'
    )
      throw Error('NSIS archive mismatch')
    execFileSync(zip, ['x', 'work/nsis.7z', '-owork/nsis', '-y'])
  }
  execFileSync('work/nsis/makensis.exe', ['/INPUTCHARSET', 'UTF8', '/V2', 'installer.nsi'], {
    stdio: 'inherit',
  })
}
pack().catch((e) => {
  console.error(e)
  process.exitCode = 1
})
