const { _electron } = require('playwright-core')
const fs = require('node:fs'),
  path = require('node:path'),
  assert = require('node:assert/strict')
const { execFileSync, execFile } = require('node:child_process')
const invoke = require('node:util').promisify(execFile)
const pkg = path.resolve('release/PageWeave-Portable-x64.zip')
const dir = path.resolve('work/verify-' + Date.now())
fs.mkdirSync(dir, { recursive: true })
execFileSync(require('7zip-bin').path7za, ['x', pkg, '-o' + dir, '-y'])
const exe = path.join(dir, 'PageWeave/PageWeave.exe')
const user = path.join(dir, 'profile')
const docFile = path.join(dir, '验证.txt')
fs.writeFileSync(docFile, '验证文件关联')
assert.deepEqual(
  fs.readFileSync(path.join(dir, 'PageWeave/resources/app.asar')),
  fs.readFileSync('release/PageWeave/resources/app.asar'),
)
;(async () => {
  const app = await _electron.launch({
    executablePath: exe,
    args: ['--user-data-dir=' + user, '--force-device-scale-factor=1'],
    timeout: 28000,
  })
  try {
    const page = await app.firstWindow()
    page.setDefaultTimeout(8000)
    // DOM visibility alone misses a fully loaded renderer inside a hidden Windows window.
    const windowState = () =>
      app.evaluate(({ BrowserWindow }) => {
        const wins = BrowserWindow.getAllWindows()
        const win = wins[0]
        return {
          count: wins.length,
          visible: win.isVisible(),
          minimized: win.isMinimized(),
          crashed: win.webContents.isCrashed(),
        }
      })
    const visible = { count: 1, visible: true, minimized: false, crashed: false }
    await page.locator('.home').waitFor()
    assert.deepEqual(await windowState(), visible)
    await page.getByTitle('设置', { exact: true }).click()
    await page.locator('.settings').waitFor()
    await page.keyboard.press('Escape')
    await page.locator('.settings').waitFor({ state: 'hidden' })
    // Exercise foreground/minimized restoration without routing the user's
    // keyboard into the temporary text file while the test is running.
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setFocusable(false))
    const relaunch = async (...args) => {
      await invoke(exe, ['--user-data-dir=' + user, ...args], { timeout: 12000 })
      for (let i = 0; i < 40; i++) {
        const state = await windowState()
        if (state.visible && !state.minimized) break
        await page.waitForTimeout(80)
      }
      assert.deepEqual(await windowState(), visible)
    }
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].hide())
    assert.equal((await windowState()).visible, false)
    await relaunch()
    await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].minimize())
    await page.waitForTimeout(400)
    assert.equal((await windowState()).minimized, true)
    await relaunch(docFile)
    await page.locator('.plain').waitFor()
    assert.equal(await page.locator('.plain').inputValue(), '验证文件关联')
    const click = (title) => page.getByTitle(title, { exact: true }).click()
    await click('收起侧边栏')
    await click('收起顶部工具栏')
    const surface = await page.locator('.plain').boundingBox()
    assert.equal(surface.x, 0)
    assert.equal(surface.y, 0)
    await page.locator('.plain').fill('安装包读写测试')
    await click('展开顶部工具栏')
    await click('展开侧边栏')
    await page.locator('aside').waitFor()
    await page.getByTitle('保存', { exact: true }).click()
    await page.locator('.status').filter({ hasText: '已保存' }).waitFor()
    assert.equal(fs.readFileSync(docFile, 'utf8'), '安装包读写测试')
    console.log('OK: visible startup, real clicks, relaunch, file open, fold/unfold and save')
  } finally {
    await app
      .evaluate(({ app }) => {
        setTimeout(() => app.exit(0), 10)
      })
      .catch(() => {})
  }
})().catch((e) => {
  console.error(e)
  process.exitCode = 1
})
