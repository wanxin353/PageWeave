const { _electron } = require('playwright-core')
const fs = require('node:fs')
const path = require('node:path')
const assert = require('node:assert/strict')
const { unzipSync, strFromU8 } = require('fflate')
const dir = fs.mkdtempSync(path.resolve('work/layout-'))
const file = path.join(dir, '界面测试.docx')
;(async () => {
  const app = await _electron.launch({
    args: ['.', '--force-device-scale-factor=1', '--disable-renderer-backgrounding'],
    env: { ...process.env, PW_TEST_DIR: dir },
    timeout: 22000,
  })
  const page = await app.firstWindow()
  page.setDefaultTimeout(6500)
  const errors = []
  page.on('pageerror', (e) => errors.push(e.message))
  const box = (s) => page.locator(s).first().boundingBox()
  const click = (title) => page.getByTitle(title, { exact: true }).click()
  const shot = async (name) => {
    await page.mouse.move(400, 400)
    await page.waitForTimeout(250)
    const png = await app.evaluate(async ({ BrowserWindow }) => {
      const image = await BrowserWindow.getAllWindows()[0].webContents.capturePage()
      return image.toPNG().toString('base64')
    })
    fs.writeFileSync('work/layout-' + name + '.png', png, 'base64')
  }
  const drag = async (x) => {
    const grip = await box('.sideGrip')
    await page.mouse.move(grip.x + grip.width / 2, grip.y + 65)
    await page.mouse.down()
    await page.mouse.move(x, grip.y + 65, { steps: 8 })
    await page.mouse.up()
  }
  try {
    await app.evaluate(({ dialog }, file) => {
      dialog.showSaveDialog = async () => ({ filePath: file })
    }, file)
    await page.locator('.home').waitFor()
    await drag(160)
    assert.equal((await box('aside')).width, 160)
    await drag(30)
    assert.equal(await box('aside'), null)
    await click('收起顶部工具栏')
    await page.reload()
    await page.locator('.home').waitFor()
    assert.equal(await box('aside'), null)
    assert.equal(await box('.topSearch'), null)
    await click('展开侧边栏')
    assert.equal((await box('aside')).width, 160)
    await click('展开顶部工具栏')
    await page.locator('[value="文档模板"]').click()
    await page.locator('.t0').click()
    const viewport = '.docx-editor__scroll-container'
    await page.locator('.docx-page[data-materialized="true"]').first().waitFor()
    await shot('expanded')
    const initial = await box(viewport)
    const original = await page.locator(viewport).elementHandle()
    await page
      .locator('.docx-page')
      .first()
      .click({ position: { x: 85, y: 105 } })
    await page.keyboard.press('Home')
    await page.keyboard.insertText('项目周会 · ')
    await click('收起侧边栏')
    assert.equal((await box(viewport)).y, initial.y)
    assert.equal((await box(viewport)).width, initial.width + 160)
    await click('收起顶部工具栏')
    await shot('folded')
    const folded = await box(viewport)
    console.log('DOCX viewport', initial, folded)
    assert.equal(folded.y, 0)
    assert.equal(folded.x, 0)
    assert.equal(await box('.tabrow'), null)
    assert.equal(await box('.wordTools'), null)
    assert.equal(await box('.wordInner button'), null)
    assert.ok((await box('.wincontrols')).y >= folded.height)
    assert.ok(await original.evaluate((el) => el.isConnected))
    await page.keyboard.insertText('研发组')
    await page.keyboard.press('Control+s')
    await page.locator('.status').filter({ hasText: '已保存' }).waitFor()
    const xml = strFromU8(unzipSync(fs.readFileSync(file))['word/document.xml'])
    assert.ok(xml.includes('项目周会') && xml.includes('研发组'))
    await click('展开侧边栏')
    assert.equal((await box(viewport)).y, 0)
    await click('展开顶部工具栏')
    assert.deepEqual(await box(viewport), initial)
    await click('首页')
    for (const kind of ['pdf', 'pwmap', 'txt']) {
      await page.locator('[data-new="' + kind + '"]').click()
      const surface = { pdf: '.sheet', pwmap: '.idea', txt: '.plain' }[kind]
      await page.locator(surface).first().waitFor()
      await click('收起顶部工具栏')
      assert.equal(await page.locator('.tools:visible').count(), 0)
      assert.ok(await box(surface))
      if (kind === 'txt') {
        await page.keyboard.press('Control+f')
        await page.locator('input[placeholder="查找"]:focus').waitFor()
      } else {
        await click('展开顶部工具栏')
        await click('首页')
      }
    }
    await click('分屏')
    await click('收起侧边栏')
    await click('收起顶部工具栏')
    assert.equal(await page.locator('.pane:visible').count(), 2)
    await page.keyboard.press('Control+k')
    await page.locator('.topSearch input:focus').waitFor()
    assert.equal((await box('aside')).width, 160)
    await click('分屏')
    await click('切换主题')
    await app.evaluate(({ BrowserWindow }) => {
      const win = BrowserWindow.getAllWindows()[0]
      win.setSize(860, 490)
      win.webContents.setZoomFactor(1.4)
    })
    await shot('small')
    await click('收起侧边栏')
    await click('收起顶部工具栏')
    await shot('small-folded')
    assert.ok(await page.locator('.status').evaluate((bar) => bar.scrollWidth <= bar.clientWidth))
    await click('展开顶部工具栏')
    await click('展开侧边栏')
    assert.ok(await page.locator('.title').evaluate((bar) => bar.scrollWidth <= bar.clientWidth))
    assert.deepEqual(errors, [])
    console.log('OK: edge controls, resize, persistence, editing, shortcuts and split panes')
  } catch (err) {
    await shot('error')
    console.log(errors)
    throw err
  } finally {
    await app
      .evaluate(({ app }) => {
        setTimeout(() => app.exit(0), 10)
      })
      .catch(() => {})
  }
})().catch((err) => {
  console.error(err)
  process.exitCode = 1
})
