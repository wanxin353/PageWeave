const { _electron } = require('playwright-core')
const fs = require('node:fs')
const path = require('node:path')
const assert = require('node:assert/strict')
const { unzipSync, strFromU8, zipSync, strToU8 } = require('fflate')
const dir = fs.mkdtempSync(path.resolve('work/word-fonts-'))
const file = path.join(dir, '中文字体.docx')
const packaged = process.argv.includes('--packaged')
;(async () => {
  const app = await _electron.launch({
    ...(packaged ? { executablePath: path.resolve('release/PageWeave/PageWeave.exe') } : {}),
    args: [
      packaged ? '--user-data-dir=' + dir : '.',
      '--force-device-scale-factor=1',
      '--disable-renderer-backgrounding',
    ],
    env: { ...process.env, PW_TEST_DIR: dir },
    timeout: 27000,
  })
  const p = await app.firstWindow()
  p.setDefaultTimeout(6500)
  const errors = []
  p.on('pageerror', (e) => errors.push(e.message))
  const press = (key) => p.keyboard.press(key)
  const page = p.locator('.activePane .docx-page[data-materialized="true"]').first()
  const button = p.locator('.docx-toolbar__font-family-trigger:visible').first()
  const list = p.locator('.docx-toolbar__font-family-content:visible').first()
  const search = list.locator('input')
  const options = list.locator('[role=option]')
  const saved = () => p.locator('.status').filter({ hasText: '已保存' }).waitFor()
  const edit = async () => {
    await page.waitFor()
    await page.click({ position: { x: 102, y: 102 }, force: true })
  }
  const verify = async (zh, family) => {
    await button.getByText(zh, { exact: true }).waitFor()
    await page
      .locator('.layout-run-text[style*="font-family: ' + family + '"]')
      .filter({ hasText: '中文字体' })
      .first()
      .waitFor()
  }
  try {
    await p.locator('.home').waitFor()
    await app.evaluate(({ dialog }, file) => {
      dialog.showSaveDialog = async () => ({ filePath: file })
      dialog.showOpenDialog = async () => ({ filePaths: [file] })
    }, file)
    if (packaged)
      await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setFocusable(false))
    await p.getByTitle('切换主题', { exact: true }).first().click()
    await press('Control+,')
    await p.locator('.settings button').filter({ hasText: '文档编辑' }).click()
    const def = p.getByLabel('默认字体', { exact: true })
    await def.locator('option[value=FangSong]').waitFor({ state: 'attached' })
    await def.selectOption('SimSun')
    await press('Escape')
    await p.locator('[data-new="docx"]').click()
    await edit()
    await p.keyboard.insertText('中文字体测试')
    await press('Control+a')
    await verify('宋体', 'SimSun')
    await button.click()
    await list.getByText('黑体', { exact: true }).waitFor()
    for (const name of [
      '宋体',
      '黑体',
      '楷体',
      '仿宋',
      '微软雅黑',
      '等线',
      '新宋体',
      '隶书',
      '幼圆',
      'Arial',
      'Times New Roman',
    ]) {
      assert.equal(await list.getByText(name, { exact: true }).count(), 1, name)
    }
    await p.waitForTimeout(300)
    const box = await button.boundingBox()
    const pane = await p.locator('.activePane .wordInner').boundingBox()
    await p.screenshot({
      path: 'work/word-fonts.png',
      clip: { x: pane.x, y: pane.y, width: Math.min(pane.width, 840), height: box.y - pane.y + 470 },
    })
    await search.fill('宋体')
    assert.equal(await list.getByText('宋体', { exact: true }).count(), 1)
    assert.match(await options.first().innerText(), /SimSun/)
    await search.fill('sImSuN')
    assert.match(await options.first().innerText(), /宋体/)
    await search.fill('无此字体')
    await list.getByRole('status').waitFor()
    await search.fill('黑体')
    await search.press('ArrowDown')
    assert.equal(await options.first().evaluate((el) => document.activeElement === el), true)
    await press('Enter')
    await verify('黑体', 'SimHei')
    await press('Control+z')
    await verify('宋体', 'SimSun')
    await press('Control+y')
    await verify('黑体', 'SimHei')
    console.log('OK Chinese and English search, selected text, undo/redo')
    await press('Control+End')
    await button.click()
    await search.fill('楷体')
    await search.press('Enter')
    await p.keyboard.insertText('新输入的汉字')
    await page
      .locator('.layout-run-text[style*="font-family: KaiTi"]')
      .filter({ hasText: '新输入的汉字' })
      .first()
      .waitFor()
    await press('Control+s')
    await saved()
    const zip = unzipSync(fs.readFileSync(file))
    const xml = strFromU8(zip['word/document.xml'])
    const runs = xml.match(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g)
    for (const [text, family] of [
      ['中文字体测试', 'SimHei'],
      ['新输入的汉字', 'KaiTi'],
    ]) {
      const run = runs.find((x) => x.includes(text))
      for (const script of ['ascii', 'hAnsi', 'eastAsia'])
        assert.ok(run?.includes('w:' + script + '="' + family + '"'), run)
    }
    assert.match(strFromU8(zip['word/styles.xml']), /w:eastAsia="SimSun"/)
    await press('Control+w')
    await p.locator('.home').waitFor()
    await press('Control+o')
    await edit()
    await verify('黑体', 'SimHei')
    await page
      .locator('.layout-run-text[style*="font-family: KaiTi"]')
      .filter({ hasText: '新输入的汉字' })
      .first()
      .waitFor()
    console.log('OK typed Chinese, DOCX eastAsia attributes and reopen')
    await press('Control+w')
    await p.locator('.home').waitFor()
    zip['word/document.xml'] = strToU8(xml.replaceAll('SimHei', '黑体'))
    fs.writeFileSync(file, zipSync(zip))
    await press('Control+o')
    await edit()
    await button.getByText('黑体', { exact: true }).waitFor()
    await button.click()
    await search.fill('simhei')
    assert.equal(await options.count(), 1)
    assert.equal(await options.first().getAttribute('aria-selected'), 'true')
    assert.deepEqual(errors, [])
    console.log('OK imported localized family, no duplicate names', packaged ? 'packaged' : 'dev')
  } catch (e) {
    console.error(
      'Word font test',
      dir,
      errors,
      await button.allTextContents(),
      (await page.allTextContents()).join('').slice(0, 160),
    )
    await p.screenshot({ path: 'work/word-font-error.png' })
    throw e
  } finally {
    await app
      .evaluate(({ app }) => {
        setTimeout(() => app.exit(0), 20)
      })
      .catch(() => {})
  }
})().catch((e) => {
  console.error(e)
  process.exitCode = 1
})
