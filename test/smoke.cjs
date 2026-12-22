const { _electron } = require('playwright-core')
const fs = require('node:fs'),
  path = require('node:path'),
  assert = require('node:assert/strict')
const { unzipSync, strFromU8 } = require('fflate')
const dir = path.resolve('work/smoke-' + Date.now())
fs.mkdirSync(dir, { recursive: true })
;(async () => {
  const app = await _electron.launch({
    args: ['.', '--force-device-scale-factor=1', '--disable-renderer-backgrounding'],
    env: { ...process.env, PW_TEST_DIR: dir },
    timeout: 22000,
  })
  try {
    await app.evaluate(({ dialog }, dir) => {
      dialog.showSaveDialog = async (_, o) => ({
        filePath: dir + '\\' + o.defaultPath.split('\\').at(-1),
      })
      dialog.showOpenDialog = async (_, o) => ({ filePaths: [dir] })
    }, dir)
    const page = await app.firstWindow()
    page.setDefaultTimeout(7000)
    page.on('pageerror', (e) => console.log('error', e.message, e.stack?.slice(0, 300)))
    page.on('console', (m) => {
      if (['error', 'warning'].includes(m.type())) console.log(m.type(), m.text().slice(0, 300))
    })
    const wait = (n) => page.waitForTimeout(n)
    const click = (s) => page.locator(s).first().click({ force: true })
    const title = (s) => page.getByTitle(s, { exact: true }).first().click({ force: true })
    const shot = async (s) => {
      await wait(400)
      await page.screenshot({ path: 'work/' + s + '.png', scale: 'css', animations: 'disabled' })
    }
    const saved = async (f) => {
      const file = path.join(dir, f)
      for (let n = 0; n < 45 && !fs.existsSync(file); n++) await wait(140)
      if (!fs.existsSync(file))
        throw Error(
          '没有写入 ' +
            file +
            '  ' +
            (await page
              .locator('body')
              .innerText()
              .then((t) => t.slice(-350))),
        )
      await wait(160)
      console.log(f, fs.statSync(file).size)
      return fs.readFileSync(file)
    }
    await page.locator('.home').waitFor()
    console.log(dir)
    await shot('home')
    await title('设置')
    await page.getByText('保存与备份', { exact: true }).first().click({ force: true })
    await shot('settings')
    await page.locator('select[aria-label="自动保存间隔"]').selectOption('10')
    await page.keyboard.press('Escape')
    await click('[data-new="txt"]')
    await page.locator('.plain').fill('测试文本\n第二行')
    await page.keyboard.press('Control+s')
    assert.equal((await saved('未命名文本.txt')).toString(), '测试文本\n第二行')
    await page.locator('.plain').fill('变化')
    fs.writeFileSync(path.join(dir, '未命名文本.txt'), '外部')
    await title('保存')
    await page.getByText('另存副本', { exact: true }).waitFor()
    await page.keyboard.press('Escape')
    assert.equal(fs.readFileSync(path.join(dir, '未命名文本.txt'), 'utf8'), '外部')
    console.log('conflict ok')
    await title('首页')
    await click('[data-new="pdf"]')
    await page.locator('.sheet').waitFor()
    await title('添加文字')
    await page.locator('.sheet').click({ position: { x: 165, y: 140 }, force: true })
    await page.locator('.prompt input').fill('周一开会')
    await page.keyboard.press('Enter')
    await page.locator('.sheet span').first().waitFor()
    await title('修改原文')
    await page.locator('.sheet span').first().click({ force: true })
    await page.locator('.prompt input').fill('周三开会')
    await page.keyboard.press('Enter')
    await page.locator('.sheet span').filter({ hasText: '周三开会' }).waitFor()
    await title('保存')
    await saved('未命名文档.pdf')
    await shot('pdfEdit')
    await title('首页')
    await click('[value="文档模板"]')
    await click('.t1')
    await page.locator('.idea').first().waitFor()
    await wait(500)
    await shot('map')
    await title('添加子节点')
    await wait(300)
    await title('保存')
    assert.equal(JSON.parse(await saved('项目规划.pwmap')).nodes.length, 6)
    await title('导出图片')
    await saved('项目规划.png')
    await title('首页')
    await click('[value="文档模板"]')
    await click('.t0')
    await page.locator('.wordInner button').first().waitFor()
    await wait(850)
    await shot('word')
    await page
      .locator('.docx-page')
      .first()
      .click({ position: { x: 102, y: 105 }, force: true })
    await wait(180)
    await page.keyboard.insertText('测试输入')
    await page.keyboard.type('test')
    await wait(500)
    await title('保存')
    const zip = unzipSync(await saved('会议纪要.docx'))
    const xml = strFromU8(zip['word/document.xml'])
    assert.ok(xml.includes('测试输入') && xml.includes('会议主题与参与人'))
    await title('导出 PDF')
    await saved('会议纪要.pdf')
    await title('插入导图')
    await click('.prompt .primary')
    await page.getByText('应用到文档', { exact: true }).click({ force: true })
    await wait(1000)
    await shot('embedded')
    await title('保存')
    await wait(1250)
    const doc = unzipSync(fs.readFileSync(path.join(dir, '会议纪要.docx')))
    assert.ok(doc['word/media/pageweave.png'] && doc['word/pageweave.xml'])
    await title('导出 PDF')
    await wait(1500)
    await title('分屏')
    await shot('split')
    await title('打开工作空间')
    await page.locator('.topSearch input').fill('周三开会')
    await wait(1200)
    assert.match(await page.locator('.sidelist').innerText(), /周三开会/)
    await shot('search')
    console.log('OK')
  } catch (e) {
    const p = await app.firstWindow()
    console.log((await p.locator('body').innerText()).slice(-460))
    await p.screenshot({ path: 'work/error.png', scale: 'css' })
    throw e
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
