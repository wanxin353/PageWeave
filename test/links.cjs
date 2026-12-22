const { _electron } = require('playwright-core')
const fs = require('node:fs'),
  path = require('node:path'),
  assert = require('node:assert/strict')
const dir = path.resolve('work/links-' + Date.now())
fs.mkdirSync(dir, { recursive: true })
;(async () => {
  const app = await _electron.launch({
    args: ['.', '--force-device-scale-factor=1'],
    env: { ...process.env, PW_TEST_DIR: dir },
    timeout: 20000,
  })
  try {
    const page = await app.firstWindow()
    await app.evaluate(({ dialog }, dir) => {
      dialog.showSaveDialog = async (_, o) => ({
        filePath: dir + '\\' + o.defaultPath.split('\\').at(-1),
      })
    }, dir)
    page.setDefaultTimeout(7000)
    const title = (s) => page.getByTitle(s, { exact: true }).first().click({ force: true })
    const wait = (n) => page.waitForTimeout(n)
    page.on('console', (m) => {
      if (m.type() === 'error') console.log('err', m.text().slice(0, 200))
    })
    await page.locator('[data-new="docx"]').click()
    const doc = page.locator('.docx-page').first()
    await doc.click({ position: { x: 108, y: 102 }, force: true })
    await page.keyboard.insertText('需要引用的原文')
    await wait(500)
    await title('保存')
    await wait(500)
    await doc.click({ position: { x: 108, y: 102 }, force: true })
    await page.keyboard.press('Control+a')
    await wait(200)
    await title('将选中文字引用到导图')
    await page.locator('.idea').nth(1).waitFor()
    await wait(750)
    await title('保存')
    await wait(450)
    console.log('quote', await page.locator('.idea').nth(1).innerText())
    const data = JSON.parse(fs.readFileSync(path.join(dir, '未命名导图.pwmap'), 'utf8'))
    assert.equal(data.nodes[1].data.source.quote.trim(), '需要引用的原文')
    await page.locator('.idea').nth(1).dblclick({ force: true })
    await wait(450)
    await title('关联节点')
    await page.getByText('查看节点', { exact: true }).click()
    await wait(300)
    await page.screenshot({ path: 'work/refs.png', scale: 'css', animations: 'disabled' })
    assert.equal(await page.locator('.activePane .graph').count(), 1)
    console.log('OK: DOCX quote, map, save and return')
  } catch (e) {
    const page = await app.firstWindow()
    console.log((await page.locator('body').innerText()).slice(-510))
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
