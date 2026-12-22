const { _electron } = require('playwright-core')
const assert = require('node:assert/strict')
const fs = require('node:fs'),
  path = require('node:path')
const dir = path.resolve('work/recovery-' + Date.now()),
  filename = path.join(dir, 'draft.txt')
fs.mkdirSync(dir, { recursive: true })
fs.writeFileSync(filename, '原件')
async function launch() {
  const app = await _electron.launch({
    args: ['.', '--force-device-scale-factor=1'],
    env: { ...process.env, PW_TEST_DIR: dir },
    timeout: 20000,
  })
  const page = await app.firstWindow()
  page.setDefaultTimeout(8000)
  await app.evaluate(({ dialog }, file) => {
    dialog.showOpenDialog = async () => ({ filePaths: [file] })
  }, filename)
  await page.locator('.home').waitFor()
  return { app, page }
}
async function quit(app) {
  const closed = app.waitForEvent('close')
  await app.evaluate(({ app }) => {
    setTimeout(() => app.exit(), 80)
  })
  await closed
}
async function go() {
  let { app, page } = await launch()
  try {
    await page.getByTitle('打开文件', { exact: true }).click()
    await page.keyboard.press('Control+,')
    await page.getByText('保存与备份', { exact: true }).click()
    await page.locator('select[aria-label="自动保存间隔"]').selectOption('custom')
    await page.locator('input[aria-label="自动保存间隔"]').fill('2')
    await page.keyboard.press('Tab')
    await page.keyboard.press('Escape')
    await page.locator('.plain').fill('恢复后的内容')
    await page.locator('.status').filter({ hasText: '恢复草稿已保存' }).waitFor()
    assert.equal(fs.readFileSync(filename, 'utf8'), '原件')
    await quit(app)
    ;({ app, page } = await launch())
    await page.getByText('恢复', { exact: true }).click()
    assert.equal(await page.locator('.plain').inputValue(), '恢复后的内容')
    assert.equal(fs.readFileSync(filename, 'utf8'), '原件')
    await page.keyboard.press('Control+,')
    await page.getByText('保存与备份', { exact: true }).click()
    assert.equal(await page.locator('input[aria-label="自动保存间隔"]').inputValue(), '2')
    await page.locator('select[aria-label="自动保存到"]').selectOption('file')
    await page.keyboard.press('Escape')
    await page.locator('.plain').fill('写回版本')
    await page.waitForTimeout(3100)
    assert.equal(fs.readFileSync(filename, 'utf8'), '写回版本')
    await page.getByTitle('历史版本', { exact: true }).click()
    await page.getByText('作为副本恢复').click()
    await page.locator('.tab.current').filter({ hasText: '历史版本' }).waitFor()
    assert.equal(await page.locator('.activePane .plain').inputValue(), '原件')
    console.log(
      'OK: custom timer, unexpected exit, reopen, draft isolation, automatic write back and restore previous version',
    )
  } catch (e) {
    console.log((await page.locator('body').innerText()).slice(-420))
    throw e
  } finally {
    await quit(app)
  }
}
go().catch((e) => {
  console.error(e)
  process.exitCode = 1
})
