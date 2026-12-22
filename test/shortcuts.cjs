const { _electron } = require('playwright-core')
const fs = require('node:fs')
const path = require('node:path')
const assert = require('node:assert/strict')
const dir = fs.mkdtempSync(path.resolve('work/shortcuts-'))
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
  p.setDefaultTimeout(5800)
  const errors = []
  p.on('pageerror', (e) => errors.push(e.message))
  const wait = (ms) => p.waitForTimeout(ms)
  const press = (k) => p.keyboard.press(k)
  const title = (t) => p.getByTitle(t, { exact: true }).first().click()
  const active = (sel) => p.locator('.activePane ' + sel)
  const openSettings = async () => {
    await press('Control+,')
    await p.locator('.settings button').filter({ hasText: '快捷键' }).click()
  }
  const undo = p.getByLabel('撤销', { exact: true }).and(p.locator('input.shortcut'))
  const redo = p.getByLabel('恢复（重做）', { exact: true })
  const newFile = async (kind) => {
    if (!(await p.locator('.home').isVisible())) await title('首页')
    await p.locator('[data-new="' + kind + '"]').click()
  }
  const assertState = async (read, expected, label) => {
    for (let i = 0; i < 28; i++) {
      if ((await read()) === expected) return
      await wait(75)
    }
    assert.equal(await read(), expected, label)
  }
  const toggle = async (read, on, off, label) => {
    await assertState(read, on, label + ' initial')
    await press('Control+z')
    await assertState(read, off, label + ' undo')
    await press('Control+y')
    await assertState(read, on, label + ' redo')
    await press('Control+z')
    await assertState(read, off, label + ' undo again')
    await press('Control+Shift+z')
    await assertState(read, on, label + ' alternate redo')
    console.log('OK', label)
  }
  try {
    await p.locator('.home').waitFor()
    if (packaged)
      await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setFocusable(false))
    await title('切换主题')
    await openSettings()
    assert.equal(await undo.inputValue(), 'Ctrl+Z')
    assert.equal(await redo.inputValue(), 'Ctrl+Y')
    await wait(300)
    await p.locator('.modal.wide').screenshot({ path: 'work/shortcut-settings.png' })
    await undo.press('Control+y')
    await p.locator('.settings [role=alert]').filter({ hasText: '重做' }).waitFor()
    await undo.press('Control+Shift+z')
    assert.equal(await undo.inputValue(), 'Ctrl+Z')
    await redo.press('Control+c')
    assert.equal(await redo.inputValue(), 'Ctrl+Y')
    await undo.press('Control+Alt+u')
    await redo.press('Control+Alt+r')
    await press('Escape')
    await p.reload()
    await p.locator('.home').waitFor()
    await openSettings()
    assert.equal(await undo.inputValue(), 'Ctrl+Alt+U')
    assert.equal(await redo.inputValue(), 'Ctrl+Alt+R')
    await p.getByPlaceholder('搜索设置').fill('撤回')
    assert.equal(await undo.isVisible(), true)
    await press('Escape')
    await newFile('txt')
    await p.locator('.menu').getByText('编辑', { exact: true }).click()
    assert.match(await p.locator('.dropdown').innerText(), /Ctrl\+Alt\+U/)
    assert.match(await p.locator('.dropdown').innerText(), /Ctrl\+Alt\+R/)
    await press('Escape')
    const plain = active('.plain')
    await plain.click()
    await p.keyboard.insertText('演示')
    await press('Control+z')
    assert.equal(await plain.inputValue(), '演示')
    await press('Control+Alt+u')
    assert.equal(await plain.inputValue(), '')
    await press('Control+Alt+r')
    assert.equal(await plain.inputValue(), '演示')
    await openSettings()
    await p.getByText('恢复默认快捷键', { exact: true }).click()
    assert.equal(await undo.inputValue(), 'Ctrl+Z')
    assert.equal(await redo.inputValue(), 'Ctrl+Y')
    assert.equal(await p.locator('.shell.dark').count(), 1)
    await press('Escape')
    await plain.focus()
    await toggle(() => plain.inputValue(), '演示', '', 'text, preferences, conflict and menu')
    await press('Control+a')
    await press('Backspace')
    await toggle(() => plain.inputValue(), '', '演示', 'redo reapplies deletion')
    await press('Control+z')
    await press('End')
    await p.keyboard.insertText('新内容')
    await press('Control+y')
    assert.equal(await plain.inputValue(), '演示新内容', 'a new edit replaces the redo branch')
    await press('Control+z')
    assert.equal(await plain.inputValue(), '演示')
    const search = p.locator('.topSearch input')
    await search.click()
    await p.keyboard.insertText('查询')
    await press('Control+z')
    assert.equal(await search.inputValue(), '')
    assert.equal(await plain.inputValue(), '演示')
    await newFile('pwmap')
    const nodes = active('.idea')
    await nodes.first().waitFor()
    await title('添加子节点')
    await toggle(() => nodes.count(), 2, 1, 'mind map')
    await newFile('pdf')
    await active('.sheet').first().waitFor()
    await title('添加文字')
    await active('.sheet')
      .first()
      .click({ position: { x: 160, y: 146 }, force: true })
    await p.locator('.prompt input').fill('开会')
    await press('Enter')
    const mark = active('.sheet span').filter({ hasText: '开会' })
    await mark.first().waitFor()
    await toggle(() => mark.count(), 1, 0, 'PDF')
    await newFile('pptx')
    await active('.pptx-canvas svg').first().waitFor()
    await active('.deckTools [title="新建幻灯片"]').click()
    const slides = active('.pptx-rail__item')
    await toggle(() => slides.count(), 2, 1, 'PowerPoint')
    await newFile('xlsx')
    await active('.xlsx-scroller').waitFor()
    const formula = active('.xlsx-cell-content')
    await formula.fill('320')
    await formula.press('Enter')
    const addr = active('.xlsx-name-box')
    const value = async () => {
      if ((await addr.inputValue()) !== 'A1') {
        await addr.fill('A1')
        await addr.press('Enter')
      }
      return formula.inputValue()
    }
    await toggle(value, '320', '', 'Excel')
    await newFile('docx')
    const page = active('.docx-page[data-materialized="true"]').first()
    await page.waitFor()
    await page.click({ position: { x: 102, y: 102 }, force: true })
    await p.keyboard.insertText('快捷键测试')
    const typed = async () => (await page.textContent()).includes('快捷键测试')
    await toggle(typed, true, false, 'Word')
    await openSettings()
    await undo.press('Control+Alt+u')
    await redo.press('Control+Alt+r')
    await press('Escape')
    await page.click({ position: { x: 102, y: 102 }, force: true })
    await press('Control+Alt+u')
    await assertState(typed, false, 'Word remapped undo')
    await press('Control+Alt+r')
    await assertState(typed, true, 'Word remapped redo')
    const byExt = async (ext) =>
      p
        .locator('.tab')
        .filter({ hasText: '.' + ext })
        .first()
        .click()
    const custom = async (read, on, off, label) => {
      await press('Control+Alt+u')
      await assertState(read, off, label + ' remapped undo')
      await press('Control+Alt+r')
      await assertState(read, on, label + ' remapped redo')
      console.log('OK remapped', label)
    }
    await byExt('xlsx')
    await addr.fill('A1')
    await addr.press('Enter')
    await custom(value, '320', '', 'Excel')
    await byExt('pptx')
    await active('.pptx-rail__item').first().click()
    await custom(() => slides.count(), 2, 1, 'PowerPoint')
    await byExt('pdf')
    await custom(() => mark.count(), 1, 0, 'PDF')
    await byExt('pwmap')
    await custom(() => nodes.count(), 2, 1, 'mind map')
    await title('分屏')
    await p.locator('.pane:not(.activePane) .plain').click()
    await press('Control+Alt+u')
    await assertState(() => plain.inputValue(), '', 'split pane focus')
    assert.equal(await p.locator('.pane:not(.activePane) .idea').count(), 2)
    await press('Control+Alt+r')
    assert.equal(await plain.inputValue(), '演示')
    assert.deepEqual(errors, [])
    console.log('OK: remapped Word history, no uncaught errors')
  } catch (e) {
    console.log(
      'focus:',
      await p.evaluate(() => [
        document.activeElement.outerHTML.slice(0, 200),
        document.activeElement.parentElement.className,
      ]),
      errors,
    )
    await p.screenshot({ path: 'work/shortcut-error.png' })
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
