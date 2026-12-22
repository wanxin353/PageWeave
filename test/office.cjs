const { _electron } = require('playwright-core')
const { unzipSync, strFromU8 } = require('fflate')
const assert = require('node:assert/strict')
const fs = require('node:fs'),
  path = require('node:path')
const dir = fs.mkdtempSync(path.resolve('work/office-test-'))
const xlsx = path.join(dir, '未命名表格.xlsx'),
  pptx = path.join(dir, '未命名演示文稿.pptx')
const xml = (f, key) => strFromU8(unzipSync(fs.readFileSync(f))[key])
const sheetXml = () => xml(xlsx, 'xl/worksheets/sheet1.xml')
const packaged = process.argv.includes('--packaged')
async function launch() {
  const app = await _electron.launch({
    ...(packaged ? { executablePath: path.resolve('release/PageWeave/PageWeave.exe') } : {}),
    args: [
      ...(packaged ? ['--user-data-dir=' + dir] : ['.']),
      '--force-device-scale-factor=1',
      '--disable-renderer-backgrounding',
    ],
    env: { ...process.env, PW_TEST_DIR: dir },
    timeout: 26000,
  })
  await app.evaluate(
    ({ dialog }, [dir, xlsx, pptx]) => {
      dialog.showSaveDialog = async (_, opts) => ({
        filePath: dir + '\\' + opts.defaultPath.split('\\').at(-1),
      })
      dialog.showOpenDialog = async () => ({ filePaths: [xlsx, pptx] })
    },
    [dir, xlsx, pptx],
  )
  return app
}
;(async () => {
  console.log(dir)
  const app = await launch()
  const p = await app.firstWindow()
  if (packaged) await app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0].setFocusable(false))
  const errors = []
  p.setDefaultTimeout(8000)
  p.on('pageerror', (e) => errors.push(e.message))
  p.on('response', (r) => {
    if (r.status() >= 400) errors.push(r.url().slice(0, 128))
  })
  p.on('console', (m) => {
    if (m.type() === 'error') console.log('console', m.text().slice(0, 140))
  })
  const shot = async (n) => {
    await p.waitForTimeout(330)
    await p.screenshot({ path: 'work/' + n + '.png' })
  }
  const title = (t) => p.getByTitle(t, { exact: true }).first().click()
  const waitSaved = () => p.locator('.status').filter({ hasText: '已保存' }).waitFor()
  const addr = p.locator('.activePane .xlsx-name-box'),
    input = p.locator('.activePane .xlsx-cell-content')
  async function go(ref) {
    await addr.fill(ref)
    await addr.press('Enter')
    assert.equal(await addr.inputValue(), ref)
  }
  async function set(ref, value) {
    await go(ref)
    await input.fill(value)
    await input.press('Enter')
  }
  const tool = (t) => p.locator('.deckTools').getByTitle(t, { exact: true }).click()
  try {
    await p.locator('.home').waitFor()
    await shot('office-home')
    await p.locator('.template').filter({ hasText: '月度预算' }).click()
    await p.locator('.xlsx-scroller').waitFor()
    await go('E15')
    assert.equal(await input.inputValue(), '=C15-D15')
    await shot('office-budget')
    await set('D7', '1250')
    await go('C15')
    await p.keyboard.press('Control+s')
    await waitSaved()
    const budget = xml(path.join(dir, '月度预算.xlsx'), 'xl/worksheets/sheet1.xml')
    assert.match(budget, /<v>1250<\/v>/)
    assert.match(budget, /<v>8000<\/v>/)
    await p.keyboard.press('Control+w')
    await p.locator('[value="文档模板"]').click()
    await p.locator('.template').filter({ hasText: '项目进展汇报' }).click()
    await p.locator('.pptx-canvas svg').first().waitFor()
    await p.locator('.status').filter({ hasText: '1 / 3' }).waitFor()
    await p.locator('.toast').waitFor({ state: 'hidden' })
    await shot('office-progress')
    await tool('复制当前幻灯片')
    await p.locator('.status').filter({ hasText: '2 / 4' }).waitFor()
    await tool('删除当前幻灯片')
    await p.locator('.status').filter({ hasText: '/ 3' }).waitFor()
    await shot('office-progress-details')
    await p.keyboard.press('Control+s')
    await waitSaved()
    assert.match(xml(path.join(dir, '项目进展汇报.pptx'), 'ppt/slides/slide1.xml'), /项目进展汇报/)
    await p.keyboard.press('Control+w')
    console.log('OK: workbooks and presentation templates, slide duplication and deletion')
    await p.locator('[data-new=xlsx]').click()
    await p.locator('.xlsx-scroller').waitFor()
    for (const [a, v] of Object.entries({
      A1: '类别',
      B1: '一月',
      C1: '二月',
      D1: '合计',
      A2: '设计',
      B2: '120',
      C2: '260',
      D2: '=SUM(B2:C2)',
      A3: '开发',
      B3: '340',
      C3: '580',
      D3: '=B3+C3',
      A4: '总计',
      B4: '=SUM(B2:B3)',
      C4: '=SUM(C2:C3)',
      A5: '均值',
      D5: '=AVERAGE(D2:D3)',
    }))
      await set(a, v)
    await go('B2:B4')
    await title('计算平均值')
    await go('B5')
    assert.equal(await input.inputValue(), '=AVERAGE(B2:B4)')
    await set('B5', '=AVERAGE(B2:B3)')
    await set('C5', '=AVERAGE(C2:C3)')
    await go('D2:D3')
    await title('自动求和')
    await go('A1:D1')
    await p.keyboard.press('Control+b')
    await go('D4')
    assert.equal(await input.inputValue(), '=SUM(D2:D3)')
    await shot('sheet-live')
    assert.equal(await p.getByText('请核对', { exact: false }).count(), 0)
    await go('D2:D3')
    await title('计算平均值')
    await p.getByText('结果位置已有内容', { exact: false }).waitFor()
    await go('D4')
    assert.equal(await input.inputValue(), '=SUM(D2:D3)')
    await go('B2:C2')
    await title('自动求和')
    await go('D2')
    assert.equal(await input.inputValue(), '=SUM(B2:C2)')
    await p.keyboard.press('Control+s')
    await waitSaved()
    console.log(sheetXml().match(/<c [^>]*r="D4"[\s\S]*?<\/c>/)?.[0])
    assert.match(sheetXml(), /<v>1300<\/v>/)
    assert.match(sheetXml(), /<v>650<\/v>/)
    await set('B2', '150')
    await p.locator('.status').filter({ hasText: '未保存的修改' }).waitFor()
    await p.keyboard.press('Control+s')
    await waitSaved()
    assert.match(sheetXml(), /<v>1330<\/v>/)
    await title('添加工作表')
    await set('A1', '跨表引用')
    await set('B1', "='工作表1'!D4*2")
    await p.keyboard.press('Control+s')
    await waitSaved()
    assert.match(xml(xlsx, 'xl/worksheets/sheet2.xml'), /<v>2660<\/v>/)
    await p.keyboard.press('Control+f')
    await p.getByPlaceholder('查找工作簿').fill('开发')
    await p.getByPlaceholder('查找工作簿').press('Enter')
    await p.waitForFunction(() => document.querySelector('.xlsx-name-box').value === 'A3')
    await title('关闭查找')
    console.log('XLSX formula edit, cache, sheets, search OK')
    await title('首页')
    await p.locator('[data-new=pptx]').click()
    await p.locator('.pptx-canvas svg').first().waitFor()
    await tool('插入文本框')
    await p.keyboard.insertText('项目进度报告')
    await p.keyboard.press('Escape')
    await tool('新建幻灯片')
    await p.locator('.status').filter({ hasText: '2 / 2' }).waitFor()
    await tool('插入文本框')
    await p.keyboard.insertText('下一阶段计划')
    await p.keyboard.press('Escape')
    await p.keyboard.press('Control+s')
    await waitSaved()
    assert.match(xml(pptx, 'ppt/slides/slide1.xml'), /项目进度报告/)
    assert.match(xml(pptx, 'ppt/slides/slide2.xml'), /下一阶段计划/)
    await tool('从头放映')
    await p.locator('.pptx-show').waitFor()
    await p.keyboard.press('ArrowRight')
    await p.locator('.pptx-show__slide').filter({ hasText: '下一阶段计划' }).waitFor()
    await p.keyboard.press('Escape')
    await p.locator('.pptx-show').waitFor({ state: 'hidden' })
    console.log('PPTX edit, new slide, save, slideshow OK')
    await p.keyboard.press('Control+w')
    await p.keyboard.press('Control+w')
    await p.locator('.home').waitFor()
    await p.keyboard.press('Control+o')
    await p.locator('.activePane .pptx-canvas svg').first().waitFor()
    await p.locator('.status').filter({ hasText: '1 / 2' }).waitFor()
    await title('分屏')
    await p.locator('.xlsx-scroller').waitFor()
    await title('收起侧边栏')
    await title('收起顶部工具栏')
    assert.equal(
      await p
        .locator('.pptx-default__dock:visible, .xlsx-menubar:visible, .xlsx-toolbar:visible')
        .count(),
      0,
    )
    await shot('office-split')
    await title('展开顶部工具栏')
    await title('分屏')
    await p.keyboard.press('Control+k')
    await p.locator('.topSearch input').fill('下一阶段计划')
    await p.locator('.sidelist .rowOpen').first().click()
    await p.locator('.status').filter({ hasText: '2 / 2' }).waitFor()
    await p.locator('.topSearch input').fill('开发')
    await p.locator('.sidelist .rowOpen').first().click()
    await p.waitForFunction(() => document.querySelector('.activePane .xlsx-name-box')?.value === 'A3')
    await go('B2')
    assert.equal(await input.inputValue(), '150')
    assert.deepEqual(errors, [])
    console.log('OK: XLSX & PPTX reopen, split, collapse, search and locate')
    const originalSheet = fs.readFileSync(xlsx),
      originalSlides = fs.readFileSync(pptx)
    await p.keyboard.press('Control+,')
    await p.getByText('保存与备份', { exact: true }).click()
    await p.locator('select[aria-label="自动保存间隔"]').selectOption('custom')
    await p.locator('input[aria-label="自动保存间隔"]').fill('2')
    await p.keyboard.press('Tab')
    await p.keyboard.press('Escape')
    await set('B2', '999')
    await set('E2', '=SQRT(81)')
    await p.getByText('请核对', { exact: false }).first().waitFor()
    const draft = () => p.locator('.status').filter({ hasText: '恢复草稿已保存' }).waitFor()
    await draft()
    await p.locator('.tab').filter({ hasText: '未命名演示文稿.pptx' }).first().click()
    await tool('插入文本框')
    await p.keyboard.insertText('幻灯片草稿')
    await p.keyboard.press('Escape')
    await draft()
    await p.reload()
    const recover = (name) =>
      p.locator('.choices > div').filter({ hasText: name }).getByText('恢复', { exact: true }).click()
    await recover('未命名表格.xlsx')
    await p.locator('.xlsx-scroller').waitFor()
    await go('B2')
    assert.equal(await input.inputValue(), '999')
    await go('E2')
    assert.equal(await input.inputValue(), '=SQRT(81)')
    await title('恢复草稿')
    await recover('未命名演示文稿.pptx')
    await p.locator('.activePane .pptx-canvas svg').first().waitFor()
    await tool('从头放映')
    await p.locator('.pptx-show').waitFor()
    await p.keyboard.press('ArrowRight')
    await p.locator('.pptx-show__slide').filter({ hasText: '幻灯片草稿' }).waitFor()
    assert.deepEqual(fs.readFileSync(xlsx), originalSheet)
    assert.deepEqual(fs.readFileSync(pptx), originalSlides)
    assert.deepEqual(errors, [])
    console.log(
      'OK: XLSX & PPTX timed draft recovery, originals intact, incomplete formula support signalled',
    )
  } catch (e) {
    console.log(errors, (await p.locator('body').innerText()).slice(-410))
    await shot('office-error')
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
