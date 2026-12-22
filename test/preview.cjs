const { _electron } = require('playwright-core')
const fs = require('node:fs'),
  path = require('node:path')
;(async () => {
  const dir = path.resolve('work/preview-' + Date.now())
  fs.mkdirSync(dir, { recursive: true })
  const app = await _electron.launch({
    args: [
      '.',
      '--disable-background-timer-throttling',
      '--disable-renderer-backgrounding',
      '--force-device-scale-factor=1',
    ],
    env: { ...process.env, PW_TEST_DIR: dir },
    timeout: 18000,
  })
  try {
    const page = await app.firstWindow()
    page.on('console', (m) => console.log(m.type(), m.text().slice(0, 280)))
    page.on('pageerror', (e) => console.log('page', e.message, e.stack.slice(0, 500)))
    await page.waitForTimeout(1400)
    console.log(await page.title(), await page.evaluate(() => document.body.innerText.slice(0, 290)))
    const shot = async (name) => {
      await page.waitForTimeout(800)
      await page.screenshot({ path: 'work/' + name + '.png', animations: 'disabled', scale: 'css' })
    }
    await shot('home')
    page.setDefaultTimeout(3000)
    for (const type of ['txt', 'pdf', 'pwmap', 'docx']) {
      await page.locator('[data-new=' + type + ']').click({ force: true })
      await shot(type)
      if (type === 'docx') {
        console.log(
          await page.evaluate(() => document.querySelector('.wordInner').innerText.slice(0, 420)),
        )
      } else await page.getByTitle('首页', { exact: true }).click({ force: true })
    }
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
