const {
  app,
  screen,
  BrowserWindow,
  ipcMain,
  dialog,
  Menu,
  shell,
  protocol,
  net,
  session,
} = require('electron')
const path = require('node:path'),
  fs = require('node:fs'),
  { pathToFileURL } = require('node:url')
const { Store, supported, hash } = require('./store.cjs')
const inTest = !app.isPackaged && process.env.PW_TEST_DIR
if (inTest) app.setPath('userData', inTest)
app.setAppUserModelId('com.pageweave.desktop')
let win,
  store,
  closed = false
const files = (args) => args.filter((f) => supported.test(f) && path.isAbsolute(f) && fs.existsSync(f))
let queue = files(process.argv)
function showWorkspace() {
  if (inTest || !win || win.isDestroyed()) return
  if (win.isMinimized()) win.restore()
  if (!win.isVisible()) win.show()
  win.focus()
}
protocol.registerSchemesAsPrivileged([
  {
    scheme: 'pw',
    privileges: { secure: true, standard: true, supportFetchAPI: true, corsEnabled: true },
  },
])
if (!app.requestSingleInstanceLock()) app.quit()
else {
  app.on('second-instance', (_, args) => {
    if (!win || win.isDestroyed()) {
      queue.push(...files(args))
      return
    }
    showWorkspace()
    if (win.webContents.isLoadingMainFrame()) {
      queue.push(...files(args))
      return
    }
    for (const f of files(args)) win.webContents.send('command', { file: store.grant(f) })
  })
  app.on('activate', showWorkspace)
  app
    .whenReady()
    .then(() => {
      store = new Store(app.getPath('userData'))
      protocol.handle('pw', (req) => {
        let u = new URL(req.url)
        if (
          u.host !== 'local' ||
          !/^\/(?:[\w.-]+\.(?:html|js|css|ttf|svg|wasm|png|woff2)|assets\/[\w-]+\.(?:ttf|otf))$/.test(
            u.pathname,
          )
        )
          return new Response('Not found', { status: 404 })
        return net.fetch(pathToFileURL(path.join(__dirname, '..', 'dist', u.pathname.slice(1))).href)
      })
      session.defaultSession.setPermissionRequestHandler((_, __, cb) => cb(false))
      Menu.setApplicationMenu(null)
      const { width, height } = screen.getPrimaryDisplay().workAreaSize
      win = new BrowserWindow({
        width: Math.min(width, 1376),
        height: Math.min(height, 904),
        minWidth: Math.min(width, 860),
        minHeight: Math.min(height, 490),
        frame: false,
        // A hidden Chromium window can wait indefinitely for its first paint on Windows.
        // Only automated offscreen tests should start without a native window.
        show: !inTest,
        backgroundColor: '#f8faf9',
        title: '页间 PageWeave',
        icon: path.join(__dirname, '..', 'dist', 'icon.png'),
        webPreferences: {
          ...(inTest ? { offscreen: true, backgroundThrottling: false } : {}),
          preload: path.join(__dirname, 'preload.cjs'),
          contextIsolation: true,
          nodeIntegration: false,
          sandbox: true,
        },
      })
      win.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
      win.webContents.on('will-navigate', (e) => e.preventDefault())
      win.on('close', (e) => {
        if (!closed && !win.webContents.isCrashed()) {
          e.preventDefault()
          win.webContents.send('command', 'quit')
        }
      })
      ipcMain.handle('desk', async (e, action, d = {}) => {
        if (e.senderFrame !== win.webContents.mainFrame) throw Error('无效的窗口')
        switch (action) {
          case 'boot':
            return {
              files: queue.splice(0).map((x) => store.grant(x)),
              drafts: store.drafts(),
              dir: store.dir,
            }
          case 'window':
            if (d === 'close') win.close()
            if (d === 'quit') {
              closed = true
              win.close()
            }
            if (d === 'min') win.minimize()
            if (d === 'max') win.isMaximized() ? win.unmaximize() : win.maximize()
            return
          case 'zoom':
            return win.webContents.setZoomFactor(Math.min(1.4, Math.max(0.75, d)))
          case 'pick': {
            const { filePaths } = await dialog.showOpenDialog(win, {
              properties: d.folder
                ? ['openDirectory']
                : ['openFile', ...(d.multiple ? ['multiSelections'] : [])],
              defaultPath: d.start || undefined,
              filters: d.folder
                ? []
                : [
                    {
                      name: '页间',
                      extensions: d.ext || [
                        'docx',
                        'xlsx',
                        'pptx',
                        'pdf',
                        'txt',
                        'pwmap',
                        'jpg',
                        'jpeg',
                        'png',
                        'svg',
                      ],
                    },
                  ],
            })
            return filePaths.map((x) => store.grant(x, !!d.folder))
          }
          case 'drop':
            return store.grant(d)
          case 'read':
            return store.read(d)
          case 'list':
            return store.list(d)
          case 'cache':
            return store.cache(d)
          case 'clear':
            store.db.exec('DELETE FROM idx; VACUUM')
            return
          case 'history':
            return store.history(d)
          case 'version':
            return store.version(d)
          case 'draft':
            store.draft(d)
            return store.drafts()
          case 'recover':
            return store.recover(d)
          case 'discard':
            store.discard(d)
            return store.drafts()
          case 'reveal':
            return shell.showItemInFolder(store.check(d))
          case 'save': {
            if (!d.file) {
              const name = path.basename(d.name)
              if (!supported.test(name)) throw Error('格式无效')
              let { filePath } = await dialog.showSaveDialog(win, {
                defaultPath: path.join(d.start || app.getPath('documents'), name),
                filters: [{ name: '页间', extensions: [path.extname(name).slice(1)] }],
              })
              if (!filePath) return
              if (path.extname(filePath).toLowerCase() !== path.extname(name).toLowerCase())
                throw Error('请保留原扩展名')
              if (
                d.avoid &&
                path.resolve(filePath).toLowerCase() === path.resolve(d.avoid).toLowerCase()
              )
                throw Error('请为副本选择不同的文件名')
              d.file = store.grant(filePath)
              d.base = fs.existsSync(d.file) ? hash(fs.readFileSync(d.file)) : null
            }
            return store.save(d)
          }
          case 'print':
            return win.webContents.printToPDF({
              printBackground: true,
              preferCSSPageSize: true,
              pageSize: 'A4',
              margins: { top: 0, bottom: 0, left: 0, right: 0 },
            })
          default:
            throw Error('未知操作')
        }
      })
      return win.loadURL('pw://local/index.html')
    })
    .catch((error) => {
      closed = true
      dialog.showErrorBox('页间启动失败', String(error.message || error))
      app.quit()
    })
  app.on('window-all-closed', () => app.quit())
}
