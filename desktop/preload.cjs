const { contextBridge, ipcRenderer, webUtils } = require('electron')
contextBridge.exposeInMainWorld('desk', {
  call: (action, data) => ipcRenderer.invoke('desk', action, data),
  on: (handler) => ipcRenderer.on('command', (_, arg) => handler(arg)),
  drop: (file) => ipcRenderer.invoke('desk', 'drop', webUtils.getPathForFile(file)),
})
