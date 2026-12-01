const { contextBridge, ipcRenderer } = require('electron')

// 在渲染进程暴露安全的 native 通知接口
contextBridge.exposeInMainWorld('electronAPI', {
  notify: (payload) => ipcRenderer.send('notify', payload),
  // 标题栏按钮配色（仅传 color / symbolColor 两个十六进制字符串）
  setTitleBar: (payload) => ipcRenderer.send('set-titlebar', payload)
})
