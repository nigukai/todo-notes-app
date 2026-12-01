const { app, BrowserWindow, Tray, Menu, nativeImage, session, dialog, Notification, ipcMain } = require('electron')
const path = require('path')

let mainWindow = null
const TITLEBAR_H = 36   // 与 style.css 的 --titlebar-h 保持一致
let tray = null
let isQuitting = false

function showWindow () {
  if (!mainWindow) return
  if (mainWindow.isMinimized()) mainWindow.restore()
  mainWindow.show()
  mainWindow.focus()
}

function createWindow () {
  mainWindow = new BrowserWindow({
    width: 1280,
    height: 880,
    minWidth: 960,
    minHeight: 640,
    title: '待办管理与便签',
    autoHideMenuBar: true,
    // 标题栏融入界面：隐藏系统白条，保留原生最小化/最大化/关闭（拖动、双击最大化、Win11 贴靠都还在）。
    // 颜色初值取 ARK 默认壳色；渲染进程切换家族后通过 setTitleBar 同步。
    titleBarStyle: 'hidden',
    titleBarOverlay: { color: '#080a0b', symbolColor: '#f4f6f6', height: TITLEBAR_H },
    backgroundColor: '#080a0b',
    icon: path.join(__dirname, 'icon.png'),
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
      preload: path.join(__dirname, 'preload.js')
    }
  })

  mainWindow.setMenuBarVisibility(false)
  mainWindow.loadFile(path.join(__dirname, '..', 'dist', 'index.html'))

  // 点击“关闭”按钮 → 不退出，缩小到任务栏（保持运行）
  mainWindow.on('close', (event) => {
    if (!isQuitting) {
      event.preventDefault()
      mainWindow.minimize()
    }
  })

  // 最小化后仍在后台运行（位于任务栏，可随时点开）
}

function createTray () {
  let icon
  const iconPath = path.join(__dirname, 'icon.png')
  try { icon = nativeImage.createFromPath(iconPath) } catch (e) { icon = null }
  if (!icon || icon.isEmpty()) {
    icon = nativeImage.createFromDataURL(
      'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAYAAAAf8/9hAAAAcklEQVR42mNgGAWjYBSMglEwCkbBKBgFo2AUjIJRMApGwSgYBaNgFIyCUTAKRsEoGAWjYBSMglEwCkbBKBgFo2AUjIJRMApGwSgYBaNgFIyCUTAKRsEoGAWjYBSMglEwCkbBKBgFo2AUjIJRMApGwSgYBeBoBHqAHFqFT+QAAAAASUVORK5CYII='
    )
  }
  tray = new Tray(icon)
  tray.setToolTip('待办管理与便签')

  const contextMenu = Menu.buildFromTemplate([
    { label: '显示主窗口', click: () => showWindow() },
    { type: 'separator' },
    { label: '退出', click: () => { isQuitting = true; app.quit() } }
  ])
  tray.setContextMenu(contextMenu)
  tray.on('click', () => {
    if (mainWindow && mainWindow.isVisible() && !mainWindow.isMinimized()) mainWindow.minimize()
    else showWindow()
  })
}

app.whenReady().then(() => {
  createWindow()
  createTray()

  // 标题栏按钮配色：渲染进程切换家族后同步（仅接受十六进制颜色，其余忽略）
  const HEX = /^#(?:[0-9a-fA-F]{3}|[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/
  ipcMain.on('set-titlebar', (event, payload) => {
    try {
      if (!mainWindow || mainWindow.isDestroyed() || typeof mainWindow.setTitleBarOverlay !== 'function') return
      const color = payload && HEX.test(payload.color) ? payload.color : null
      const symbolColor = payload && HEX.test(payload.symbolColor) ? payload.symbolColor : null
      if (!color || !symbolColor) return
      mainWindow.setTitleBarOverlay({ color, symbolColor, height: TITLEBAR_H })
      mainWindow.setBackgroundColor(color)
    } catch (e) {
      console.error('设置标题栏颜色失败:', e)
    }
  })

  // 日程提醒 → Windows 原生系统通知
  ipcMain.on('notify', (event, payload) => {
    try {
      if (Notification.isSupported()) {
        new Notification({
          title: (payload && payload.title) || '待办管理与便签',
          body: (payload && payload.body) || '',
          icon: path.join(__dirname, 'icon.png'),
          silent: false
        }).show()
      }
    } catch (e) {
      console.error('通知失败:', e)
    }
  })

  // Excel 导出下载 → 弹出“另存为”对话框
  session.defaultSession.on('will-download', (event, item) => {
    const defaultPath = path.join(app.getPath('downloads'), item.getFilename())
    const filePath = dialog.showSaveDialogSync({
      title: '保存导出的 Excel',
      defaultPath
    })
    if (filePath) item.setSavePath(filePath)
    else item.cancel()
  })

  app.on('activate', () => {
    if (BrowserWindow.getAllWindows().length === 0) createWindow()
    else showWindow()
  })
})

// 关闭所有窗口时不退出，保持托盘/任务栏后台运行
app.on('window-all-closed', () => {})

app.on('before-quit', () => { isQuitting = true })
