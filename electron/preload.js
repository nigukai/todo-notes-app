const { contextBridge, ipcRenderer } = require('electron')

// ── L4 存储桥 ─────────────────────────────────────────────
// 主进程在 userData 下维护 data.json（唯一真源）。preload 在页面加载前
// 同步拿到全量数据；若 data.json 还不存在，就用旧的 localStorage 做一次性迁移。
const LS_MAP = {
  todos: 'todo_notes_app_todos',
  projects: 'todo_notes_app_projects',
  schedules: 'todo_notes_app_schedules',
  notes: 'todo_notes_app_notes',
  skins: 'todo_notes_app_skins',
  theme: 'todo_notes_app_theme',
  motion: 'todo_notes_app_motion',
  custom: 'todo_notes_app_custom',
  bgsvg: 'todo_notes_app_bgsvg'
}
const RAW_FIELDS = ['theme', 'motion', 'bgsvg'] // 这三个存的是裸字符串，不做 JSON 解析

const storeInit = ipcRenderer.sendSync('store:all') || {}
let all = storeInit.data || null
let migrated = false
let migrationReport = null

if (storeInit.needsMigration) {
  const payload = {}
  const found = []
  for (const field of Object.keys(LS_MAP)) {
    let raw = null
    try { raw = localStorage.getItem(LS_MAP[field]) } catch (e) { raw = null }
    if (raw === null || raw === undefined || raw === '') continue
    if (RAW_FIELDS.includes(field)) {
      payload[field] = raw
    } else {
      try { payload[field] = JSON.parse(raw) } catch (e) {
        console.warn('[store] 迁移跳过无法解析的字段:', field, e.message)
        continue
      }
    }
    found.push(field)
  }

  if (found.length) {
    const res = ipcRenderer.sendSync('store:import', { payload, reason: 'migrate-from-localstorage' }) || {}
    migrationReport = res
    if (res.ok) {
      migrated = true
      all = res.data || payload
      console.log('[store] 迁移完成：', found.join(','), '| 条数：', JSON.stringify(res.counts || {}))
    } else {
      console.error('[store] 迁移失败，本次仍按旧 localStorage 运行：', res.error)
      all = null
    }
  } else {
    // 全新安装：给一份空数据，后续写入走 data.json
    all = { todos: [], projects: [], schedules: [], notes: [], skins: [], theme: 'ark', motion: 'auto', custom: {}, bgsvg: '' }
  }
}

const storeApi = all
  ? {
      mode: 'json',
      all,
      migrated,
      migrationReport,
      paths: storeInit.paths || {},
      // 单字段写入：数组 / 对象 / 字符串（theme、motion、bgsvg 传字符串）
      set: (key, value) => ipcRenderer.send('store:set', { key, value }),
      flush: () => ipcRenderer.send('store:flush'),
      backup: () => ipcRenderer.invoke('store:backup'),
      // 外部（API / MCP）改了数据后，主进程推新数据过来
      onChanged: (cb) => {
        const handler = (_e, payload) => { try { cb(payload) } catch (err) { console.error('[store] onChanged 处理失败', err) } }
        ipcRenderer.on('store:changed', handler)
        return () => ipcRenderer.removeListener('store:changed', handler)
      }
    }
  : null // 迁移失败时保持 null，渲染层自动退回 localStorage

contextBridge.exposeInMainWorld('electronAPI', {
  // 日程提醒 → Windows 系统通知
  notify: (payload) => ipcRenderer.send('notify', payload),
  // 标题栏按钮配色（仅传 color / symbolColor 两个十六进制字符串）
  setTitleBar: (payload) => ipcRenderer.send('set-titlebar', payload),
  // L4 数据存储
  store: storeApi
})
