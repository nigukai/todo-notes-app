'use strict'

/**
 * L4 存储层：把 localStorage 里的 9 个键搬进 userData 下的单个 data.json。
 *
 * 设计要点
 * - 唯一真源：只有在没有主进程的网页端(dev)才用 localStorage，两者不混用
 * - 原子写：写 data.json.tmp → fsync → rename 覆盖
 * - 防抖 400ms；退出前 before-quit 强制 flush
 * - 每次写成功追加一行 audit.jsonl；启动/迁移前做一份 backups/ 快照（保留 20 份）
 * - 数据缺失(data.json 不存在)时上报 needsMigration，由 preload 用旧 localStorage 迁移
 */

const fs = require('fs')
const path = require('path')

const SCHEMA_VERSION = 1
const FIELDS = ['todos', 'projects', 'schedules', 'notes', 'skins', 'theme', 'motion', 'custom', 'bgsvg']
const ARRAY_FIELDS = ['todos', 'projects', 'schedules', 'notes', 'skins']
const STRING_FIELDS = ['theme', 'motion', 'bgsvg']
const BACKUP_KEEP = 20
const DEBOUNCE_MS = 400

function createStore (dir, log = console) {
  const dataFile = path.join(dir, 'data.json')
  const tmpFile = dataFile + '.tmp'
  const backupDir = path.join(dir, 'backups')
  const auditFile = path.join(dir, 'audit.jsonl')

  /** null 表示还没有 data.json（需要迁移） */
  let data = null
  let dirty = false
  let timer = null
  let lastError = ''

  const emptyData = () => {
    const o = { schemaVersion: SCHEMA_VERSION, updatedAt: '' }
    FIELDS.forEach(f => { o[f] = ARRAY_FIELDS.includes(f) ? [] : (STRING_FIELDS.includes(f) ? '' : {}) })
    return o
  }

  // ── 读取 ────────────────────────────────────────────────
  function load () {
    try {
      const raw = fs.readFileSync(dataFile, 'utf8')
      const obj = JSON.parse(raw)
      if (!obj || typeof obj !== 'object' || Array.isArray(obj)) throw new Error('data.json 结构不对')
      data = obj
      log.log('[store] loaded data.json,', Object.keys(obj).length, 'fields,',
        'todos=' + ((obj.todos || []).length), 'projects=' + ((obj.projects || []).length))
    } catch (e) {
      if (e.code === 'ENOENT') {
        log.log('[store] data.json 不存在 → 需要从 localStorage 迁移')
      } else {
        lastError = e.message
        log.error('[store] 读取 data.json 失败：', e.message)
      }
      data = null
    }
  }

  // ── 备份 ────────────────────────────────────────────────
  function backup (reason) {
    try {
      if (!fs.existsSync(dataFile)) return null
      fs.mkdirSync(backupDir, { recursive: true })
      const d = new Date()
      const stamp = `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, '0')}${String(d.getDate()).padStart(2, '0')}` +
        `-${String(d.getHours()).padStart(2, '0')}${String(d.getMinutes()).padStart(2, '0')}${String(d.getSeconds()).padStart(2, '0')}`
      const dst = path.join(backupDir, `data-${stamp}.json`)
      fs.copyFileSync(dataFile, dst)
      const files = fs.readdirSync(backupDir).filter(f => /^data-.*\.json$/.test(f)).sort()
      files.slice(0, Math.max(0, files.length - BACKUP_KEEP)).forEach(f => {
        try { fs.unlinkSync(path.join(backupDir, f)) } catch (e) {}
      })
      log.log('[store] 快照 →', path.basename(dst), '(' + reason + ')')
      return dst
    } catch (e) {
      log.error('[store] 快照失败：', e.message)
      return null
    }
  }

  // ── 原子写 ──────────────────────────────────────────────
  function writeNow (reason) {
    if (!data) return false
    try {
      data.schemaVersion = SCHEMA_VERSION
      data.updatedAt = new Date().toISOString()
      const json = JSON.stringify(data, null, 2)
      fs.mkdirSync(dir, { recursive: true })
      const fd = fs.openSync(tmpFile, 'w')
      fs.writeFileSync(fd, json, 'utf8')
      fs.fsyncSync(fd)
      fs.closeSync(fd)
      fs.renameSync(tmpFile, dataFile)   // Windows 上 rename 覆盖同名文件是原子的
      dirty = false
      audit(reason, json.length)
      return true
    } catch (e) {
      lastError = e.message
      log.error('[store] 写入失败：', e.message)
      return false
    }
  }

  function audit (reason, bytes) {
    try {
      const line = JSON.stringify({
        ts: new Date().toISOString(),
        reason,
        bytes,
        counts: {
          todos: (data.todos || []).length,
          projects: (data.projects || []).length,
          schedules: (data.schedules || []).length,
          sketches: (data.skins || []).length
        }
      })
      fs.appendFileSync(auditFile, line + '\n', 'utf8')
    } catch (e) {}
  }

  function schedule (reason) {
    dirty = true
    clearTimeout(timer)
    timer = setTimeout(() => writeNow(reason), DEBOUNCE_MS)
  }

  function flush () {
    clearTimeout(timer)
    if (dirty) return writeNow('flush')
    return true
  }

  // ── 校验 + 写入单个字段 ─────────────────────────────────
  function normalize (field, value) {
    if (!FIELDS.includes(field)) return { ok: false, error: '未知字段 ' + field }
    if (value === null || value === undefined) return { ok: true, value: ARRAY_FIELDS.includes(field) ? [] : (STRING_FIELDS.includes(field) ? '' : {}) }
    if (ARRAY_FIELDS.includes(field) && !Array.isArray(value)) return { ok: false, error: field + ' 必须是数组' }
    if (STRING_FIELDS.includes(field) && typeof value !== 'string') return { ok: false, error: field + ' 必须是字符串' }
    if (field === 'custom' && (typeof value !== 'object' || Array.isArray(value))) return { ok: false, error: 'custom 必须是对象' }
    return { ok: true, value }
  }

  function set (field, value) {
    if (!data) data = emptyData()
    const n = normalize(field, value)
    if (!n.ok) { log.error('[store] 拒绝写入：', n.error); return false }
    data[field] = n.value
    schedule('set:' + field)
    return true
  }

  function setMany (obj, reason = 'setMany') {
    if (!data) data = emptyData()
    let ok = 0
    for (const [k, v] of Object.entries(obj || {})) {
      const n = normalize(k, v)
      if (n.ok) { data[k] = n.value; ok++ }
    }
    dirty = true
    writeNow(reason)
    return ok
  }

  /** 迁移：payload 形如 { todos: [...], projects: [...], theme: 'ark', ... } */
  function importAll (payload, reason = 'import') {
    const d = emptyData()
    const report = { ok: false, filled: [], skipped: [], counts: {} }
    for (const [k, v] of Object.entries(payload || {})) {
      const n = normalize(k, v)
      if (!n.ok || n.value === undefined || n.value === null) { report.skipped.push(k); continue }
      d[k] = n.value
      report.filled.push(k)
    }
    for (const f of ARRAY_FIELDS) report.counts[f] = (d[f] || []).length
    if (!report.filled.length) return { ...report, error: '没有可用字段' }

    if (data) backup('before-import')     // 已有数据先留底
    data = d
    dirty = true
    const written = writeNow(reason)
    return { ...report, ok: written, data }
  }

  // ── 对外 ────────────────────────────────────────────────
  load()
  if (data) backup('startup')

  return {
    get all () { return data },
    get needsMigration () { return data === null },
    get lastError () { return lastError },
    get paths () { return { dir, dataFile, backupDir, auditFile } },
    set,
    setMany,
    importAll,
    flush,
    writeNow,
    backup,
    snapshot: () => JSON.parse(JSON.stringify(data || {}))
  }
}

module.exports = { createStore, SCHEMA_VERSION, FIELDS }
