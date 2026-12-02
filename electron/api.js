'use strict'

/**
 * L1：本地 HTTP API（跑在 Electron 主进程内，不新增进程）
 *
 * - 只监听 127.0.0.1，外部网络访问不到
 * - 每个请求都要带 X-Api-Token（首次启动自动生成 api.token）
 * - 写操作一律走 store（内存 + 400ms 防抖落盘），写完后广播给界面重载
 * - 配置：userData/api.json  { enabled, port }
 */

const http = require('http')
const fs = require('fs')
const path = require('path')
const crypto = require('crypto')

const DEFAULT_PORT = 7788
const MAX_BODY = 2 * 1024 * 1024 // 2MB
const TODO_STATUS = ['pending', 'completed', 'cancelled']

const nowStr = () => {
  const d = new Date()
  const p = n => String(n).padStart(2, '0')
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`
}
const todayStr = () => nowStr().slice(0, 10)

function createApi (opts) {
  const { store, dir, onChange = () => {}, log = console } = opts

  const configFile = path.join(dir, 'api.json')
  const tokenFile = path.join(dir, 'api.token')

  // ── 配置 ────────────────────────────────────────────────
  function readConfig () {
    const cfg = { enabled: true, port: DEFAULT_PORT }
    try {
      const raw = fs.readFileSync(configFile, 'utf8')
      const o = JSON.parse(raw)
      if (typeof o.enabled === 'boolean') cfg.enabled = o.enabled
      if (Number.isInteger(o.port) && o.port > 1024 && o.port < 65536) cfg.port = o.port
    } catch (e) {
      if (e.code !== 'ENOENT') log.error('[api] api.json 读取失败，使用默认值：', e.message)
      try { fs.writeFileSync(configFile, JSON.stringify(cfg, null, 2), 'utf8') } catch (e2) {}
    }
    return cfg
  }

  function readToken (force = false) {
    try {
      if (!force) {
        const t = fs.readFileSync(tokenFile, 'utf8').trim()
        if (t.length >= 16) return t
      }
    } catch (e) {}
    const t = crypto.randomBytes(24).toString('base64url')
    try { fs.writeFileSync(tokenFile, t, { encoding: 'utf8', mode: 0o600 }) } catch (e) { log.error('[api] 写 token 失败：', e.message) }
    return t
  }

  const cfg = readConfig()
  const token = readToken()
  let server = null
  let actualPort = cfg.port

  // ── 工具 ────────────────────────────────────────────────
  const data = () => store.all || {}
  const arr = k => (Array.isArray(data()[k]) ? data()[k] : [])

  function commit (patch, reason) {
    for (const [k, v] of Object.entries(patch)) store.set(k, v)
    store.writeNow(reason)          // 立即落盘（API 调用方需要可预期的结果）
    try { onChange(reason) } catch (e) {}   // 广播给界面重载
  }

  function send (res, code, obj) {
    const body = JSON.stringify(obj)
    res.writeHead(code, {
      'Content-Type': 'application/json; charset=utf-8',
      'Content-Length': Buffer.byteLength(body),
      'Cache-Control': 'no-store'
    })
    res.end(body)
  }

  function readBody (req) {
    return new Promise((resolve, reject) => {
      let size = 0
      const chunks = []
      req.on('data', c => {
        size += c.length
        if (size > MAX_BODY) { reject(new Error('请求体过大')); req.destroy(); return }
        chunks.push(c)
      })
      req.on('end', () => {
        if (!chunks.length) return resolve({})
        let text = Buffer.concat(chunks).toString('utf8')
        // 非法 UTF-8（例如 Windows 上用 curl -d 内联中文会按 GBK 发送）→ 明确报错，别存进去
        if (text.includes('\uFFFD')) {
          return reject(new Error('请求体不是合法的 UTF-8。Windows 上用 curl 时请先把中文写入 UTF-8 文件，再用 --data-binary @file 发送'))
        }
        try { resolve(JSON.parse(text)) } catch (e) { reject(new Error('JSON 解析失败')) }
      })
      req.on('error', reject)
    })
  }

  const bad = (res, msg, code = 400) => send(res, code, { ok: false, error: msg })
  const notFound = (res, what) => send(res, 404, { ok: false, error: what + ' 不存在' })

  // ── 业务：事项 ──────────────────────────────────────────
  function findTodo (id) { return arr('todos').find(t => t.id === id) }

  function listTodos (q) {
    let list = arr('todos').slice()
    if (q.status && TODO_STATUS.includes(q.status)) list = list.filter(t => t.status === q.status)
    if (q.project) list = list.filter(t => t.projectId === q.project)
    if (q.q) {
      const kw = String(q.q).toLowerCase()
      list = list.filter(t => (t.title || '').toLowerCase().includes(kw) || (t.remark || '').toLowerCase().includes(kw))
    }
    const limit = Math.min(Number(q.limit) || 500, 5000)

    const projectMap = {}
    arr('projects').forEach(p => { projectMap[p.id] = p })
    return list
      .sort((a, b) => String(b.createdAt || '').localeCompare(String(a.createdAt || '')))
      .slice(0, limit)
      .map(t => ({
        ...t,
        projectNo: t.projectId && projectMap[t.projectId] ? projectMap[t.projectId].projectNo : '',
        projectName: t.projectId && projectMap[t.projectId] ? projectMap[t.projectId].projectName : ''
      }))
  }

  function addTodo (b) {
    const title = String(b.title || '').trim()
    if (!title) throw new Error('title 不能为空')
    if (b.projectId && !arr('projects').some(p => p.id === b.projectId)) throw new Error('projectId 不存在')
    const todo = {
      id: 'u-' + crypto.randomUUID(),
      title,
      remark: String(b.remark || '').trim(),
      projectId: String(b.projectId || ''),
      status: TODO_STATUS.includes(b.status) ? b.status : 'pending',
      createdAt: String(b.createdAt || nowStr()).slice(0, 16),
      completedAt: ''
    }
    commit({ todos: [todo, ...arr('todos')] }, 'api:add-todo')
    return todo
  }

  function patchTodo (id, b) {
    const t = findTodo(id)
    if (!t) return null
    const next = { ...t }
    if (b.title !== undefined) next.title = String(b.title).trim()
    if (b.remark !== undefined) next.remark = String(b.remark)
    if (b.projectId !== undefined) {
      if (b.projectId && !arr('projects').some(p => p.id === b.projectId)) throw new Error('projectId 不存在')
      next.projectId = String(b.projectId || '')
    }
    if (b.status !== undefined && TODO_STATUS.includes(b.status)) next.status = b.status
    if (b.createdAt !== undefined) next.createdAt = String(b.createdAt).slice(0, 16)
    if (b.completedAt !== undefined) next.completedAt = String(b.completedAt).slice(0, 16)
    if (next.status === 'completed' && !next.completedAt) next.completedAt = nowStr()
    if (next.status !== 'completed') next.completedAt = ''
    commit({ todos: arr('todos').map(x => (x.id === id ? next : x)) }, 'api:patch-todo')
    return next
  }

  function setStatus (id, status) {
    const t = findTodo(id)
    if (!t) return null
    const next = { ...t, status, completedAt: status === 'completed' ? (t.completedAt || nowStr()) : '' }
    commit({ todos: arr('todos').map(x => (x.id === id ? next : x)) }, 'api:' + status)
    return next
  }

  function deleteTodo (id) {
    if (!findTodo(id)) return false
    commit({ todos: arr('todos').filter(t => t.id !== id) }, 'api:delete-todo')
    return true
  }

  // ── 业务：项目 ──────────────────────────────────────────
  function listProjects (q) {
    let list = arr('projects').slice()
    if (q.customer) list = list.filter(p => p.customer === q.customer)
    if (q.q) {
      const kw = String(q.q).toLowerCase()
      list = list.filter(p => ['customer', 'projectNo', 'contractNo', 'designNo', 'projectName', 'remark']
        .some(k => String(p[k] || '').toLowerCase().includes(kw)))
    }
    const counts = {}
    arr('todos').forEach(t => { if (t.projectId) counts[t.projectId] = (counts[t.projectId] || 0) + 1 })
    return list
      .sort((a, b) => String(b.date || '').localeCompare(String(a.date || '')))
      .map(p => ({ ...p, todoCount: counts[p.id] || 0 }))
  }

  const PROJ_FIELDS = ['customer', 'date', 'projectNo', 'contractNo', 'designNo', 'projectName', 'remark']

  function addProject (b) {
    const name = String(b.projectName || '').trim()
    const no = String(b.projectNo || '').trim()
    if (!name && !no) throw new Error('projectName 与 projectNo 至少填一个')
    const p = { id: 'p-' + crypto.randomUUID(), ...Object.fromEntries(PROJ_FIELDS.map(k => [k, String(b[k] || '').trim()])) }
    commit({ projects: [p, ...arr('projects')] }, 'api:add-project')
    return p
  }

  function patchProject (id, b) {
    const cur = arr('projects').find(p => p.id === id)
    if (!cur) return null
    const next = { ...cur }
    PROJ_FIELDS.forEach(k => { if (b[k] !== undefined) next[k] = String(b[k] || '').trim() })
    commit({ projects: arr('projects').map(p => (p.id === id ? next : p)) }, 'api:patch-project')
    return next
  }

  function deleteProject (id) {
    if (!arr('projects').some(p => p.id === id)) return false
    const todos = arr('todos').map(t => (t.projectId === id ? { ...t, projectId: '' } : t))
    commit({ projects: arr('projects').filter(p => p.id !== id), todos }, 'api:delete-project')
    return true
  }

  // ── 业务：日程 / 看板 / 备份 ────────────────────────────
  function listSchedules () {
    return arr('schedules').slice().sort((a, b) => String(a.startTime || '').localeCompare(String(b.startTime || '')))
  }

  function addSchedule (b) {
    const title = String(b.title || '').trim()
    if (!title) throw new Error('title 不能为空')
    if (!b.startTime) throw new Error('startTime 必填（YYYY-MM-DDTHH:mm）')
    const s = {
      id: String(Date.now()) + Math.floor(Math.random() * 1000),
      title,
      startTime: String(b.startTime),
      endTime: String(b.endTime || b.startTime),
      remindBeforeStart: Number.isFinite(b.remindBeforeStart) ? b.remindBeforeStart : 30,
      remindBeforeEnd: Number.isFinite(b.remindBeforeEnd) ? b.remindBeforeEnd : 10
    }
    commit({ schedules: [...arr('schedules'), s] }, 'api:add-schedule')
    return s
  }

  function dashboard (q) {
    const now = new Date()
    const dayKey = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
    const monthKey = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`
    const parseDay = s => { const [y, m, d] = String(s || '').split('-').map(Number); return new Date(y || 1970, (m || 1) - 1, d || 1) }
    const dateOf = s => String(s || '').slice(0, 10)

    let start, end, grain
    const range = q.range || 'month'
    if (range === 'week') {
      const back = (now.getDay() + 6) % 7
      start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - back)
      end = new Date(now.getFullYear(), now.getMonth(), now.getDate() - back + 6)
      grain = 'day'
    } else if (range === 'month') {
      start = new Date(now.getFullYear(), now.getMonth(), 1)
      end = new Date(now.getFullYear(), now.getMonth() + 1, 0)
      grain = 'day'
    } else if (range === 'custom' && q.from && q.to) {
      const a = parseDay(q.from); const b = parseDay(q.to)
      start = a <= b ? a : b; end = a <= b ? b : a
      grain = (end - start) / 86400000 <= 62 ? 'day' : 'month'
    } else {
      const months = Math.min(Math.max(Number(q.months) || 12, 1), 60)
      start = new Date(now.getFullYear(), now.getMonth() - (months - 1), 1)
      end = now; grain = 'month'
    }
    const startKey = dayKey(start); const endKey = dayKey(end)
    const inRange = s => { const k = dateOf(s); return !!k && k >= startKey && k <= endKey }
    const bucketOf = s => (grain === 'day' ? dateOf(s) : dateOf(s).slice(0, 7))

    const buckets = []
    if (grain === 'day') {
      for (let d = new Date(start.getTime()); d <= end && buckets.length < 400; d.setDate(d.getDate() + 1)) buckets.push(dayKey(d))
    } else {
      const cur = new Date(start.getFullYear(), start.getMonth(), 1)
      const last = new Date(end.getFullYear(), end.getMonth(), 1)
      while (cur <= last && buckets.length < 240) { buckets.push(monthKey(cur)); cur.setMonth(cur.getMonth() + 1) }
    }
    const idx = {}; buckets.forEach((k, i) => { idx[k] = i })
    const zeros = () => buckets.map(() => 0)

    const projIn = arr('projects').filter(p => inRange(p.date))
    const todoIn = arr('todos').filter(t => inRange(t.createdAt))
    const doneIn = arr('todos').filter(t => t.status === 'completed' && inRange(t.completedAt))

    const projectSeries = zeros(); projIn.forEach(p => { const i = idx[bucketOf(p.date)]; if (i !== undefined) projectSeries[i]++ })
    const todoNew = zeros(); todoIn.forEach(t => { const i = idx[bucketOf(t.createdAt)]; if (i !== undefined) todoNew[i]++ })
    const todoDone = zeros(); doneIn.forEach(t => { const i = idx[bucketOf(t.completedAt)]; if (i !== undefined) todoDone[i]++ })

    const custMap = {}
    projIn.forEach(p => { const c = p.customer || '未填写客户'; custMap[c] = (custMap[c] || 0) + 1 })
    const byCustomer = Object.entries(custMap).sort((a, b) => b[1] - a[1]).map(([label, value]) => ({ label, value }))

    const completed = todoIn.filter(t => t.status === 'completed').length
    const cancelled = todoIn.filter(t => t.status === 'cancelled').length
    const pending = todoIn.filter(t => t.status === 'pending').length
    const linked = todoIn.filter(t => t.projectId).length

    return {
      range: { from: startKey, to: endKey, grain },
      totals: {
        projects: projIn.length,
        customers: Object.keys(custMap).length,
        todos: todoIn.length,
        completed, pending, cancelled,
        doneInRange: doneIn.length,
        linked,
        completionRate: todoIn.length ? Math.round((completed / todoIn.length) * 100) : 0,
        linkRate: todoIn.length ? Math.round((linked / todoIn.length) * 100) : 0
      },
      buckets,
      series: { projects: projectSeries, todosNew: todoNew, todosDone: todoDone },
      byCustomer
    }
  }

  // ── 路由 ────────────────────────────────────────────────
  async function handle (req, res) {
    const u = new URL(req.url, 'http://127.0.0.1')
    const p = u.pathname.replace(/\/+$/, '') || '/'
    const q = Object.fromEntries(u.searchParams.entries())
    const m = req.method

    if (p === '/api/health') {
      const t = data()
      return send(res, 200, {
        ok: true,
        version: opts.version,
        counts: {
          todos: arr('todos').length, projects: arr('projects').length,
          schedules: arr('schedules').length, notes: arr('notes').length
        },
        updatedAt: t.updatedAt || '',
        paths: { data: store.paths.dataFile }
      })
    }

    // ── todos ──
    if (p === '/api/todos' && m === 'GET') return send(res, 200, { ok: true, items: listTodos(q), total: arr('todos').length })
    if (p === '/api/todos' && m === 'POST') return send(res, 201, { ok: true, item: addTodo(await readBody(req)) })

    let mt = p.match(/^\/api\/todos\/([^/]+)$/)
    if (mt) {
      const id = decodeURIComponent(mt[1])
      if (m === 'GET') { const t = findTodo(id); return t ? send(res, 200, { ok: true, item: t }) : notFound(res, '事项') }
      if (m === 'PATCH') return send(res, 200, { ok: true, item: patchTodo(id, await readBody(req)) })
      if (m === 'DELETE') {
        if (q.confirm !== 'true') return bad(res, '删除需要显式带 confirm=true', 428)
        return deleteTodo(id) ? send(res, 200, { ok: true }) : notFound(res, '事项')
      }
    }
    let ma = p.match(/^\/api\/todos\/([^/]+)\/(complete|cancel|reopen)$/)
    if (ma && m === 'POST') {
      const status = { complete: 'completed', cancel: 'cancelled', reopen: 'pending' }[ma[2]]
      const r = setStatus(decodeURIComponent(ma[1]), status)
      return r ? send(res, 200, { ok: true, item: r }) : notFound(res, '事项')
    }

    // ── projects ──
    if (p === '/api/projects' && m === 'GET') return send(res, 200, { ok: true, items: listProjects(q), total: arr('projects').length })
    if (p === '/api/projects' && m === 'POST') return send(res, 201, { ok: true, item: addProject(await readBody(req)) })
    let mp = p.match(/^\/api\/projects\/([^/]+)$/)
    if (mp) {
      const id = decodeURIComponent(mp[1])
      if (m === 'PATCH') return send(res, 200, { ok: true, item: patchProject(id, await readBody(req)) })
      if (m === 'DELETE') {
        if (q.confirm !== 'true') return bad(res, '删除需要显式带 confirm=true', 428)
        return deleteProject(id) ? send(res, 200, { ok: true }) : notFound(res, '项目')
      }
    }
    let ml = p.match(/^\/api\/projects\/([^/]+)\/link$/)
    if (ml && m === 'POST') {
      const b = await readBody(req)
      const r = patchTodo(String(b.todoId || ''), { projectId: decodeURIComponent(ml[1]) })
      return r ? send(res, 200, { ok: true, item: r }) : notFound(res, '事项')
    }

    // ── schedules ──
    if (p === '/api/schedules' && m === 'GET') return send(res, 200, { ok: true, items: listSchedules() })
    if (p === '/api/schedules' && m === 'POST') return send(res, 201, { ok: true, item: addSchedule(await readBody(req)) })

    // ── dashboard / backup ──
    if (p === '/api/dashboard' && m === 'GET') return send(res, 200, { ok: true, ...dashboard(q) })
    if (p === '/api/backup' && m === 'POST') {
      const f = store.backup('api')
      return send(res, 200, { ok: !!f, file: f || '' })
    }

    return bad(res, '未知接口 ' + m + ' ' + p, 404)
  }

  // ── 启动 / 停止 ────────────────────────────────────────
  function start () {
    if (!cfg.enabled) { log.log('[api] api.json 里 enabled=false，未启动'); return null }
    server = http.createServer((req, res) => {
      // 只允许本机回环
      const ra = req.socket.remoteAddress || ''
      if (!(ra.includes('127.0.0.1') || ra.includes('::1'))) { res.writeHead(403); return res.end('forbidden') }

      const got = req.headers['x-api-token'] || (req.headers.authorization || '').replace(/^Bearer\s+/i, '')
      if (got !== token) {
        log.warn?.('[api] token 不匹配，来自', ra, req.url)
        return send(res, 401, { ok: false, error: 'token 无效（见 api.token）' })
      }
      handle(req, res).catch(e => {
        log.error('[api] 处理失败:', e)
        if (!res.headersSent) send(res, 500, { ok: false, error: e.message })
      })
    })

    server.on('error', e => {
      log.error('[api] 启动失败:', e.message)
      if (e.code === 'EADDRINUSE') log.error('[api] 端口被占用，请在 api.json 里改 port')
    })

    server.listen(cfg.port, '127.0.0.1', () => {
      actualPort = server.address().port
      log.log(`[api] 已启动 http://127.0.0.1:${actualPort}  (token 见 api.token)`)
    })
    return server
  }

  function stop () {
    try { server && server.close() } catch (e) {}
    server = null
  }

  return { start, stop, get port () { return actualPort }, get token () { return token }, configFile, tokenFile, server: () => server }
}

module.exports = { createApi, DEFAULT_PORT }
