#!/usr/bin/env node
'use strict'

/**
 * L2：MCP 服务（stdio），把「待办管理与便签」的本地 HTTP 接口包装成工具。
 *
 * 依赖：应用正在运行（双击 exe 即可），它会在 127.0.0.1:7788 上提供 API。
 * 配置不需要手工填：端口读 userData/api.json，token 读 userData/api.token。
 *
 * 手工试跑：node mcp/server.js   （然后往 stdin 写 JSON-RPC 行）
 */

const fs = require('fs')
const path = require('path')
const readline = require('readline')

const PROTOCOL = '2024-11-05'
const SERVER_INFO = { name: 'todo-notes', version: '1.0.0' }

// ── 定位应用数据目录 ──────────────────────────────────────
function dataDir () {
  if (process.env.TODO_DATA_DIR) return process.env.TODO_DATA_DIR
  const appdata = process.env.APPDATA || path.join(process.env.USERPROFILE || '', 'AppData', 'Roaming')
  return path.join(appdata, 'todo-notes-app')
}

function readJson (file, fallback) {
  try { return JSON.parse(fs.readFileSync(file, 'utf8')) } catch (e) { return fallback }
}

const DIR = dataDir()
const cfg = readJson(path.join(DIR, 'api.json'), { enabled: true, port: 7788 })
const PORT = Number(process.env.TODO_API_PORT) || (cfg && cfg.port) || 7788
let token = process.env.TODO_API_TOKEN || ''
if (!token) {
  try { token = fs.readFileSync(path.join(DIR, 'api.token'), 'utf8').trim() } catch (e) {}
}
const BASE = `http://127.0.0.1:${PORT}`

// ── 调 API ────────────────────────────────────────────────
async function call (method, endpoint, { query, body } = {}) {
  const url = new URL(BASE + endpoint)
  if (query) {
    for (const [k, v] of Object.entries(query)) {
      if (v !== undefined && v !== null && v !== '') url.searchParams.set(k, String(v))
    }
  }
  const init = {
    method,
    headers: { 'X-Api-Token': token, 'Content-Type': 'application/json' },
    signal: AbortSignal.timeout(15000)
  }
  if (body !== undefined) init.body = JSON.stringify(body)

  let res
  try {
    res = await fetch(url, init)
  } catch (e) {
    throw new Error(`连不上应用（${BASE}）。请先双击「待办管理与便签」exe 让它运行。原始错误：${e.message}`)
  }
  const text = await res.text()
  let json
  try { json = JSON.parse(text) } catch (e) { json = { raw: text } }
  if (!res.ok) throw new Error(`接口返回 ${res.status}：${json.error || text.slice(0, 200)}`)
  return json
}

// ── 工具定义 ──────────────────────────────────────────────
const S = (t, d, extra = {}) => ({ type: t, description: d, ...extra })

const TOOLS = [
  {
    name: 'app_health',
    description: '查看应用状态：版本、事项/项目/日程条数、数据文件位置。也用于确认接口是否可用。',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
    run: () => call('GET', '/api/health')
  },
  {
    name: 'todo_list',
    description: '查询待办事项。可按状态、关键词、关联项目过滤，默认按创建时间倒序，最多 500 条。',
    inputSchema: {
      type: 'object',
      properties: {
        status: S('string', 'pending / completed / cancelled，留空为全部', { enum: ['pending', 'completed', 'cancelled'] }),
        keyword: S('string', '在标题与备注里搜索'),
        project: S('string', '项目 id（可用 project_list 查）'),
        limit: S('number', '返回条数上限，默认 500')
      },
      additionalProperties: false
    },
    run: (a) => call('GET', '/api/todos', { query: { status: a.status, q: a.keyword, project: a.project, limit: a.limit } })
  },
  {
    name: 'todo_add',
    description: '新增一条待办。可选关联项目（projectId）与指定创建时间（YYYY-MM-DD HH:mm）。',
    inputSchema: {
      type: 'object',
      properties: {
        title: S('string', '事项内容（必填）'),
        remark: S('string', '备注'),
        projectId: S('string', '关联的项目 id'),
        createdAt: S('string', '创建时间，默认当前时间')
      },
      required: ['title'],
      additionalProperties: false
    },
    run: (a) => call('POST', '/api/todos', { body: a })
  },
  {
    name: 'todo_update',
    description: '修改一条待办的部分字段（标题 / 备注 / 关联项目 / 状态 / 时间）。',
    inputSchema: {
      type: 'object',
      properties: {
        id: S('string', '事项 id（必填）'),
        title: S('string', '新标题'),
        remark: S('string', '新备注'),
        projectId: S('string', '新关联项目 id（传空字符串表示解除）'),
        status: S('string', 'pending / completed / cancelled', { enum: ['pending', 'completed', 'cancelled'] }),
        createdAt: S('string', '创建时间'),
        completedAt: S('string', '完成时间')
      },
      required: ['id'],
      additionalProperties: false
    },
    run: (a) => {
      const { id, ...body } = a
      return call('PATCH', `/api/todos/${encodeURIComponent(id)}`, { body })
    }
  },
  {
    name: 'todo_complete',
    description: '把一条待办标记为已完成（自动填完成时间）。',
    inputSchema: { type: 'object', properties: { id: S('string', '事项 id') }, required: ['id'], additionalProperties: false },
    run: (a) => call('POST', `/api/todos/${encodeURIComponent(a.id)}/complete`)
  },
  {
    name: 'todo_cancel',
    description: '把一条待办标记为已取消。',
    inputSchema: { type: 'object', properties: { id: S('string', '事项 id') }, required: ['id'], additionalProperties: false },
    run: (a) => call('POST', `/api/todos/${encodeURIComponent(a.id)}/cancel`)
  },
  {
    name: 'todo_delete',
    description: '彻底删除一条待办（不可恢复）。必须显式传 confirm=true。',
    inputSchema: {
      type: 'object',
      properties: { id: S('string', '事项 id'), confirm: S('boolean', '必须为 true 才会执行删除') },
      required: ['id', 'confirm'],
      additionalProperties: false
    },
    run: (a) => {
      if (a.confirm !== true) throw new Error('删除需要 confirm=true')
      return call('DELETE', `/api/todos/${encodeURIComponent(a.id)}`, { query: { confirm: 'true' } })
    }
  },
  {
    name: 'project_list',
    description: '查询项目记录。可按关键词（客户/项目号/合同号/设计文件编号/项目名称/备注）或客户精确过滤。',
    inputSchema: {
      type: 'object',
      properties: { keyword: S('string', '搜索词'), customer: S('string', '客户名称（精确匹配）') },
      additionalProperties: false
    },
    run: (a) => call('GET', '/api/projects', { query: { q: a.keyword, customer: a.customer } })
  },
  {
    name: 'project_add',
    description: '新增一条项目记录。项目名与项目号至少填一个。',
    inputSchema: {
      type: 'object',
      properties: {
        customer: S('string', '客户'),
        date: S('string', '日期 YYYY-MM-DD'),
        projectNo: S('string', '项目号'),
        contractNo: S('string', '合同号'),
        designNo: S('string', '设计文件编号'),
        projectName: S('string', '项目名称'),
        remark: S('string', '备注')
      },
      additionalProperties: false
    },
    run: (a) => call('POST', '/api/projects', { body: a })
  },
  {
    name: 'project_link',
    description: '把某条待办关联到某个项目。',
    inputSchema: {
      type: 'object',
      properties: { todoId: S('string', '事项 id'), projectId: S('string', '项目 id') },
      required: ['todoId', 'projectId'],
      additionalProperties: false
    },
    run: (a) => call('POST', `/api/projects/${encodeURIComponent(a.projectId)}/link`, { body: { todoId: a.todoId } })
  },
  {
    name: 'schedule_list',
    description: '列出全部日程（按开始时间升序）。',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
    run: () => call('GET', '/api/schedules')
  },
  {
    name: 'schedule_add',
    description: '新增一条日程。时间格式 YYYY-MM-DDTHH:mm。',
    inputSchema: {
      type: 'object',
      properties: {
        title: S('string', '日程标题'),
        startTime: S('string', '开始时间 YYYY-MM-DDTHH:mm'),
        endTime: S('string', '结束时间，默认等于开始时间'),
        remindBeforeStart: S('number', '开始前几分钟提醒，默认 30'),
        remindBeforeEnd: S('number', '结束前几分钟提醒，默认 10')
      },
      required: ['title', 'startTime'],
      additionalProperties: false
    },
    run: (a) => call('POST', '/api/schedules', { body: a })
  },
  {
    name: 'dashboard_query',
    description: '数据看板聚合：项目数/客户数/事项数/完成率/关联率，以及按客户分布与按时间分桶的序列。range 可选 week / month / months / custom（custom 需 from+to）。',
    inputSchema: {
      type: 'object',
      properties: {
        range: S('string', 'week | month | months | custom，默认 month', { enum: ['week', 'month', 'months', 'custom'] }),
        from: S('string', '自定义开始日期 YYYY-MM-DD'),
        to: S('string', '自定义结束日期 YYYY-MM-DD'),
        months: S('number', 'range=months 时的月数，默认 12')
      },
      additionalProperties: false
    },
    run: (a) => call('GET', '/api/dashboard', { query: { range: a.range, from: a.from, to: a.to, months: a.months } })
  },
  {
    name: 'data_backup',
    description: '立刻为当前数据做一份快照（写入 userData/backups/），返回文件路径。',
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
    run: () => call('POST', '/api/backup')
  }
]

const TOOL_MAP = Object.fromEntries(TOOLS.map(t => [t.name, t]))

// ── JSON-RPC over stdio ───────────────────────────────────
function reply (id, result) {
  process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id, result }) + '\n')
}
function replyError (id, code, message) {
  process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id, error: { code, message } }) + '\n')
}

async function onMessage (msg) {
  const { id, method, params } = msg || {}
  if (method === 'initialize') {
    return reply(id, {
      protocolVersion: PROTOCOL,
      capabilities: { tools: {} },
      serverInfo: SERVER_INFO
    })
  }
  if (method === 'notifications/initialized' || method === 'initialized') return
  if (method === 'ping') return reply(id, {})
  if (method === 'tools/list') {
    return reply(id, {
      tools: TOOLS.map(({ name, description, inputSchema }) => ({ name, description, inputSchema }))
    })
  }
  if (method === 'tools/call') {
    const name = params && params.name
    const args = (params && params.arguments) || {}
    const tool = TOOL_MAP[name]
    if (!tool) return replyError(id, -32602, '未知工具：' + name)
    try {
      const result = await tool.run(args)
      return reply(id, { content: [{ type: 'text', text: JSON.stringify(result, null, 2) }] })
    } catch (e) {
      return reply(id, { content: [{ type: 'text', text: '调用失败：' + e.message }], isError: true })
    }
  }
  if (id !== undefined) replyError(id, -32601, '未知方法：' + method)
}

const rl = readline.createInterface({ input: process.stdin })
rl.on('line', (line) => {
  const t = line.trim()
  if (!t) return
  let msg
  try { msg = JSON.parse(t) } catch (e) { console.error('[mcp] 无法解析的输入行'); return }
  onMessage(msg).catch(err => console.error('[mcp] 处理失败:', err))
})
rl.on('close', () => process.exit(0))

console.error(`[mcp] todo-notes 已就绪 → ${BASE}（数据目录 ${DIR}）`)
