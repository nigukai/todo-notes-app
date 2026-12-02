import { useEffect, useMemo, useRef, useState } from 'react'
import * as XLSX from 'xlsx'

const TODO_STORAGE_KEY = 'todo_notes_app_todos'
const NOTE_STORAGE_KEY = 'todo_notes_app_notes'
const SCHEDULE_STORAGE_KEY = 'todo_notes_app_schedules'
const MOTION_STORAGE_KEY = 'todo_notes_app_motion'
const THEME_STORAGE_KEY = 'todo_notes_app_theme'
const CUSTOM_STORAGE_KEY = 'todo_notes_app_custom'
const SKINS_STORAGE_KEY = 'todo_notes_app_skins'
const BG_SVG_STORAGE_KEY = 'todo_notes_app_bgsvg'
const PROJECT_STORAGE_KEY = 'todo_notes_app_projects'
const BG_SVG_MAX = 400 * 1024 // 导入 SVG 上限 400 KB

// ══ L4 存储适配层 ══════════════════════════════════════════
// Electron：读写主进程的 data.json（唯一真源，preload 已同步注入全量）
// 浏览器(dev)：退回 localStorage，网页端流程完全不变
const NATIVE_STORE = (typeof window !== 'undefined' && window.electronAPI && window.electronAPI.store) || null
const LS_FIELD = {}
LS_FIELD[TODO_STORAGE_KEY] = 'todos'
LS_FIELD[PROJECT_STORAGE_KEY] = 'projects'
LS_FIELD[SCHEDULE_STORAGE_KEY] = 'schedules'
LS_FIELD[NOTE_STORAGE_KEY] = 'notes'
LS_FIELD[SKINS_STORAGE_KEY] = 'skins'
LS_FIELD[THEME_STORAGE_KEY] = 'theme'
LS_FIELD[MOTION_STORAGE_KEY] = 'motion'
LS_FIELD[CUSTOM_STORAGE_KEY] = 'custom'
LS_FIELD[BG_SVG_STORAGE_KEY] = 'bgsvg'

const storage = {
  /** 返回值形态与 localStorage.getItem 一致：数组/对象给 JSON 字符串，裸字符串原样返回 */
  get (key) {
    if (NATIVE_STORE && NATIVE_STORE.all) {
      const v = NATIVE_STORE.all[LS_FIELD[key]]
      if (v === undefined || v === null) return null
      if (typeof v === 'string') return v
      try { return JSON.stringify(v) } catch (e) { return null }
    }
    return window.localStorage.getItem(key)
  },
  set (key, value) {
    if (NATIVE_STORE && NATIVE_STORE.all) {
      let v = value
      if (typeof value === 'string') {
        const t = value.trim()
        if (t.startsWith('[') || t.startsWith('{')) {
          try { v = JSON.parse(value) } catch (e) { v = value }
        }
      }
      NATIVE_STORE.set(LS_FIELD[key], v)
      return
    }
    window.localStorage.setItem(key, value)
  },
  remove (key) {
    if (NATIVE_STORE && NATIVE_STORE.all) {
      NATIVE_STORE.set(LS_FIELD[key], null)
      return
    }
    window.localStorage.removeItem(key)
  }
}


// ── 项目记录：字段定义（导入 / 导出 / 表格列共用的唯一来源） ──
const PROJECT_FIELDS = [
  { key: 'customer', label: '客户', wch: 22 },
  { key: 'date', label: '日期', wch: 14 },
  { key: 'projectNo', label: '项目号', wch: 20 },
  { key: 'contractNo', label: '合同号', wch: 20 },
  { key: 'designNo', label: '设计文件编号', wch: 24 },
  { key: 'projectName', label: '项目名称', wch: 52 },
  { key: 'remark', label: '备注', wch: 30 }
]

// 表头关键词 → 字段（容忍空格、全半角、常见别名）
const PROJECT_HEADER_MAP = [
  { key: 'customer', pats: ['客户', '客户名称'] },
  { key: 'date', pats: ['日期', '邮件日期'] },
  { key: 'projectNo', pats: ['项目号', '项目编号'] },
  { key: 'contractNo', pats: ['合同号', '合同编号'] },
  { key: 'designNo', pats: ['设计文件编号', '设计编号', '文件编号'] },
  { key: 'projectName', pats: ['项目名称'] },
  { key: 'remark', pats: ['备注', '说明'] }
]

// Excel 日期序列号 → YYYY-MM-DD（统一按 UTC 取，避免时区造成差一天）
const excelDateToStr = v => {
  if (v === null || v === undefined || v === '') return ''
  if (v instanceof Date) {
    return `${v.getUTCFullYear()}-${pad(v.getUTCMonth() + 1)}-${pad(v.getUTCDate())}`
  }
  if (typeof v === 'number' && v > 20000 && v < 80000) {
    const d = new Date(Math.round((Math.floor(v) - 25569) * 86400 * 1000))
    return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`
  }
  const s = String(v).trim()
  const m = s.match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})/)
  if (m) return `${m[1]}-${pad(m[2])}-${pad(m[3])}`
  return s.slice(0, 10)
}

// 数字/文本统一成字符串
const cellStr = v => (v === null || v === undefined ? '' : String(v).trim())


// ── 自定义皮肤：默认配置 ────────────────────────────────────
const DEFAULT_CUSTOM = {
  ink: '#080a0b',
  paper: '#eef1f2',
  signal: '#18d1ff',
  state: '#c8eb21',
  line: '#080a0b',
  glow: '#18d1ff',
  bg: 'ark',
  fx: 'ark',
  shape: 'ark',
  fontBody: 'dengxian',
  fontTitle: 'condensed',
  bgCode: '',
  bgTile: 420,
  bgFit: 'tile',
  bgOpacity: 100,
  cloudSpeed: 1
}

// 导入图案的排列方式
const BG_FIT_OPTIONS = [
  { value: 'tile', name: '连续平铺（四周重复）' },
  { value: 'center', name: '单图居中（原尺寸）' },
  { value: 'cover', name: '铺满裁切（填满画面）' },
  { value: 'contain', name: '完整适应（不裁切）' }
]

// 背景 / 动效维度（两者共用同一份选项）
const DIM_OPTIONS = [
  { value: 'ark', name: '01 工业 · 几何点阵' },
  { value: 'endfield', name: '02 野外 · 等高线' },
  { value: 'exa', name: '03 档案 · 星盘' },
  { value: 'corporate', name: '04 工作室 · 涟漪' },
  { value: 'none', name: '无' }
]

// 背景额外多一个「自定义图案」选项（仅背景有，动效没有）
const BG_OPTIONS = [...DIM_OPTIONS, { value: 'custom', name: '自定义图案 · 导入 SVG' }]

// 动效额外多一个「流云辉光」选项（仅动效有，背景没有）
const FX_OPTIONS = [...DIM_OPTIONS, { value: 'cloud', name: '流云 · 局部辉光' }]

// 流云辉光：一组固定的柔光团（位置 / 尺寸 / 漂移路径都预设，避免每次渲染重算）
const CLOUD_BLOBS = [
  { cx: '18%', cy: '22%', cs: 540, cd: 16, cdx: '220px', cdy: '-140px', cop: 0.8, delay: '0s' },
  { cx: '74%', cy: '16%', cs: 470, cd: 19, cdx: '-200px', cdy: '160px', cop: 0.68, delay: '-6s' },
  { cx: '46%', cy: '60%', cs: 640, cd: 14, cdx: '260px', cdy: '110px', cop: 0.76, delay: '-11s' },
  { cx: '87%', cy: '70%', cs: 450, cd: 17, cdx: '-180px', cdy: '-130px', cop: 0.62, delay: '-3s' },
  { cx: '9%', cy: '80%', cs: 410, cd: 21, cdx: '200px', cdy: '-110px', cop: 0.58, delay: '-15s' },
  { cx: '60%', cy: '34%', cs: 370, cd: 15, cdx: '-160px', cdy: '150px', cop: 0.55, delay: '-9s' },
  { cx: '30%', cy: '90%', cs: 490, cd: 20, cdx: '240px', cdy: '-170px', cop: 0.64, delay: '-19s' }
]

// 把导入的 SVG 源码清洗成安全、可用的 data URL
const sanitizeSvg = raw => {
  let s = String(raw || '').trim()
  if (!s) return { ok: false, err: '内容为空' }
  if (!/<svg[\s>]/i.test(s)) return { ok: false, err: '不是 SVG —— 需要包含 <svg …> 标签' }
  s = s
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<foreignObject[\s\S]*?<\/foreignObject>/gi, '')
    .replace(/\son[a-z]+\s*=\s*"[^"]*"/gi, '')
    .replace(/\son[a-z]+\s*=\s*'[^']*'/gi, '')
    .replace(/\son[a-z]+\s*=\s*[^\s>]+/gi, '')
    .replace(/javascript:/gi, '')
  const bytes = new Blob([s]).size
  if (bytes > BG_SVG_MAX) {
    return { ok: false, err: `太大了：${Math.round(bytes / 1024)} KB，上限 ${BG_SVG_MAX / 1024} KB` }
  }
  return { ok: true, url: 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(s), size: bytes }
}

// 形态维度
const SHAPE_OPTIONS = [
  { value: 'ark', name: '01 工业 · 直角界框' },
  { value: 'endfield', name: '02 野外 · 切角准星' },
  { value: 'exa', name: '03 档案 · 双线衬线' },
  { value: 'corporate', name: '04 工作室 · 素面留白' }
]

// 字体：正文与标题各自独立选择（共用同一份字体清单）
const FONT_LIST = [
  { value: 'dengxian', name: '等线 / 雅黑', css: '"DengXian", "等线", "Microsoft YaHei", "微软雅黑", sans-serif' },
  { value: 'songti', name: '宋体 / 衬线', css: '"Songti SC", "SimSun", "Source Han Serif SC", "Microsoft YaHei", serif' },
  { value: 'heiti', name: '黑体 / 思源', css: '"Source Han Sans SC", "Noto Sans SC", "Microsoft YaHei", sans-serif' },
  { value: 'space', name: 'Space Grotesk', css: '"Space Grotesk", "Segoe UI", "Microsoft YaHei", sans-serif' },
  { value: 'mono', name: '等宽 / 终端', css: '"IBM Plex Mono", "Consolas", "Microsoft YaHei", monospace' },
  { value: 'condensed', name: 'Arial Narrow / 窄体', css: '"Arial Narrow", "Roboto Condensed", "Microsoft YaHei", sans-serif' }
]

const fontCss = value => (FONT_LIST.find(x => x.value === value) || FONT_LIST[0]).css

// 家族风格（4 套，统一 maximal 档位）
const ARK_THEMES = [
  { value: 'ark', name: '工业', latin: 'ARK', desc: '黑白 + 信号青 · 工业信息系统', swatch: ['#080a0b', '#f4f6f6', '#18d1ff'] },
  { value: 'endfield', name: '野外', latin: 'ENDFIELD', desc: '墨白 + 信号黄 · 技术野外系统', swatch: ['#191919', '#f2f2f0', '#fffa00'] },
  { value: 'exa', name: '档案', latin: 'EX ASTRIS', desc: '午夜 + 水青 · 衬线档案系统', swatch: ['#080914', '#f3f2ef', '#46f6e6'] },
  { value: 'corporate', name: '工作室', latin: 'CORPORATE', desc: '黑白 + 酸绿 · 克制工作室', swatch: ['#050505', '#f3f3f3', '#f3ff00'] },
  { value: 'custom', name: '自定义', latin: 'CUSTOM', desc: '自由搭配 · 配色 / 背景 / 动效 / 形态 / 字体', swatch: ['#080a0b', '#eef1f2', '#18d1ff'] }
]

// 动效偏好：auto=跟随系统「减少动效」/ on=强制开启（绕开系统）/ off=强制关闭
const MOTION_OPTS = [
  { value: 'auto', label: '自动', title: '跟随 Windows「减少动效」设置' },
  { value: 'on', label: '开', title: '强制开启全部动效（忽略系统设置）' },
  { value: 'off', label: '关', title: '强制关闭全部动效' }
]

// ── 时间工具 ────────────────────────────────────────────────
const pad = n => String(n).padStart(2, '0')

const nowStr = () => {
  const d = new Date()
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`
}

// 今天（YYYY-MM-DD）：项目日期默认值用
const todayStr = () => {
  const d = new Date()
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`
}

const toDateTimeLocal = s => (s ? s.replace(' ', 'T').slice(0, 16) : '')
const toDisplay = s => (s ? s.replace('T', ' ').slice(0, 16) : '')

const statusText = status => {
  if (status === 'pending') return '待完成'
  if (status === 'completed') return '已完成'
  if (status === 'cancelled') return '已取消'
  return '未知'
}

const statusClass = status => {
  if (status === 'pending') return 'status pending'
  if (status === 'completed') return 'status completed'
  if (status === 'cancelled') return 'status cancelled'
  return 'status'
}

const statusLabel = status => {
  if (status === 'all') return '全部'
  if (status === 'pending') return '待完成'
  if (status === 'completed') return '已完成'
  if (status === 'cancelled') return '已取消'
  return '未知'
}

const WEEKDAYS = ['一', '二', '三', '四', '五', '六', '日']

// Ark UI · maximal：每个栏位独立编排（索引 / 微标签 / 标题）
const ARK_MODES = {
  todo: { idx: '01', kicker: 'TO-DO LIST', title: '待办管理' },
  all: { idx: '02', kicker: 'ALL ITEMS', title: '所有事项查看' },
  calendar: { idx: '03', kicker: 'CALENDAR', title: '日历视图' },
  notes: { idx: '04', kicker: 'NOTES', title: '便签' },
  projects: { idx: '05', kicker: 'PROJECTS', title: '项目记录' },
  dashboard: { idx: '06', kicker: 'DASHBOARD', title: '数据看板' },
  theme: { idx: '07', kicker: 'THEMES', title: '风格切换' }
}

// 项目表单：项目号与项目名称相邻；日期放最后（只改显示顺序，不改数据结构）
const PROJ_FORM_ORDER = ['projectNo', 'projectName', 'customer', 'contractNo', 'designNo', 'date']
const PROJ_PLACEHOLDER = { projectNo: '如 PJ-2026-003', projectName: '项目全称', customer: '客户名称', contractNo: '合同编号', designNo: '设计文件编号', date: '' }

// 左侧导航栏目（顺序 = 索引 01–07）
const NAV_TABS = [
  ['todo', '待办管理'],
  ['all', '所有事项查看'],
  ['calendar', '日历视图'],
  ['notes', '便签'],
  ['projects', '项目记录'],
  ['dashboard', '数据看板'],
  ['theme', '风格切换']
]

// 取消动画的粒子碎片（相对位置 + 飞出偏移 + 延迟）
const LEAVE_SHARDS = [
  { x: '28%', y: '40%', dx: '-46px', dy: '-36px', d: '0.00s' },
  { x: '52%', y: '28%', dx: '52px', dy: '-46px', d: '0.05s' },
  { x: '72%', y: '52%', dx: '64px', dy: '24px', d: '0.10s' },
  { x: '38%', y: '64%', dx: '-56px', dy: '40px', d: '0.15s' },
  { x: '60%', y: '46%', dx: '34px', dy: '-28px', d: '0.08s' },
  { x: '78%', y: '34%', dx: '48px', dy: '18px', d: '0.12s' },
  { x: '33%', y: '52%', dx: '-34px', dy: '-20px', d: '0.18s' },
  { x: '50%', y: '72%', dx: '-22px', dy: '44px', d: '0.22s' },
  { x: '66%', y: '62%', dx: '40px', dy: '36px', d: '0.14s' },
  { x: '44%', y: '36%', dx: '-18px', dy: '-40px', d: '0.20s' }
]

// ── 颜色工具：HEX / HSL 互转（自定义皮肤取色器用） ──────────
const normHex = v => {
  const s = String(v).trim()
  if (/^#[0-9a-fA-F]{6}$/.test(s)) return s.toLowerCase()
  if (/^[0-9a-fA-F]{6}$/.test(s)) return '#' + s.toLowerCase()
  if (/^#[0-9a-fA-F]{3}$/.test(s)) return '#' + s[1] + s[1] + s[2] + s[2] + s[3] + s[3]
  return null
}

const hexToRgb = hex => {
  const h = normHex(hex) || '#000000'
  return { r: parseInt(h.slice(1, 3), 16), g: parseInt(h.slice(3, 5), 16), b: parseInt(h.slice(5, 7), 16) }
}

const rgbToHsl = ({ r, g, b }) => {
  const R = r / 255, G = g / 255, B = b / 255
  const max = Math.max(R, G, B), min = Math.min(R, G, B)
  const l = (max + min) / 2
  let h = 0, s = 0
  if (max !== min) {
    const d = max - min
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
    if (max === R) h = (G - B) / d + (G < B ? 6 : 0)
    else if (max === G) h = (B - R) / d + 2
    else h = (R - G) / d + 4
    h /= 6
  }
  return { h: h * 360, s: s * 100, l: l * 100 }
}

const hslToHex = (h, s, l) => {
  const H = (((h % 360) + 360) % 360) / 360
  const S = Math.min(100, Math.max(0, s)) / 100
  const L = Math.min(100, Math.max(0, l)) / 100
  let r, g, b
  if (S === 0) {
    r = g = b = L
  } else {
    const q = L < 0.5 ? L * (1 + S) : L + S - L * S
    const p = 2 * L - q
    const hue2rgb = t => {
      let tt = t
      if (tt < 0) tt += 1
      if (tt > 1) tt -= 1
      if (tt < 1 / 6) return p + (q - p) * 6 * tt
      if (tt < 1 / 2) return q
      if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6
      return p
    }
    r = hue2rgb(H + 1 / 3)
    g = hue2rgb(H)
    b = hue2rgb(H - 1 / 3)
  }
  const to = x => Math.round(x * 255).toString(16).padStart(2, '0')
  return '#' + to(r) + to(g) + to(b)
}

// ── 线性 SVG 图标（继承文字颜色，随家族/自定义皮肤变色） ──
const ICON_PATHS = {
  search: 'M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14z M21 21l-5-5',
  import: 'M12 3v12 M7 10l5 5 5-5 M4 20h16',
  export: 'M12 15V3 M7 8l5-5 5 5 M4 20h16',
  trash: 'M4 7h16 M9 7V4h6v3 M6 7l1 13h10l1-13 M10 11v6 M14 11v6',
  check: 'M5 12.5l4.5 4.5L19 7',
  x: 'M6 6l12 12 M18 6L6 18',
  prev: 'M15 5l-7 7 7 7',
  next: 'M9 5l7 7-7 7'
}

function Icon({ name }) {
  return (
    <svg className="ic" viewBox="0 0 24 24" aria-hidden="true" focusable="false">
      <path d={ICON_PATHS[name]} />
    </svg>
  )
}

// ── 颜色行：原生取色器 + HEX 输入 + HSL 三段滑杆 ───────────
function ColorRow({ label, value, onChange }) {
  const [text, setText] = useState(value)
  const [open, setOpen] = useState(false)
  useEffect(() => {
    setText(value)
  }, [value])
  const hsl = rgbToHsl(hexToRgb(value))
  const setCh = (k, v) => {
    const next = { h: hsl.h, s: hsl.s, l: hsl.l }
    next[k] = v
    onChange(hslToHex(next.h, next.s, next.l))
  }
  return (
    <div className="color-row">
      <span className="color-row-label">{label}</span>
      <input
        type="color"
        className="color-native"
        value={value}
        onChange={e => onChange(e.target.value)}
        aria-label={label}
      />
      <input
        className="color-hex"
        value={text}
        spellCheck={false}
        aria-label={label + ' 色值'}
        onChange={e => {
          setText(e.target.value)
          const n = normHex(e.target.value)
          if (n) onChange(n)
        }}
        onBlur={() => setText(value)}
      />
      <button
        type="button"
        className="color-hsl-btn"
        aria-expanded={open}
        onClick={() => setOpen(o => !o)}
      >
        {open ? '收起 HSL' : 'HSL'}
      </button>
      {open && (
        <div className="color-hsl">
          {[['H', 'h', 360], ['S', 's', 100], ['L', 'l', 100]].map(([n, k, max]) => (
            <label key={k} className="hsl-row">
              <span className="hsl-name">{n}</span>
              <input
                type="range"
                min="0"
                max={max}
                step="1"
                value={Math.round(hsl[k])}
                onChange={e => setCh(k, Number(e.target.value))}
              />
              <b className="hsl-val">{Math.round(hsl[k])}</b>
            </label>
          ))}
        </div>
      )}
    </div>
  )
}

// ── 项目下拉（待办关联用；项目多时按项目号排序） ──────────
function ProjectSelect({ value, onChange, projects, placeholder = '不关联项目' }) {
  return (
    <select className="proj-select" value={value || ''} onChange={e => onChange(e.target.value)}>
      <option value="">{placeholder}</option>
      {projects.map(p => (
        <option key={p.id} value={p.id}>
          {(p.projectNo ? p.projectNo + ' · ' : '') + (p.projectName || '（未命名项目）')}
        </option>
      ))}
    </select>
  )
}

// ══ 数据看板 · 图表组件（纯 SVG / CSS，无第三方图表库） ══════

// 面积图：平滑折线 + 渐变填充 + 极简网格
function AreaChart({ data, height = 240, color = 'var(--ark-signal-ink)', id = 'area' }) {
  const W = 760, H = height, L = 44, R = 18, T = 16, B = 30
  const n = Math.max(1, data.length)
  const max = Math.max(1, ...data.map(d => d.value)) * 1.28
  const step = n > 1 ? (W - L - R) / (n - 1) : 0
  const pts = data.map((d, i) => [L + i * step, H - B - (d.value / max) * (H - T - B)])

  // 用二次贝塞尔做柔和曲线（中点平滑，不会过冲）
  let line = ''
  pts.forEach((p, i) => {
    if (i === 0) line += `M${p[0].toFixed(1)},${p[1].toFixed(1)}`
    else {
      const prev = pts[i - 1]
      const cx = (prev[0] + p[0]) / 2
      line += ` Q${cx.toFixed(1)},${prev[1].toFixed(1)} ${p[0].toFixed(1)},${p[1].toFixed(1)}`
    }
  })
  const area = `${line} L${(L + (n - 1) * step).toFixed(1)},${H - B} L${L},${H - B} Z`
  const ticks = [0, 1 / 3, 2 / 3, 1].map(t => ({ v: Math.round(max * t), y: H - B - t * (H - T - B) }))
  const every = Math.max(1, Math.ceil(n / 8))

  return (
    <svg className="chart-svg" viewBox={`0 0 ${W} ${H}`} role="img" aria-label="面积图">
      <defs>
        <linearGradient id={`fill-${id}`} x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stopColor={color} stopOpacity="0.40" />
          <stop offset="100%" stopColor={color} stopOpacity="0.03" />
        </linearGradient>
      </defs>
      {ticks.map((t, i) => (
        <g key={i}>
          <line x1={L} y1={t.y} x2={W - R} y2={t.y} className="chart-grid-line" />
          <text x={L - 10} y={t.y + 3} className="chart-axis-text" textAnchor="end">{t.v}</text>
        </g>
      ))}
      <path d={area} fill={`url(#fill-${id})`} />
      <path d={line} className="chart-line" stroke={color} />
      {pts.map((p, i) => (data[i].value > 0 ? <circle key={i} cx={p[0]} cy={p[1]} r="2.4" className="chart-dot" fill={color} /> : null))}
      {data.map((d, i) => ((i % every === 0 || i === n - 1) ? (
        <text key={'x' + i} x={pts[i][0]} y={H - 9} className="chart-axis-text" textAnchor="middle">{d.label}</text>
      ) : null))}
    </svg>
  )
}

// 成组柱状图：多序列并排
function GroupedBarChart({ labels, series, height = 240 }) {
  const W = 760, H = height, L = 40, R = 16, T = 16, B = 30
  const n = Math.max(1, labels.length)
  const max = Math.max(1, ...series.flatMap(s => s.values)) * 1.28
  const band = (W - L - R) / n
  const bw = Math.max(2, (band * 0.6) / Math.max(1, series.length))
  const every = Math.max(1, Math.ceil(n / 8))
  const ticks = [0, 1 / 3, 2 / 3, 1].map(t => ({ v: Math.round(max * t), y: H - B - t * (H - T - B) }))

  return (
    <svg className="chart-svg" viewBox={`0 0 ${W} ${H}`} role="img" aria-label="柱状图">
      {ticks.map((t, i) => (
        <g key={i}>
          <line x1={L} y1={t.y} x2={W - R} y2={t.y} className="chart-grid-line" />
          <text x={L - 10} y={t.y + 3} className="chart-axis-text" textAnchor="end">{t.v}</text>
        </g>
      ))}
      {labels.map((lb, i) => {
        const bx = L + i * band + (band - bw * series.length) / 2
        return (
          <g key={lb + i}>
            {series.map((s, si) => {
              const v = s.values[i] || 0
              const h = (v / max) * (H - T - B)
              return v > 0 ? (
                <rect
                  key={si}
                  x={bx + si * bw}
                  y={H - B - h}
                  width={bw - 1.5}
                  height={h}
                  className={'chart-bar ' + (s.cls || '')}
                  fill={s.color}
                />
              ) : null
            })}
            {(i % every === 0 || i === n - 1) && (
              <text x={bx + (bw * series.length) / 2} y={H - 9} className="chart-axis-text" textAnchor="middle">{lb}</text>
            )}
          </g>
        )
      })}
    </svg>
  )
}

// 横向条形（HTML/CSS）：客户分布
function HBarChart({ data }) {
  const max = Math.max(1, ...data.map(d => d.value))
  return (
    <ul className="hbar-list">
      {data.map(d => (
        <li key={d.label}>
          <span className="hbar-label" title={d.label}>{d.label}</span>
          <span className="hbar-track">
            <i style={{ width: Math.max(2, (d.value / max) * 100) + '%' }} />
          </span>
          <b className="hbar-val">{d.value}</b>
        </li>
      ))}
    </ul>
  )
}

// 分段占比条
function SegmentBar({ parts }) {
  const total = parts.reduce((s, p) => s + p.value, 0) || 1
  return (
    <div className="seg-wrap">
      <div className="seg-bar">
        {parts.map(p => (
          <span
            key={p.label}
            className={'seg-part ' + (p.cls || '')}
            style={{ width: (p.value / total) * 100 + '%' }}
            title={`${p.label} ${p.value}（${Math.round((p.value / total) * 100)}%）`}
          />
        ))}
      </div>
      <ul className="seg-legend">
        {parts.map(p => (
          <li key={p.label}>
            <i className={'seg-dot ' + (p.cls || '')} />
            <span>{p.label}</span>
            <b>{p.value}</b>
            <em>{Math.round((p.value / total) * 100)}%</em>
          </li>
        ))}
      </ul>
    </div>
  )
}

function App() {
  const [activeTab, setActiveTab] = useState('todo')

  const [todos, setTodos] = useState(() => {
    const saved = storage.get(TODO_STORAGE_KEY)
    return saved ? JSON.parse(saved) : []
  })

  const [notes, setNotes] = useState(() => {
    const saved = storage.get(NOTE_STORAGE_KEY)
    return saved ? JSON.parse(saved) : []
  })

  // ── 项目记录 ──────────────────────────────────────────────
  const [projects, setProjects] = useState(() => {
    try {
      const saved = storage.get(PROJECT_STORAGE_KEY)
      return saved ? JSON.parse(saved) : []
    } catch (e) {
      return []
    }
  })
  const [projectQuery, setProjectQuery] = useState('')
  const [projectCustomer, setProjectCustomer] = useState('all')
  const [projectEditingId, setProjectEditingId] = useState('')
  const [projForm, setProjForm] = useState({ customer: '', date: todayStr(), projectNo: '', contractNo: '', designNo: '', projectName: '', remark: '' })
  const [projDateTouched, setProjDateTouched] = useState(false)
  const projectFileRef = useRef(null)
  // 看板：时间范围（preset：week / month / months / custom）
  const [dashRange, setDashRange] = useState('months')
  const [dashMonths, setDashMonths] = useState(12)
  const [dashCustomStart, setDashCustomStart] = useState('')
  const [dashCustomEnd, setDashCustomEnd] = useState('')

  const [searchQuery, setSearchQuery] = useState('')
  const [density, setDensity] = useState('compact')
  const [selectedIds, setSelectedIds] = useState([])

  const [allStatusFilter, setAllStatusFilter] = useState('all')
  const [allSortKey, setAllSortKey] = useState('created')
  const [allSortDir, setAllSortDir] = useState('asc')
  const [editingInlineId, setEditingInlineId] = useState('')
  const [inlineTitle, setInlineTitle] = useState('')
  const [inlineRemark, setInlineRemark] = useState('')
  const [inlineProjectId, setInlineProjectId] = useState('')
  const [linkRowId, setLinkRowId] = useState('')   // 行内「关联项目」下拉展开的行
  const [moreRowId, setMoreRowId] = useState('')   // 行内「更多」菜单展开的行
  const [inlineCreatedAt, setInlineCreatedAt] = useState('')
  const [inlineCompletedAt, setInlineCompletedAt] = useState('')

  const [newTodoTitle, setNewTodoTitle] = useState('')
  const [newTodoRemark, setNewTodoRemark] = useState('')
  const [newTodoProjectId, setNewTodoProjectId] = useState('')
  const [newTodoCreatedAt, setNewTodoCreatedAt] = useState(() => nowStr())
  const [newTodoCreatedAtTouched, setNewTodoCreatedAtTouched] = useState(false)

  const [editTodoId, setEditTodoId] = useState('')
  const [editTodoTitle, setEditTodoTitle] = useState('')
  const [editTodoRemark, setEditTodoRemark] = useState('')
  const [editTodoProjectId, setEditTodoProjectId] = useState('')
  const [editTodoCreatedAt, setEditTodoCreatedAt] = useState('')
  const [editTodoCompletedAt, setEditTodoCompletedAt] = useState('')

  const [completeTodoId, setCompleteTodoId] = useState('')
  const [completeTodoTime, setCompleteTodoTime] = useState(() => nowStr())
  const [completeTodoTimeTouched, setCompleteTodoTimeTouched] = useState(false)

  // 完成/取消 动画状态：正在退出的条目 + 阶段 + 实测高度
  const [leaving, setLeaving] = useState(null)
  const [leavingPhase, setLeavingPhase] = useState('progress')
  const [leavingH, setLeavingH] = useState(60)

  // 日程
  const [schedules, setSchedules] = useState(() => {
    const saved = storage.get(SCHEDULE_STORAGE_KEY)
    return saved ? JSON.parse(saved) : []
  })
  const [scheduleTitle, setScheduleTitle] = useState('')
  const [scheduleStart, setScheduleStart] = useState(() => nowStr())
  const [scheduleEnd, setScheduleEnd] = useState(() => nowStr())
  const [scheduleStartTouched, setScheduleStartTouched] = useState(false)
  const [scheduleEndTouched, setScheduleEndTouched] = useState(false)
  const [scheduleRemindStart, setScheduleRemindStart] = useState(30)
  const [scheduleRemindEnd, setScheduleRemindEnd] = useState(10)
  const [reminderToast, setReminderToast] = useState(null)
  const alertedSchedulesRef = useRef(new Set())
  const efCursorRef = useRef(null)
  const cfRainRef = useRef(null)
  const svgFileRef = useRef(null)

  // 04 雨水涟漪：每滴随机落点 / 扩散节奏 / 大小（只在挂载时生成一次）
  const cfDrops = useMemo(() => Array.from({ length: 30 }, () => ({
    x: Math.random() * 100,
    y: Math.random() * 100,
    dur: 2.8 + Math.random() * 2.0,
    delay: -Math.random() * 4.8,
    size: 200 + Math.random() * 220
  })), [])

  // 动效偏好（应用内独立开关，不受 Windows「减少动效」影响）
  const [motion, setMotion] = useState(() => {
    try {
      return storage.get(MOTION_STORAGE_KEY) || 'auto'
    } catch (e) {
      return 'auto'
    }
  })

  // 家族风格（全部 maximal 档位）
  const [theme, setTheme] = useState(() => {
    try {
      return storage.get(THEME_STORAGE_KEY) || 'ark'
    } catch (e) {
      return 'ark'
    }
  })

  // 自定义皮肤：当前配置（配色 / 背景 / 动效 / 形态 / 字体）
  const [custom, setCustom] = useState(() => {
    try {
      const raw = storage.get(CUSTOM_STORAGE_KEY)
      const svg = storage.get(BG_SVG_STORAGE_KEY) || ''
      if (raw) {
        const parsed = JSON.parse(raw) || {}
        const merged = { ...DEFAULT_CUSTOM, ...parsed, bgCode: svg || parsed.bgCode || '' }
        // 兼容旧版：单一 font 字段拆成 正文 / 标题
        if (parsed.font && !parsed.fontBody) {
          merged.fontBody = parsed.font
          merged.fontTitle = parsed.font
        }
        return merged
      }
      if (svg) return { ...DEFAULT_CUSTOM, bgCode: svg }
    } catch (e) {}
    return DEFAULT_CUSTOM
  })

  // 导入的 SVG → data URL（只在源码变化时重算，避免每次渲染都清洗大字符串）
  const bgMaskUrl = useMemo(() => {
    if (!custom.bgCode) return ''
    const r = sanitizeSvg(custom.bgCode)
    return r.ok ? r.url : ''
  }, [custom.bgCode])

  // SVG 源码单独持久化（可能几百 KB，不跟配色一起写）
  useEffect(() => {
    try {
      if (custom.bgCode) storage.set(BG_SVG_STORAGE_KEY, custom.bgCode)
      else storage.remove(BG_SVG_STORAGE_KEY)
    } catch (e) {
      showAlert('背景图案太大，浏览器存不下了 —— 请换一个更小的 SVG')
    }
  }, [custom.bgCode])

  // 已保存的皮肤（可多套、可命名）
  const [skins, setSkins] = useState(() => {
    try {
      const raw = storage.get(SKINS_STORAGE_KEY)
      if (raw) {
        const arr = JSON.parse(raw)
        if (Array.isArray(arr)) return arr
      }
    } catch (e) {}
    return []
  })
  const [skinName, setSkinName] = useState('')

  // 当前生效的「动效」维度（预设跟随家族，自定义取配置）
  const effFx = theme === 'custom' ? custom.fx : theme
  // 当前时钟（每 30s 刷新，驱动日程事项自动完成）
  const [nowTick, setNowTick] = useState(() => Date.now())

  // 自绘对话框（替代原生 alert/confirm，避免 Electron 关闭弹窗后窗口焦点丢失）
  const [dialog, setDialog] = useState(null) // { type:'alert'|'confirm', message, onConfirm }

  const [noteContent, setNoteContent] = useState('')
  const [editingNoteId, setEditingNoteId] = useState(null)

  const [calYear, setCalYear] = useState(() => new Date().getFullYear())
  const [calMonth, setCalMonth] = useState(() => new Date().getMonth())
  const [selectedCalDate, setSelectedCalDate] = useState('')
  const [flashCalDate, setFlashCalDate] = useState('')

  const fileInputRef = useRef(null)
  const leavingRef = useRef(null)

  useEffect(() => {
    storage.set(TODO_STORAGE_KEY, JSON.stringify(todos))
  }, [todos])

  useEffect(() => {
    storage.set(NOTE_STORAGE_KEY, JSON.stringify(notes))
  }, [notes])

  useEffect(() => {
    try {
      storage.set(PROJECT_STORAGE_KEY, JSON.stringify(projects))
    } catch (e) {}
  }, [projects])

  useEffect(() => {
    storage.set(SCHEDULE_STORAGE_KEY, JSON.stringify(schedules))
  }, [schedules])

  // 日期闪屏：短暂高亮后自动清除
  useEffect(() => {
    if (!flashCalDate) return
    const t = setTimeout(() => setFlashCalDate(''), 900)
    return () => clearTimeout(t)
  }, [flashCalDate])

  // 新增/完成栏 + 日历日程栏的默认时间实时跟随当前时钟（用户未手动改时才刷新）
  // L4：页面卸载前把防抖窗口里的改动强制落盘
  useEffect(() => {
    if (!NATIVE_STORE || typeof NATIVE_STORE.flush !== 'function') return undefined
    const onLeave = () => { try { NATIVE_STORE.flush() } catch (e) {} }
    window.addEventListener('beforeunload', onLeave)
    return () => window.removeEventListener('beforeunload', onLeave)
  }, [])

  // L1：外部（HTTP API / MCP）改了数据后，主进程推送最新数据，这里同步到界面
  useEffect(() => {
    if (!NATIVE_STORE || typeof NATIVE_STORE.onChanged !== 'function') return undefined
    const off = NATIVE_STORE.onChanged(payload => {
      const d = payload && payload.data
      if (!d) return
      if (Array.isArray(d.todos)) setTodos(d.todos)
      if (Array.isArray(d.projects)) setProjects(d.projects)
      if (Array.isArray(d.schedules)) setSchedules(d.schedules)
      if (Array.isArray(d.notes)) setNotes(d.notes)
      if (Array.isArray(d.skins)) setSkins(d.skins)
      if (typeof d.theme === 'string' && d.theme) setTheme(d.theme)
      if (typeof d.motion === 'string' && d.motion) setMotion(d.motion)
      if (d.custom && typeof d.custom === 'object') {
        setCustom({ ...DEFAULT_CUSTOM, ...d.custom, bgCode: d.bgsvg || d.custom.bgCode || '' })
      } else if (typeof d.bgsvg === 'string') {
        setCustom(prev => ({ ...prev, bgCode: d.bgsvg }))
      }
    })
    return off
  }, [])

  useEffect(() => {
    const id = setInterval(() => {
      if (!newTodoCreatedAtTouched) setNewTodoCreatedAt(nowStr())
      if (!completeTodoTimeTouched) setCompleteTodoTime(nowStr())
      if (!scheduleStartTouched) setScheduleStart(nowStr())
      if (!scheduleEndTouched) setScheduleEnd(nowStr())
      // 项目记录的「日期」同样跟随今天（编辑中 / 手动改过则不覆盖）
      if (!projectEditingId && !projDateTouched) {
        const t = todayStr()
        setProjForm(s => (s.date === t ? s : { ...s, date: t }))
      }
    }, 15000)
    return () => clearInterval(id)
  }, [newTodoCreatedAtTouched, completeTodoTimeTouched, scheduleStartTouched, scheduleEndTouched, projectEditingId, projDateTouched])

  // 动效偏好：同步到 <html data-motion> 并持久化（换电脑也能记住）
  useEffect(() => {
    try {
      storage.set(MOTION_STORAGE_KEY, motion)
    } catch (e) {}
    document.documentElement.setAttribute('data-motion', motion)
  }, [motion])

  // 家族风格：同步到 <html> 并持久化（换电脑也能记住）
  // 预设家族 → 背景/动效/形态三维全部对齐到该家族；自定义 → 各维度独立取值
  useEffect(() => {
    try {
      storage.set(THEME_STORAGE_KEY, theme)
      // bgCode（可能几百 KB）单独存，这里不跟着一起写
      const { bgCode, ...rest } = custom
      storage.set(CUSTOM_STORAGE_KEY, JSON.stringify(rest))
    } catch (e) {}
    const root = document.documentElement
    const isCustom = theme === 'custom'
    root.setAttribute('data-ark-theme', isCustom ? 'ark' : theme)
    root.setAttribute('data-ark-bg', isCustom ? custom.bg : theme)
    root.setAttribute('data-ark-fx', isCustom ? custom.fx : theme)
    root.setAttribute('data-ark-shape', isCustom ? custom.shape : theme)

    const KEYS = [
      '--ink', '--ink-2', '--ink-3', '--ink-4', '--line', '--line-2', '--line-3',
      '--bg', '--ark-ink', '--ark-paper', '--ark-signal', '--ark-signal-ink',
      '--ark-state', '--ark-state-ink', '--shell', '--shell-fg', '--surface', '--surface-2', '--surface-3', '--surface-glass', '--mask', '--primary-bg', '--primary-fg', '--app-font', '--ark-display', '--bg-line', '--bg-mask', '--bg-tile', '--bg-opacity', '--glow'
    ]
    if (isCustom) {
      const { ink, paper, signal, state, line, glow } = custom
      const mix = (a, b, pct) => `color-mix(in srgb, ${a} ${pct}%, ${b})`
      const vars = {
        '--ink': ink,
        '--ink-2': mix(ink, paper, 76),
        '--ink-3': mix(ink, paper, 55),
        '--ink-4': mix(ink, paper, 34),
        '--line': `color-mix(in srgb, ${ink} 16%, transparent)`,
        '--line-2': `color-mix(in srgb, ${ink} 22%, transparent)`,
        '--line-3': `color-mix(in srgb, ${ink} 42%, transparent)`,
        '--bg': paper,
        '--bg-line': line || ink,
        '--ark-ink': ink,
        '--ark-paper': paper,
        '--ark-signal': signal,
        '--ark-signal-ink': signal,
        '--ark-state': state,
        '--ark-state-ink': `color-mix(in srgb, ${state} 55%, #000)`,
        '--app-font': fontCss(custom.fontBody),
        '--ark-display': fontCss(custom.fontTitle),
        '--bg-tile': `${custom.bgTile || 420}px`,
        '--bg-opacity': String((custom.bgOpacity ?? 100) / 100),
        '--glow': glow || signal
      }
      // 深色纸面：卡片/输入框用「纸色向墨色提亮」的表面色，而不是默认的白色
      const dark = rgbToHsl(hexToRgb(paper)).l < 45
      root.setAttribute('data-dark', dark ? '1' : '0')
      // 竖栏 / 舞台头是「深色壳」：取墨色与纸色里更暗的一个做底，另一个做字
      const lum = c => rgbToHsl(hexToRgb(c)).l
      const inkDarker = lum(ink) <= lum(paper)
      vars['--shell'] = inkDarker ? ink : paper
      vars['--shell-fg'] = inkDarker ? paper : ink
      if (dark) {
        vars['--surface'] = mix(ink, paper, 9)
        vars['--surface-2'] = mix(ink, paper, 5)
        vars['--surface-3'] = mix(ink, paper, 14)
        vars['--surface-glass'] = `color-mix(in srgb, ${mix(ink, paper, 9)} 80%, transparent)`
        vars['--mask'] = 'rgba(0, 0, 0, 0.6)'
      }
      Object.keys(vars).forEach(k => root.style.setProperty(k, vars[k]))
      if (bgMaskUrl) root.style.setProperty('--bg-mask', `url("${bgMaskUrl}")`)
      else root.style.removeProperty('--bg-mask')
    } else {
      KEYS.forEach(k => root.style.removeProperty(k))
      root.removeAttribute('data-dark')
    }
  }, [theme, custom, bgMaskUrl])

  // 运行在 Electron 里（有 preload 注入的 electronAPI）才启用「融入标题栏」布局；网页预览不受影响
  useEffect(() => {
    if (window.electronAPI) document.documentElement.classList.add('is-electron')
    return () => document.documentElement.classList.remove('is-electron')
  }, [])

  // 标题栏原生按钮配色跟随当前家族 / 自定义皮肤（取 CSS 里真正生效的 --shell 与 --shell-fg）
  useEffect(() => {
    if (!(window.electronAPI && window.electronAPI.setTitleBar)) return
    const toHex = css => {
      // 把任意 CSS 颜色（含 color-mix / rgb / 命名色）解析成 #rrggbb，交给主进程
      const c = document.createElement('canvas'); c.width = c.height = 1
      const g = c.getContext('2d', { willReadFrequently: true })
      g.clearRect(0, 0, 1, 1); g.fillStyle = '#000000'; g.fillStyle = css
      g.fillRect(0, 0, 1, 1)
      const [r, gg, b] = g.getImageData(0, 0, 1, 1).data
      return '#' + [r, gg, b].map(n => n.toString(16).padStart(2, '0')).join('')
    }
    const apply = () => {
      // 取竖栏「真正显示出来的」底色与前景色（不同家族的竖栏有深有浅，不能直接用 --shell）
      const rail = document.querySelector('.rail')
      const solid = c => c && !/^rgba?\(0,\s*0,\s*0,\s*0\)$/.test(c) && c !== 'transparent'
      let bg = rail ? getComputedStyle(rail).backgroundColor : ''
      if (!solid(bg)) bg = getComputedStyle(document.body).backgroundColor
      const fg = rail ? getComputedStyle(rail).color : getComputedStyle(document.body).color
      const color = toHex(bg), symbolColor = toHex(fg)
      // 同步给 CSS：顶条与按钮必须是同一个颜色
      document.documentElement.style.setProperty('--titlebar-bg', color)
      document.documentElement.style.setProperty('--titlebar-fg', symbolColor)
      window.electronAPI.setTitleBar({ color, symbolColor })
    }
    const t = setTimeout(apply, 60)   // 等 theme 写入 :root 之后再读
    return () => clearTimeout(t)
  }, [theme, custom])

  // 02 野外 ENDFIELD：网格光标跟随（canvas 版）
  // 旧版是整屏 CSS mask（SVG × 径向渐变）→ 每次鼠标移动整屏重新合成，实测掉到 25–35 帧。
  // 新版：等高线只栅格化一次到离屏位图；每帧只在鼠标周围 ~400px 的方块里画（光斑径向渐变 × 等高线），
  // 画布本身保持整屏大小但只清/绘一小块，合成层不再随鼠标重算。惯性拖尾 + 淡入淡出行为与旧版一致。
  useEffect(() => {
    if (effFx !== 'endfield') return
    const cvs = efCursorRef.current
    if (!cvs) return
    const ctx = cvs.getContext('2d')
    if (!ctx) return

    const R = 200                 // 光斑外半径（与旧版 transparent 200px 一致）
    const BOX = R * 2 + 8         // 每帧重绘的方块边长
    let dpr = Math.min(Math.max(window.devicePixelRatio || 1, 1), 2)
    let W = 0, H = 0
    let tx = -9999, ty = -9999, cx = -9999, cy = -9999
    let lastX = -9999, lastY = -9999
    let alpha = 0, targetAlpha = 0     // 整体淡入淡出（旧版 opacity 0.42s）
    let raf = 0, running = false, disposed = false
    let tile = null                     // 离屏：等高线（已按 --bg-line 上色）
    let tileKey = ''

    const lineColor = () => {
      const v = getComputedStyle(document.documentElement).getPropertyValue('--bg-line').trim()
      return v || getComputedStyle(document.documentElement).getPropertyValue('--ark-ink').trim() || '#191919'
    }

    // 等高线 SVG → 离屏位图（铺满窗口，等价于旧版 mask-size: 100% 100%），再用 source-in 上色
    let svgImg = null
    const svgReady = new Promise(res => {
      const img = new Image()
      img.onload = () => { svgImg = img; res() }
      img.onerror = () => res()
      img.src = new URL('./assets/contour-hi.svg', import.meta.url).href
    })

    const buildTile = () => {
      if (!svgImg || !W || !H) return
      const key = [W, H, dpr, lineColor()].join('|')
      if (key === tileKey && tile) return
      tileKey = key
      const t = document.createElement('canvas')
      t.width = cvs.width
      t.height = cvs.height
      const g = t.getContext('2d')
      // 背景层是 CSS mask（mask-size:100% 100%），SVG 自带 preserveAspectRatio="xMidYMid slice"：
      // 等比放大、居中、裁掉多余部分。canvas.drawImage 直接给宽高会拉伸，窗口比例一变两层就错开，这里手动按 slice 画。
      const IW = 1200, IH = 760                          // contour.svg 的 viewBox
      const k = Math.max(t.width / IW, t.height / IH)
      const dw = IW * k, dh = IH * k
      g.drawImage(svgImg, (t.width - dw) / 2, (t.height - dh) / 2, dw, dh)
      g.globalCompositeOperation = 'source-in'
      g.fillStyle = lineColor()
      g.fillRect(0, 0, t.width, t.height)
      tile = t
    }

    const resize = () => {
      dpr = Math.min(Math.max(window.devicePixelRatio || 1, 1), 2)
      // 与 .bg-lines（position:fixed; inset:0）同一个盒子：不含滚动条。
      // 若用 innerWidth，会比背景层多出一条滚动条的宽度，等高线 SVG 被拉成不同尺寸，越靠右两层偏得越多。
      const ref = document.querySelector('.bg-lines')
      const box = ref ? ref.getBoundingClientRect() : null
      W = box && box.width > 0 ? box.width : document.documentElement.clientWidth      // 小数宽度也要一致
      H = box && box.height > 0 ? box.height : document.documentElement.clientHeight
      cvs.width = Math.max(1, Math.ceil(W * dpr))
      cvs.height = Math.max(1, Math.ceil(H * dpr))
      cvs.style.setProperty('width', W + 'px', 'important')
      cvs.style.setProperty('height', H + 'px', 'important')
      tile = null; tileKey = ''
      lastX = lastY = -9999
      buildTile()
      kick()
    }

    // 只重绘「上一帧位置 + 这一帧位置」两个小方块
    const sx = () => (W ? cvs.width / W : dpr)     // 位图像素 / CSS 像素（横）
    const sy = () => (H ? cvs.height / H : dpr)    // （纵）
    const clearBox = (x, y) => {
      if (x < -5000) return
      const kx = sx(), ky = sy()
      ctx.clearRect(Math.floor((x - BOX / 2) * kx), Math.floor((y - BOX / 2) * ky), Math.ceil(BOX * kx) + 1, Math.ceil(BOX * ky) + 1)
    }
    const drawSpot = (x, y, a) => {
      if (!tile || a <= 0.002 || x < -5000) return
      const kx = sx(), ky = sy()
      const bx = Math.floor((x - BOX / 2) * kx), by = Math.floor((y - BOX / 2) * ky)
      const bw = Math.ceil(BOX * kx) + 1, bh = Math.ceil(BOX * ky) + 1
      ctx.save()
      ctx.beginPath(); ctx.rect(bx, by, bw, bh); ctx.clip()
      ctx.globalAlpha = a
      ctx.drawImage(tile, bx, by, bw, bh, bx, by, bw, bh)           // 等高线（小块）
      ctx.globalCompositeOperation = 'destination-in'                  // 与光斑取交集（与旧版 mask-composite 等价）
      const gx = x * kx, gy = y * ky
      const grad = ctx.createRadialGradient(gx, gy, 0, gx, gy, R * kx)
      grad.addColorStop(0, 'rgba(0,0,0,1)')
      grad.addColorStop(74 / R, 'rgba(0,0,0,1)')
      grad.addColorStop(130 / R, 'rgba(0,0,0,0.55)')
      grad.addColorStop(1, 'rgba(0,0,0,0)')
      ctx.fillStyle = grad
      ctx.fillRect(bx, by, bw, bh)
      ctx.restore()
    }

    const frame = () => {
      raf = 0
      if (disposed) return
      // 惯性拖尾
      cx += (tx - cx) * 0.16
      cy += (ty - cy) * 0.16
      // 淡入淡出（约 0.42s）
      const da = targetAlpha - alpha
      alpha = Math.abs(da) < 0.01 ? targetAlpha : alpha + da * 0.14

      const moved = Math.abs(cx - lastX) > 0.15 || Math.abs(cy - lastY) > 0.15
      const fading = alpha !== targetAlpha
      if (moved || fading) {
        clearBox(lastX, lastY)
        clearBox(cx, cy)
        drawSpot(cx, cy, alpha)
        lastX = cx; lastY = cy
      }
      // 还在追赶目标 / 还在淡入淡出 → 继续；否则停帧（静止时零开销）
      const settling = Math.abs(tx - cx) > 0.15 || Math.abs(ty - cy) > 0.15 || alpha !== targetAlpha
      if (settling) raf = requestAnimationFrame(frame)
      else running = false
    }
    function kick () {
      if (running || disposed) return
      running = true
      raf = requestAnimationFrame(frame)
    }

    const onMove = e => {
      if (cx < -5000) { cx = e.clientX; cy = e.clientY }   // 第一次直接落在鼠标处，不从屏外飞入
      tx = e.clientX; ty = e.clientY
      targetAlpha = 1
      kick()
    }
    const hide = () => { targetAlpha = 0; kick() }

    resize()
    svgReady.then(() => { if (!disposed) { buildTile(); kick() } })

    // 皮肤 / 线条色变化后重建等高线（--bg-line 由 theme 写到 :root）
    const mo = new MutationObserver(() => { buildTile(); lastX = -9999; kick() })
    mo.observe(document.documentElement, { attributes: true, attributeFilter: ['style', 'data-ark-theme', 'data-ark-fx', 'data-dark'] })

    window.addEventListener('resize', resize)
    // 页面内容高度变化会让滚动条出现/消失 → 可视区宽度变化，画布要跟着重算
    const ro = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(() => {
      const rb = document.querySelector('.bg-lines')
      const bb = rb ? rb.getBoundingClientRect() : null
      const nw = bb && bb.width > 0 ? bb.width : document.documentElement.clientWidth
      const nh = bb && bb.height > 0 ? bb.height : document.documentElement.clientHeight
      if (Math.abs(nw - W) > 0.01 || Math.abs(nh - H) > 0.01) resize()
    }) : null
    if (ro) ro.observe(document.documentElement)
    window.addEventListener('pointermove', onMove, { passive: true })
    window.addEventListener('pointerleave', hide)
    window.addEventListener('blur', hide)
    document.addEventListener('mouseleave', hide)

    return () => {
      disposed = true
      cancelAnimationFrame(raf)
      mo.disconnect()
      if (ro) ro.disconnect()
      window.removeEventListener('resize', resize)
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerleave', hide)
      window.removeEventListener('blur', hide)
      document.removeEventListener('mouseleave', hide)
      ctx.clearRect(0, 0, cvs.width, cvs.height)
    }
  }, [effFx])

  // 04 雨水涟漪：每轮扩散结束（此刻透明度为 0）再换一个新随机落点 → 看不出跳变
  useEffect(() => {
    const wrap = cfRainRef.current
    if (!wrap) return
    const handlers = []
    Array.from(wrap.querySelectorAll('.rdrop')).forEach(drop => {
      const ring = drop.querySelector('i')
      if (!ring) return
      const onIter = () => {
        drop.style.setProperty('--rx', (Math.random() * 100).toFixed(2) + '%')
        drop.style.setProperty('--ry', (Math.random() * 100).toFixed(2) + '%')
      }
      ring.addEventListener('animationiteration', onIter)
      handlers.push([ring, onIter])
    })
    return () => handlers.forEach(([r, h]) => r.removeEventListener('animationiteration', h))
  }, [])

  // 「更多」菜单：点外部 / Esc 关闭
  useEffect(() => {
    if (!moreRowId) return
    const onDown = e => { if (!e.target.closest || !e.target.closest('.row-more')) setMoreRowId('') }
    const onKey = e => { if (e.key === 'Escape') setMoreRowId('') }
    document.addEventListener('mousedown', onDown)
    document.addEventListener('keydown', onKey)
    return () => { document.removeEventListener('mousedown', onDown); document.removeEventListener('keydown', onKey) }
  }, [moreRowId])

  // ── 日程作为事项显示（虚拟合并，不污染 todos 存储） ─────
  const scheduleTodos = useMemo(() => schedules.map(s => {
    const endMs = s.endTime ? new Date(s.endTime.replace(' ', 'T')).getTime() : NaN
    const done = !isNaN(endMs) && endMs <= nowTick
    return {
      id: 'sched-' + s.id,
      scheduleId: s.id,
      title: s.title,
      remark: s.remindBeforeStart ? `日程提醒：开始前${s.remindBeforeStart}分钟` : '日程',
      createdAt: s.startTime,
      completedAt: s.endTime,
      status: done ? 'completed' : 'pending',
      isSchedule: true
    }
  }), [schedules, nowTick])

  const displayTodos = useMemo(() => [...todos, ...scheduleTodos], [todos, scheduleTodos])

  // 01 横幅完成率：已完成 ÷ 全部条目。分母含已取消事项，也含日程；
  // 日程按结束时间到期即视为已完成（scheduleTodos 已处理）。06 看板是另一套「期内」统计，不在此处。
  const completionStats = useMemo(() => {
    const total = displayTodos.length
    const done = displayTodos.filter(t => t.status === 'completed').length
    return { total, done, pct: total ? Math.round((done / total) * 100) : 0 }
  }, [displayTodos])

  // 当前选中日期的日程（未选日期则不显示）
  const daySchedules = useMemo(() => {
    if (!selectedCalDate) return []
    return schedules.filter(s => (s.startTime || '').slice(0, 10) === selectedCalDate)
  }, [schedules, selectedCalDate])

  // ── 排序 & 搜索 ────────────────────────────────────────────
  const sortedTodos = useMemo(() => {
    return [...todos].sort((a, b) => (a.createdAt || '').localeCompare(b.createdAt || ''))
  }, [todos])

  const filteredTodos = useMemo(() => {
    const q = searchQuery.trim().toLowerCase()
    if (!q) return displayTodos
    return displayTodos.filter(t => {
      const title = (t.title || '').toLowerCase()
      const remark = (t.remark || '').toLowerCase()
      return title.includes(q) || remark.includes(q)
    })
  }, [displayTodos, searchQuery])

  const unfinishedTodos = useMemo(() => filteredTodos.filter(item => item.status === 'pending'), [filteredTodos])

  // 所有事项查看：状态筛选 + 排序
  const allViewTodos = useMemo(() => {
    let list = filteredTodos
    if (allStatusFilter !== 'all') list = list.filter(t => t.status === allStatusFilter)
    const key = allSortKey === 'completed' ? 'completedAt' : 'createdAt'
    return [...list].sort((a, b) => {
      const va = a[key] || ''
      const vb = b[key] || ''
      const cmp = va.localeCompare(vb)
      return allSortDir === 'asc' ? cmp : -cmp
    })
  }, [filteredTodos, allStatusFilter, allSortKey, allSortDir])

  // ── 新增 ──────────────────────────────────────────────────
  const addTodo = () => {
    if (!newTodoTitle.trim()) {
      showAlert('请输入新增事项内容')
      return
    }

    const todo = {
      id: 'u-' + crypto.randomUUID(),
      title: newTodoTitle.trim(),
      remark: newTodoRemark.trim(),
      projectId: newTodoProjectId || '',
      status: 'pending',
      createdAt: toDisplay(newTodoCreatedAt),
      completedAt: ''
    }

    setTodos([todo, ...todos])
    setNewTodoTitle('')
    setNewTodoRemark('')
    setNewTodoProjectId('')
    setNewTodoCreatedAt(nowStr())
    setNewTodoCreatedAtTouched(false)
  }

  // ── 修改 ──────────────────────────────────────────────────
  const loadTodoForEdit = id => {
    const todo = todos.find(item => item.id === id)
    if (!todo) return

    setEditTodoId(todo.id)
    setEditTodoTitle(todo.title)
    setEditTodoRemark(todo.remark)
    setEditTodoProjectId(todo.projectId || '')
    setEditTodoCreatedAt(toDateTimeLocal(todo.createdAt))
    setEditTodoCompletedAt(toDateTimeLocal(todo.completedAt))
  }

  const updateTodo = () => {
    if (!editTodoId) {
      showAlert('请选择要修改的事项')
      return
    }
    if (!editTodoTitle.trim()) {
      showAlert('修改后的事项内容不能为空')
      return
    }

    setTodos(
      todos.map(item =>
        item.id === editTodoId
          ? {
              ...item,
              title: editTodoTitle.trim(),
              remark: editTodoRemark.trim(),
              projectId: editTodoProjectId || '',
              createdAt: toDisplay(editTodoCreatedAt),
              completedAt: toDisplay(editTodoCompletedAt)
            }
          : item
      )
    )

    setEditTodoId('')
    setEditTodoTitle('')
    setEditTodoRemark('')
    setEditTodoProjectId('')
    setEditTodoCreatedAt('')
    setEditTodoCompletedAt('')
  }

  // ── 内联编辑（在条目内直接修改） ──────────────────────
  const startInlineEdit = id => {
    const t = todos.find(x => x.id === id)
    if (!t) return
    setEditingInlineId(id)
    setInlineTitle(t.title)
    setInlineRemark(t.remark || '')
    setInlineProjectId(t.projectId || '')
    setInlineCreatedAt(toDateTimeLocal(t.createdAt))
    setInlineCompletedAt(toDateTimeLocal(t.completedAt))
  }

  const saveInlineEdit = () => {
    if (!editingInlineId) return
    if (!inlineTitle.trim()) {
      showAlert('事项内容不能为空')
      return
    }
    setTodos(
      todos.map(x =>
        x.id === editingInlineId
          ? {
              ...x,
              title: inlineTitle.trim(),
              remark: inlineRemark.trim(),
              projectId: inlineProjectId || '',
              createdAt: toDisplay(inlineCreatedAt),
              completedAt: toDisplay(inlineCompletedAt)
            }
          : x
      )
    )
    setEditingInlineId('')
  }

  const cancelInlineEdit = () => setEditingInlineId('')

  // ── 完成 / 取消 / 恢复 ────────────────────────────────────
  const markTodoComplete = (id, time) => {
    if (!id) return
    setTodos(
      todos.map(item =>
        item.id === id
          ? { ...item, status: 'completed', completedAt: time ? toDisplay(time) : nowStr() }
          : item
      )
    )
    setCompleteTodoId('')
    setCompleteTodoTime(nowStr())
    setCompleteTodoTimeTouched(false)
  }

  const cancelTodo = id => {
    if (!id) return
    setTodos(
      todos.map(item => (item.id === id ? { ...item, status: 'cancelled', completedAt: '' } : item))
    )
  }

  const restoreTodo = id => {
    setTodos(
      todos.map(item => (item.id === id ? { ...item, status: 'pending', completedAt: '' } : item))
    )
  }

  // ── 完成/取消 动画：进度条(1s) → 边框凸出后消失/粉碎(1s) → 移除 ──
  const triggerLeave = (id, type) => {
    if (leaving) return
    setLeaving({ id, type })
    setLeavingPhase('progress')
  }

  useEffect(() => {
    if (!leaving) return
    // 测量待收起条目的实际高度
    const measure = () => { if (leavingRef.current) setLeavingH(leavingRef.current.offsetHeight) }
    const raf = requestAnimationFrame(() => requestAnimationFrame(measure))
    // 1s：进入退出阶段（开始收起/粉碎）
    const t1 = setTimeout(() => setLeavingPhase('exit'), 1000)
    // 2.1s：真正应用状态变更并移除（下方条目上移补位）
    const t2 = setTimeout(() => {
      const id = leaving.id
      const type = leaving.type
      setTodos(prev =>
        prev.map(t =>
          t.id === id
            ? type === 'complete'
              ? { ...t, status: 'completed', completedAt: nowStr() }
              : { ...t, status: 'cancelled', completedAt: '' }
            : t
        )
      )
      setLeaving(null)
      setLeavingPhase('progress')
      setSelectedIds(prev => prev.filter(x => x !== id))
      setCompleteTodoId('')
      setCompleteTodoTime(nowStr())
      setCompleteTodoTimeTouched(false)
    }, 2100)
    return () => { cancelAnimationFrame(raf); clearTimeout(t1); clearTimeout(t2) }
  }, [leaving])

  // ── 日程：添加 / 取消 ─────────────────────────────
  const showToast = message => setReminderToast(message)

  // 提醒：优先 Windows 原生通知（EXE），再回退浏览器通知，并始终显示应用内 toast
  const notifyReminder = message => {
    try {
      if (window.electronAPI && window.electronAPI.notify) {
        window.electronAPI.notify({ title: '📅 日程提醒', body: message })
      } else if ('Notification' in window) {
        if (Notification.permission === 'granted') {
          new Notification('📅 日程提醒', { body: message })
        } else if (Notification.permission !== 'denied') {
          Notification.requestPermission().then(p => {
            if (p === 'granted') new Notification('📅 日程提醒', { body: message })
          })
        }
      }
    } catch (e) {}
    showToast(message)
  }

  // 自绘提示 / 确认框（回调式，替代原生 alert/confirm）
  const showAlert = message => setDialog({ type: 'alert', message })
  const showConfirm = (message, onConfirm) => setDialog({ type: 'confirm', message, onConfirm })
  const closeDialog = () => setDialog(null)
  const acceptDialog = () => {
    const cb = dialog && dialog.onConfirm
    setDialog(null)
    if (typeof cb === 'function') cb()
  }
  const addSchedule = () => {
    if (!scheduleTitle.trim()) return showAlert('请填写日程标题')
    const s = {
      id: Date.now().toString(),
      title: scheduleTitle.trim(),
      startTime: scheduleStart,
      endTime: scheduleEnd,
      remindBeforeStart: Number(scheduleRemindStart) || 0,
      remindBeforeEnd: Number(scheduleRemindEnd) || 0
    }
    setSchedules(prev => [s, ...prev])
    // 自动选中该日程所在日期，便于立即看到
    if (s.startTime) setSelectedCalDate(s.startTime.slice(0, 10))
    setScheduleTitle('')
    setScheduleStart(nowStr())
    setScheduleEnd(nowStr())
    setScheduleStartTouched(false)
    setScheduleEndTouched(false)
  }
  const cancelSchedule = id => setSchedules(prev => prev.filter(s => s.id !== id))

  // 到点提醒：每 30s 检查一次（开始前/结束前提醒）
  useEffect(() => {
    if (!reminderToast) return
    const t = setTimeout(() => setReminderToast(null), 6000)
    return () => clearTimeout(t)
  }, [reminderToast])

  useEffect(() => {
    const check = () => {
      setNowTick(Date.now())
      const nowMs = Date.now()
      schedules.forEach(s => {
        const startMs = s.startTime ? new Date(s.startTime.replace(' ', 'T')).getTime() : NaN
        const endMs = s.endTime ? new Date(s.endTime.replace(' ', 'T')).getTime() : NaN
        if (!isNaN(startMs) && s.remindBeforeStart > 0 && !alertedSchedulesRef.current.has(s.id)) {
          const diff = (startMs - nowMs) / 60000
          if (diff >= 0 && diff <= s.remindBeforeStart) {
            alertedSchedulesRef.current.add(s.id)
            notifyReminder(`📅 日程「${s.title}」将在 ${Math.ceil(diff)} 分钟后开始`)
          }
        }
        if (!isNaN(endMs) && s.remindBeforeEnd > 0 && !alertedSchedulesRef.current.has(s.id + '_end')) {
          const diff = (endMs - nowMs) / 60000
          if (diff >= 0 && diff <= s.remindBeforeEnd) {
            alertedSchedulesRef.current.add(s.id + '_end')
            notifyReminder(`📅 日程「${s.title}」将在 ${Math.ceil(diff)} 分钟后结束`)
          }
        }
      })
    }
    check()
    const id = setInterval(check, 30000)
    return () => clearInterval(id)
  }, [schedules])

  const deleteTodo = id => {
    showConfirm('确定要永久删除这个事项吗？', () => {
      setTodos(prev => prev.filter(item => item.id !== id))
      setSelectedIds(prev => prev.filter(x => x !== id))
    })
  }

  // ── 批量管理 ─────────────────────────────────────────────
  const toggleSelect = id => {
    setSelectedIds(prev => (prev.includes(id) ? prev.filter(x => x !== id) : [...prev, id]))
  }

  const toggleSelectAll = list => {
    const ids = list.map(t => t.id).filter(Boolean)
    const allSelected = ids.length > 0 && ids.every(id => selectedIds.includes(id))
    if (allSelected) {
      setSelectedIds(prev => prev.filter(id => !ids.includes(id)))
    } else {
      setSelectedIds(prev => [...new Set([...prev, ...ids])])
    }
  }

  const allCurrentSelected = (list = filteredTodos) => {
    const ids = list.map(t => t.id).filter(Boolean)
    return ids.length > 0 && ids.every(id => selectedIds.includes(id))
  }

  const applyBulk = status => {
    if (!selectedIds.length) return
    setTodos(
      todos.map(t =>
        selectedIds.includes(t.id)
          ? {
              ...t,
              status,
              completedAt: status === 'completed' ? nowStr() : ''
            }
          : t
      )
    )
    setSelectedIds([])
  }

  const bulkComplete = () => applyBulk('completed')
  const bulkCancel = () => applyBulk('cancelled')
  const bulkRestore = () => applyBulk('pending')

  const bulkDelete = () => {
    if (!selectedIds.length) return
    const ids = [...selectedIds]
    showConfirm(`确定要永久删除选中的 ${ids.length} 项吗？`, () => {
      setTodos(prev => prev.filter(item => !ids.includes(item.id)))
      setSelectedIds([])
    })
  }

  // ── Excel 导入 / 导出 ─────────────────────────────────────
  const exportExcel = () => {
    if (sortedTodos.length === 0) {
      showAlert('当前没有事项可导出')
      return
    }

    const rows = sortedTodos.map((t, i) => ({
      序号: i + 1,
      待办事项: t.title,
      状态: statusText(t.status),
      创建时间: t.createdAt || '',
      完成时间: t.completedAt || '',
      备注: t.remark || ''
    }))

    const ws = XLSX.utils.json_to_sheet(rows)
    ws['!cols'] = [{ wch: 6 }, { wch: 40 }, { wch: 8 }, { wch: 18 }, { wch: 18 }, { wch: 40 }]

    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, '待办清单')

    const stamp = nowStr().replace(/[-:\s]/g, '').slice(0, 12)
    XLSX.writeFile(wb, `待办清单_${stamp}.xlsx`)
  }

  const handleImportFile = e => {
    const file = e.target.files && e.target.files[0]
    e.target.value = ''
    if (!file) return

    showConfirm('导入将以文件内容替换当前所有事项，是否继续？', () => {
      const reader = new FileReader()
    reader.onload = ev => {
      try {
        const data = new Uint8Array(ev.target.result)
        const wb = XLSX.read(data, { type: 'array' })
        const ws = wb.Sheets[wb.SheetNames[0]]
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true })

        const headerIdx = rows.findIndex(r => String(r[0]).trim() === '序号')
        if (headerIdx === -1) {
          showAlert('未识别到表头（序号/待办事项/状态/创建时间/完成时间/备注），无法导入')
          return
        }

        const val = (r, idx) => (r[idx] === undefined ? '' : String(r[idx]).trim())

        const parsed = []
        let last = null
        for (let i = headerIdx + 1; i < rows.length; i++) {
          const r = rows[i]
          const seq = val(r, 0)
          const title = val(r, 1)
          if (!seq && title) {
            if (last) last.remark = (last.remark ? last.remark + '\n' : '') + title
            continue
          }
          if (!title) continue

          const st = val(r, 2)
          const status = st === '已完成' ? 'completed' : st === '取消' ? 'cancelled' : 'pending'

          last = {
            id: 'u-' + crypto.randomUUID(),
            title,
            remark: val(r, 5),
            status,
            createdAt: val(r, 3),
            completedAt: val(r, 4)
          }
          parsed.push(last)
        }

        if (parsed.length === 0) {
          showAlert('文件中没有可导入的事项')
          return
        }

        setTodos(parsed)
        setSelectedIds([])
        showAlert(`成功导入 ${parsed.length} 项事项`)
      } catch (err) {
        console.error(err)
        showAlert('导入失败：' + err.message)
      }
    }
      reader.onerror = () => showAlert('读取文件失败')
      reader.readAsArrayBuffer(file)
    })
  }

  // ── 便签 ──────────────────────────────────────────────────
  const saveNote = () => {
    if (!noteContent.trim()) {
      showAlert('便签内容不能为空')
      return
    }

    if (editingNoteId) {
      setNotes(
        notes.map(note =>
          note.id === editingNoteId
            ? { ...note, content: noteContent.trim(), updatedAt: nowStr() }
            : note
        )
      )
      setEditingNoteId(null)
      setNoteContent('')
      return
    }

    const note = { id: 'n-' + crypto.randomUUID(), content: noteContent.trim(), createdAt: nowStr() }
    setNotes([note, ...notes])
    setNoteContent('')
  }

  const editNote = note => {
    setEditingNoteId(note.id)
    setNoteContent(note.content)
  }

  const deleteNote = id => {
    showConfirm('确定要删除这条便签吗？', () => {
      setNotes(prev => prev.filter(note => note.id !== id))
      if (editingNoteId === id) {
        setEditingNoteId(null)
        setNoteContent('')
      }
    })
  }

  // ══ 项目记录：派生数据 ═════════════════════════════════════
  const projectMap = useMemo(() => {
    const m = {}
    projects.forEach(p => { m[p.id] = p })
    return m
  }, [projects])

  const projectCustomers = useMemo(() => {
    const s = new Set()
    projects.forEach(p => { if (p.customer) s.add(p.customer) })
    return [...s].sort((a, b) => a.localeCompare(b, 'zh'))
  }, [projects])

  // 每个项目关联的待办条数
  const projectTodoCount = useMemo(() => {
    const m = {}
    todos.forEach(t => { if (t.projectId) m[t.projectId] = (m[t.projectId] || 0) + 1 })
    return m
  }, [todos])

  const filteredProjects = useMemo(() => {
    const q = projectQuery.trim().toLowerCase()
    return projects
      .filter(p => {
        if (projectCustomer !== 'all' && p.customer !== projectCustomer) return false
        if (!q) return true
        return PROJECT_FIELDS.some(f => String(p[f.key] || '').toLowerCase().includes(q))
      })
      .sort((a, b) => (b.date || '').localeCompare(a.date || ''))
  }, [projects, projectQuery, projectCustomer])

  // 待办关联项目：下拉选项（按项目号排）
  const projectOptions = useMemo(
    () => [...projects].sort((a, b) => String(a.projectNo || '').localeCompare(String(b.projectNo || ''))),
    [projects]
  )

  // ══ 数据看板：聚合（本周 / 本月 / 近 N 月 / 自定义） ══════
  const dash = useMemo(() => {
    const now = new Date()
    const dayKey = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`
    const monthKey = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}`
    const parseDay = s => {
      const [y, m, d] = String(s || '').split('-').map(Number)
      return new Date(y || 1970, (m || 1) - 1, d || 1)
    }
    const dateOf = s => String(s || '').slice(0, 10)

    // 1) 计算范围 + 时间粒度
    let start, end, grain
    if (dashRange === 'week') {
      const back = (now.getDay() + 6) % 7 // 周一为一周起点
      start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - back)
      end = new Date(now.getFullYear(), now.getMonth(), now.getDate() - back + 6)
      grain = 'day'
    } else if (dashRange === 'month') {
      start = new Date(now.getFullYear(), now.getMonth(), 1)
      end = new Date(now.getFullYear(), now.getMonth() + 1, 0)
      grain = 'day'
    } else if (dashRange === 'custom') {
      const a = parseDay(dashCustomStart || dayKey(now))
      const b = parseDay(dashCustomEnd || dayKey(now))
      start = a <= b ? a : b
      end = a <= b ? b : a
      grain = (end - start) / 86400000 <= 62 ? 'day' : 'month'
    } else {
      start = new Date(now.getFullYear(), now.getMonth() - (dashMonths - 1), 1)
      end = now
      grain = 'month'
    }
    const startKey = dayKey(start)
    const endKey = dayKey(end)

    // 2) 时间桶
    const buckets = []
    if (grain === 'day') {
      for (let d = new Date(start.getTime()); d <= end && buckets.length < 400; d.setDate(d.getDate() + 1)) {
        buckets.push({ key: dayKey(d), label: `${d.getMonth() + 1}/${d.getDate()}` })
      }
    } else {
      const cur = new Date(start.getFullYear(), start.getMonth(), 1)
      const last = new Date(end.getFullYear(), end.getMonth(), 1)
      while (cur <= last && buckets.length < 240) {
        const key = monthKey(cur)
        buckets.push({ key, label: buckets.length >= 12 ? `${cur.getFullYear()}/${cur.getMonth() + 1}` : `${cur.getMonth() + 1}月` })
        cur.setMonth(cur.getMonth() + 1)
      }
      if (buckets.length > 12) buckets.forEach(b => { b.label = b.key.replace('-', '/') })
    }
    const idxMap = {}
    buckets.forEach((b, i) => { idxMap[b.key] = i })
    const bucketOf = s => (grain === 'day' ? dateOf(s) : dateOf(s).slice(0, 7))
    const inRange = s => { const k = dateOf(s); return !!k && k >= startKey && k <= endKey }

    // 3) 范围内数据
    const projIn = projects.filter(p => inRange(p.date))
    const todoIn = todos.filter(t => inRange(t.createdAt))
    const doneIn = todos.filter(t => t.status === 'completed' && inRange(t.completedAt))

    const projTrend = buckets.map(b => ({ label: b.label, value: 0 }))
    projIn.forEach(p => { const i = idxMap[bucketOf(p.date)]; if (i !== undefined) projTrend[i].value++ })
    const todoNew = buckets.map(() => 0)
    todoIn.forEach(t => { const i = idxMap[bucketOf(t.createdAt)]; if (i !== undefined) todoNew[i]++ })
    const todoDone = buckets.map(() => 0)
    doneIn.forEach(t => { const i = idxMap[bucketOf(t.completedAt)]; if (i !== undefined) todoDone[i]++ })

    const custMap = {}
    projIn.forEach(p => { const c = p.customer || '未填写客户'; custMap[c] = (custMap[c] || 0) + 1 })
    const topCustomers = Object.entries(custMap)
      .sort((a, b) => b[1] - a[1]).slice(0, 10)
      .map(([label, value]) => ({ label, value }))

    const completed = todoIn.filter(t => t.status === 'completed').length
    const canceled = todoIn.filter(t => t.status === 'cancelled').length
    const pending = todoIn.filter(t => t.status === 'pending').length
    const linked = todoIn.filter(t => t.projectId && projectMap[t.projectId]).length

    return {
      buckets, months: buckets, projTrend, todoNew, todoDone, topCustomers,
      projIn, todoIn, doneIn,
      completed, canceled, pending, linked,
      customers: Object.keys(custMap).length,
      startKey, endKey, grain,
      rangeLabel: `${startKey.replace(/-/g, '.')} — ${endKey.replace(/-/g, '.')}`
    }
  }, [projects, todos, dashRange, dashMonths, dashCustomStart, dashCustomEnd, projectMap])

  const EMPTY_PROJ = { customer: '', date: todayStr(), projectNo: '', contractNo: '', designNo: '', projectName: '', remark: '' }

  // 单条待办关联 / 解除关联
  const setTodoProject = (todoId, projectId) => {
    setTodos(prev => prev.map(t => (t.id === todoId ? { ...t, projectId: projectId || '' } : t)))
  }

  const resetProjForm = () => {
    setProjectEditingId('')
    setProjForm({ ...EMPTY_PROJ, date: todayStr() })
    setProjDateTouched(false)
  }

  const saveProject = () => {
    const name = projForm.projectName.trim()
    const no = projForm.projectNo.trim()
    if (!name && !no) return showAlert('项目名称和项目号至少填一个')
    const base = {
      customer: projForm.customer.trim(),
      date: excelDateToStr(projForm.date),
      projectNo: no,
      contractNo: projForm.contractNo.trim(),
      designNo: projForm.designNo.trim(),
      projectName: name,
      remark: projForm.remark.trim()
    }
    if (projectEditingId) {
      setProjects(prev => prev.map(p => (p.id === projectEditingId ? { ...p, ...base } : p)))
    } else {
      setProjects(prev => [{ id: 'p-' + crypto.randomUUID(), ...base }, ...prev])
    }
    resetProjForm()
  }

  const projFormRef = useRef(null)
  const editProject = p => {
    setProjectEditingId(p.id)
    // 表单在表格上方：回填后滚回表单并聚焦，否则点了「修改」看起来没反应
    requestAnimationFrame(() => {
      const f = projFormRef.current
      if (!f) return
      f.scrollIntoView({ behavior: 'smooth', block: 'start' })
      const first = f.querySelector('input')
      if (first) setTimeout(() => first.focus({ preventScroll: true }), 250)
      f.classList.remove('flash'); void f.offsetWidth; f.classList.add('flash')
    })
    setProjDateTouched(true)
    setProjForm({
      customer: p.customer || '',
      date: p.date || '',
      projectNo: p.projectNo || '',
      contractNo: p.contractNo || '',
      designNo: p.designNo || '',
      projectName: p.projectName || '',
      remark: p.remark || ''
    })
  }

  const deleteProject = id => {
    showConfirm('删除这条项目记录吗？关联的待办会解除关联（待办本身保留）。', () => {
      setProjects(prev => prev.filter(p => p.id !== id))
      setTodos(prev => prev.map(t => (t.projectId === id ? { ...t, projectId: '' } : t)))
      if (projectEditingId === id) resetProjForm()
    })
  }

  const exportProjects = () => {
    if (!filteredProjects.length) return showAlert('当前没有可导出的项目')
    const rows = filteredProjects.map(p => {
      const o = {}
      PROJECT_FIELDS.forEach(f => { o[f.label] = p[f.key] || '' })
      o['关联待办'] = projectTodoCount[p.id] || 0
      return o
    })
    const ws = XLSX.utils.json_to_sheet(rows)
    ws['!cols'] = PROJECT_FIELDS.map(f => ({ wch: f.wch })).concat([{ wch: 10 }])
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, ws, '项目记录')
    const stamp = nowStr().replace(/[-:\s]/g, '').slice(0, 12)
    XLSX.writeFile(wb, `项目记录_${stamp}.xlsx`)
  }

  // 导入项目 Excel：自动挑「项目最新版」→「全部明细」→ 首个工作表
  const handleProjectFile = e => {
    const file = e.target.files && e.target.files[0]
    e.target.value = ''
    if (!file) return
    const reader = new FileReader()
    reader.onerror = () => showAlert('读取文件失败')
    reader.onload = ev => {
      try {
        const wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' })
        const prefer = ['项目最新版', '全部明细']
        const sheetName = prefer.find(n => wb.SheetNames.includes(n)) || wb.SheetNames[0]
        const ws = wb.Sheets[sheetName]
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', blankrows: false })
        if (!rows.length) return showAlert('工作表是空的')

        // 表头识别：先「完全一致」，再「包含匹配」；已占用的列不再复用
        const normH = s => cellStr(s).replace(/\s/g, '')
        const matchHeader = r => {
          const cells = r.map(c => normH(c))
          const cand = {}
          PROJECT_HEADER_MAP.forEach(({ key, pats }) => {
            if (cand[key] !== undefined) return
            cells.forEach((t, ci) => {
              if (cand[key] !== undefined || !t) return
              if (pats.some(p => t === p)) cand[key] = ci
            })
          })
          PROJECT_HEADER_MAP.forEach(({ key, pats }) => {
            if (cand[key] !== undefined) return
            cells.forEach((t, ci) => {
              if (cand[key] !== undefined || !t) return
              if (Object.values(cand).includes(ci)) return
              if (pats.some(p => t.includes(p))) cand[key] = ci
            })
          })
          return cand
        }

        let headIdx = -1
        let colMap = {}
        for (let i = 0; i < Math.min(rows.length, 12); i++) {
          const cand = matchHeader(rows[i] || [])
          if (cand.projectNo !== undefined || cand.projectName !== undefined) { headIdx = i; colMap = cand; break }
        }
        if (headIdx === -1) return showAlert('没找到表头：需要包含「项目号」或「项目名称」列')

        const parsed = []
        for (let i = headIdx + 1; i < rows.length; i++) {
          const r = rows[i] || []
          const item = {}
          Object.keys(colMap).forEach(k => {
            const v = r[colMap[k]]
            item[k] = k === 'date' ? excelDateToStr(v) : cellStr(v)
          })
          const hasData = (item.projectNo || item.projectName || item.customer)
          if (!hasData) continue
          parsed.push({
            id: 'p-' + crypto.randomUUID(),
            customer: item.customer || '',
            date: item.date || '',
            projectNo: item.projectNo || '',
            contractNo: item.contractNo || '',
            designNo: item.designNo || '',
            projectName: item.projectName || '',
            remark: item.remark || ''
          })
        }
        if (!parsed.length) return showAlert('没有解析到有效项目行')

        // 按项目号去重（保留日期更新的一条），避免「全部明细」里重复
        const byNo = new Map()
        const noDup = []
        parsed.forEach(p => {
          const key = p.projectNo || `${p.customer}|${p.projectName}`
          const prev = byNo.get(key)
          if (!prev) { byNo.set(key, p); noDup.push(p); return }
          if ((p.date || '') > (prev.date || '')) {
            const idx = noDup.indexOf(prev)
            if (idx >= 0) noDup[idx] = p
            byNo.set(key, p)
          }
        })

        showConfirm(
          `工作表「${sheetName}」解析到 ${parsed.length} 行，去重后 ${noDup.length} 个项目。\n导入会替换当前全部项目记录，是否继续？`,
          () => {
            setProjects(noDup)
            setTodos(prev => prev.map(t => ({ ...t, projectId: '' })))
            setProjectCustomer('all')
            resetProjForm()
            showAlert(`已导入 ${noDup.length} 个项目（来自「${sheetName}」）`)
          }
        )
      } catch (err) {
        console.error(err)
        showAlert('导入失败：' + err.message)
      }
    }
    reader.readAsArrayBuffer(file)
  }

  // ── 日历 ──────────────────────────────────────────────────
  const today = new Date()
  const calCells = useMemo(() => {
    const year = calYear
    const month = calMonth
    const firstDate = new Date(year, month, 1)
    const startWeekday = (firstDate.getDay() + 6) % 7
    const daysInMonth = new Date(year, month + 1, 0).getDate()
    const fmt = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`

    const cells = []
    // 上月补位（灰色，不可点）
    for (let i = startWeekday; i > 0; i--) {
      const d = new Date(year, month, 1 - i)
      cells.push({ date: fmt(d), day: d.getDate(), outside: true })
    }
    for (let d = 1; d <= daysInMonth; d++) {
      cells.push({ date: `${year}-${pad(month + 1)}-${pad(d)}`, day: d })
    }
    // 下月补位：补满最后一行
    let n = 1
    while (cells.length % 7 !== 0) {
      const d = new Date(year, month + 1, n++)
      cells.push({ date: fmt(d), day: d.getDate(), outside: true })
    }
    return cells
  }, [calYear, calMonth])

  const todosOnDate = dateStr => {
    return todos.filter(t => (t.createdAt || '').startsWith(dateStr))
  }

  // 是否命中当前搜索词
  const matchesSearch = t => {
    const q = searchQuery.trim().toLowerCase()
    if (!q) return false
    const title = (t.title || '').toLowerCase()
    const remark = (t.remark || '').toLowerCase()
    return title.includes(q) || remark.includes(q)
  }

  // 日历搜索：命中搜索词的全部事项（按创建时间排序）
  const calSearchResults = useMemo(() => {
    const q = searchQuery.trim().toLowerCase()
    if (!q) return []
    return todos.filter(t => {
      const title = (t.title || '').toLowerCase()
      const remark = (t.remark || '').toLowerCase()
      return title.includes(q) || remark.includes(q)
    }).sort((a, b) => (a.createdAt || '').localeCompare(b.createdAt || ''))
  }, [todos, searchQuery])

  const changeMonth = delta => {
    let m = calMonth + delta
    let y = calYear
    if (m < 0) {
      m = 11
      y -= 1
    } else if (m > 11) {
      m = 0
      y += 1
    }
    setCalYear(y)
    setCalMonth(m)
  }

  const goToday = () => {
    setCalYear(today.getFullYear())
    setCalMonth(today.getMonth())
  }

  // 在日历内跳转到该日期所在月份，并让该日期背景闪一下
  const flashToDate = dateStr => {
    if (!dateStr) return
    const d = new Date(String(dateStr).replace(' ', 'T'))
    if (isNaN(d.getTime())) return
    setCalYear(d.getFullYear())
    setCalMonth(d.getMonth())
    const day = String(dateStr).slice(0, 10)
    setSelectedCalDate(day)
    setFlashCalDate(day)
  }

  // ── 工具栏 ────────────────────────────────────────────────
  const toolbar = (
    <div className="toolbar">
      <label className="search-box">
        <span className="search-ic"><Icon name="search" /></span>
        <input value={searchQuery} onChange={e => setSearchQuery(e.target.value)} placeholder="搜索事项 / 备注…" />
        {searchQuery && (
          <button className="clear-search" onClick={() => setSearchQuery('')} aria-label="清除搜索"><Icon name="x" /></button>
        )}
      </label>
      <div className="density-toggle">
        <button className={density === 'compact' ? 'active' : ''} onClick={() => setDensity('compact')}>紧凑</button>
        <button className={density === 'comfortable' ? 'active' : ''} onClick={() => setDensity('comfortable')}>舒适</button>
      </div>
      <div className="toolbar-actions">
        <button className="outline-btn" onClick={() => fileInputRef.current && fileInputRef.current.click()}>
          <Icon name="import" /> 导入 Excel
        </button>
        <button className="outline-btn" onClick={exportExcel}>
          <Icon name="export" /> 导出 Excel
        </button>
      </div>
      <input ref={fileInputRef} type="file" accept=".xlsx,.xls" style={{ display: 'none' }} onChange={handleImportFile} />
    </div>
  )

  const bulkBar = selectedIds.length > 0 && (
    <div className="bulk-bar">
      <span className="bulk-count">已选 {selectedIds.length} 项</span>
      <button className="bulk-btn complete" onClick={bulkComplete}><Icon name="check" /> 批量完成</button>
      <button className="bulk-btn cancel" onClick={bulkCancel}><Icon name="x" /> 批量取消</button>
      <button className="bulk-btn restore" onClick={bulkRestore}>↺ 批量恢复</button>
      <button className="bulk-btn danger" onClick={bulkDelete}><Icon name="trash" /> 批量删除</button>
      <button className="bulk-btn ghost" onClick={() => setSelectedIds([])}>清空选择</button>
    </div>
  )

  // ── 渲染 ──────────────────────────────────────────────────
  // ── 自定义皮肤：保存 / 载入 / 删除 ─────────────────────────
  // 导入 SVG 文件：读成文本塞进 bgCode
  const handleSvgFile = e => {
    const file = e.target.files && e.target.files[0]
    e.target.value = ''
    if (!file) return
    if (file.size > BG_SVG_MAX) {
      showAlert(`文件太大：${Math.round(file.size / 1024)} KB，上限 ${BG_SVG_MAX / 1024} KB`)
      return
    }
    const reader = new FileReader()
    reader.onload = () => {
      const text = String(reader.result || '')
      const r = sanitizeSvg(text)
      if (!r.ok) {
        showAlert('导入失败：' + r.err)
        return
      }
      setCustom(c => ({ ...c, bgCode: text, bg: 'custom' }))
    }
    reader.onerror = () => showAlert('读取文件失败')
    reader.readAsText(file)
  }

  // 当前导入图案的状态提示
  const svgStatus = useMemo(() => {
    if (custom.bg !== 'custom') return { text: '', cls: '' }
    if (!String(custom.bgCode || '').trim()) return { text: '还没有导入图案 —— 背景会显示为「无」', cls: '' }
    const r = sanitizeSvg(custom.bgCode)
    if (!r.ok) return { text: '✕ ' + r.err, cls: 'is-err' }
    return { text: `✓ 已生效 · ${Math.round(r.size / 1024)} KB · 颜色跟随「背景线条」`, cls: 'is-ok' }
  }, [custom.bg, custom.bgCode])

  const saveSkin = () => {
    const name = skinName.trim() || `皮肤 ${skins.length + 1}`
    const item = { id: 'skin-' + Date.now(), name, config: { ...custom } }
    const next = [...skins, item]
    setSkins(next)
    setSkinName('')
    try {
      storage.set(SKINS_STORAGE_KEY, JSON.stringify(next))
    } catch (e) {}
  }

  const loadSkin = s => {
    setCustom({ ...DEFAULT_CUSTOM, ...s.config })
    setTheme('custom')
  }

  const deleteSkin = id => {
    showConfirm('确定要删除这套皮肤吗？', () => {
      const next = skins.filter(x => x.id !== id)
      setSkins(next)
      try {
        storage.set(SKINS_STORAGE_KEY, JSON.stringify(next))
      } catch (e) {}
    })
  }

  return (
    <div className="app">
      <div className="titlebar-drag" aria-hidden="true" />
      {/* 流云 · 局部辉光（柔光团缓慢漂移 + 呼吸，无渐变滚动） */}
      <div className="fx-cloud" aria-hidden="true">
        {CLOUD_BLOBS.map((b, i) => (
          <span
            key={i}
            className="cloud"
            style={{
              '--cx': b.cx,
              '--cy': b.cy,
              '--cs': b.cs + 'px',
              '--cd': (b.cd / (custom.cloudSpeed || 1)).toFixed(2) + 's',
              '--cdx': b.cdx,
              '--cdy': b.cdy,
              '--cop': b.cop,
              '--cdelay': b.delay
            }}
          />
        ))}
      </div>
      {/* 背景线条层：02 等高线 / 自定义导入的 SVG（遮罩 + 背景色 → 线条颜色可换） */}
      <div
        className="bg-lines"
        aria-hidden="true"
        data-has={bgMaskUrl ? '1' : '0'}
        data-fit={custom.bgFit || 'tile'}
      />
      {/* 01 工业 ARK：点阵呼吸波浪（左下 → 右上） */}
      <div className="ark-wave" aria-hidden="true" />
      {/* 04 工作室 CORPORATE：线条雨滴涟漪（落点随机） */}
      <div className="cf-rain" aria-hidden="true" ref={cfRainRef}>
        {cfDrops.map((d, i) => (
          <span
            className="rdrop"
            key={i}
            style={{
              '--rx': d.x.toFixed(2) + '%',
              '--ry': d.y.toFixed(2) + '%',
              '--rdur': d.dur.toFixed(2) + 's',
              '--rdelay': d.delay.toFixed(2) + 's',
              '--rsize': d.size.toFixed(0) + 'px'
            }}
          >
            <i style={{ '--rs': 1, '--rop': 0.8 }} />
            <i style={{ '--rs': 0.68, '--rop': 0.64 }} />
            <i style={{ '--rs': 0.38, '--rop': 0.5 }} />
          </span>
        ))}
      </div>
      {/* 02 野外 ENDFIELD：网格光标跟随（加粗 + 微微放大 + 惯性拖尾） */}
      <canvas className="ef-cursor" aria-hidden="true" ref={efCursorRef} />
      {reminderToast && <div className="reminder-toast">{reminderToast}</div>}

      {dialog && (
        <div className="modal-mask" onClick={closeDialog}>
          <div className="modal-box" onClick={e => e.stopPropagation()}>
            <div className="modal-message">{dialog.message}</div>
            <div className="modal-actions">
              {dialog.type === 'confirm' && (
                <button className="outline-btn" onClick={closeDialog}>取消</button>
              )}
              <button className="primary-btn" onClick={acceptDialog}>确定</button>
            </div>
          </div>
        </div>
      )}
      <aside className="rail">
        <div className="rail-brand">
          <span className="rail-mark" aria-hidden="true" />
          <div className="rail-brand-copy">
            <h1>待办管理与便签</h1>
            <p>管理事项、查看全部任务、记录灵感便签</p>
          </div>
        </div>

        <nav className="tabs" aria-label="栏目导航">
          {NAV_TABS.map(([key, label], i) => (
            <button
              key={key}
              className={activeTab === key ? 'tab active' : 'tab'}
              style={{ '--i': i }}
              aria-current={activeTab === key ? 'page' : undefined}
              title={label}
              onClick={() => setActiveTab(key)}
            >
              <span className="tab-idx">{ARK_MODES[key].idx}</span>
              <span className="tab-label">{label}</span>
              <span className="tab-latin">{ARK_MODES[key].kicker}</span>
            </button>
          ))}
        </nav>

        <div className="rail-foot">
          <div className="rail-date" aria-label="今天日期">
            <b>{pad(new Date().getMonth() + 1)}.{pad(new Date().getDate())}</b>
            <em>周{'日一二三四五六'[new Date().getDay()]}</em>
          </div>
          <div className="ark-status">
            <span><em>待完成</em><b>{todos.filter(t => t.status === 'pending').length}</b></span>
            <span><em>全部</em><b>{todos.length}</b></span>
            <span><em>日程</em><b>{schedules.length}</b></span>
          </div>
          <div className="ark-motion" role="group" aria-label="动效偏好">
            <em>动效</em>
            <div className="ark-motion-seg">
              {MOTION_OPTS.map(opt => (
                <button
                  key={opt.value}
                  type="button"
                  title={opt.title}
                  aria-pressed={motion === opt.value}
                  className={motion === opt.value ? 'active' : ''}
                  onClick={() => setMotion(opt.value)}
                >
                  {opt.label}
                </button>
              ))}
            </div>
          </div>
        </div>
      </aside>

      <main className="main" data-mode={activeTab}>
        {/* Ark stage 头：每个栏位独立编排（索引 + 微标签 + 实时仪表） */}
        <div className="ark-stage" key={activeTab}>
          <span className="ark-stage-idx" aria-hidden="true">{ARK_MODES[activeTab].idx}</span>
          <div className="ark-stage-copy">
            <p className="ark-stage-kicker">
              <span className="ark-signal-dot" aria-hidden="true"></span>
              {ARK_MODES[activeTab].kicker}
            </p>
            <h2 className="ark-stage-title">{ARK_MODES[activeTab].title}</h2>
          </div>
          {activeTab === 'todo' && (() => {
            const pct = completionStats.pct
            return (
              <>
                <div className="ark-stage-ring" style={{ '--p': pct }} role="img" aria-label={`完成率 ${pct}%`}>
                  <span>{pct}<small>%</small></span>
                </div>
                <i className="ark-stage-bar" style={{ '--p': pct + '%' }} aria-hidden="true" />
              </>
            )
          })()}
          <div className="ark-stage-meter">
            {activeTab === 'todo' && (
              <>
                <span title={`已完成 ${completionStats.done} / 全部 ${completionStats.total}（含已取消与日程）`}><em>完成率</em><b>{completionStats.pct}%</b></span>
                <span><em>待完成</em><b>{todos.filter(t => t.status === 'pending').length}</b></span>
              </>
            )}
            {activeTab === 'all' && (
              <>
                <span><em>筛选</em><b>{statusLabel(allStatusFilter)}</b></span>
                <span><em>显示</em><b>{allViewTodos.length}</b></span>
              </>
            )}
            {activeTab === 'calendar' && (
              <>
                <span><em>月份</em><b>{calYear}.{pad(calMonth + 1)}</b></span>
                <span><em>日程</em><b>{schedules.length}</b></span>
              </>
            )}
            {activeTab === 'notes' && <span><em>便签</em><b>{notes.length}</b></span>}
            {activeTab === 'projects' && (
              <>
                <span><em>项目</em><b>{projects.length}</b></span>
                <span><em>客户</em><b>{projectCustomers.length}</b></span>
              </>
            )}
            {activeTab === 'dashboard' && (
              <>
                <span><em>项目</em><b>{projects.length}</b></span>
                <span><em>待办</em><b>{todos.length}</b></span>
              </>
            )}
            {activeTab === 'theme' && (
              <>
                <span><em>家族</em><b className="is-text">{ARK_THEMES.find(t => t.value === theme).latin}</b></span>
                <span><em>档位</em><b className="is-text">MAXIMAL</b></span>
              </>
            )}
          </div>
        </div>

        {/* 待办管理 */}
        {activeTab === 'todo' && (
          <section className="todo-layout">
            <div className="panel form-panel">
              <h2>新增 / 修改</h2>

              <div className="form-section">
                <h3><i className="fs-no">A</i>新增事项<em className="fs-en">NEW</em></h3>
                <label className="is-req">事项内容
                  <input value={newTodoTitle} onChange={e => setNewTodoTitle(e.target.value)} placeholder="例如：明天下午提交周报" />
                </label>
                <label>备注
                  <textarea value={newTodoRemark} onChange={e => setNewTodoRemark(e.target.value)} placeholder="可以写详细说明、时间、地点等" />
                </label>
                <label>关联项目
                  <ProjectSelect value={newTodoProjectId} onChange={setNewTodoProjectId} projects={projectOptions} />
                </label>
                <label>创建时间
                  <input type="datetime-local" value={toDateTimeLocal(newTodoCreatedAt)} onChange={e => { setNewTodoCreatedAt(e.target.value); setNewTodoCreatedAtTouched(true) }} />
                </label>
                <button className="primary-btn" onClick={addTodo}>新增事项</button>
              </div>

              <div className="form-section">
                <h3><i className="fs-no">B</i>修改事项<em className="fs-en">EDIT</em></h3>
                <label>选择事项
                  <select value={editTodoId} onChange={e => loadTodoForEdit(e.target.value)}>
                    <option value="">请选择要修改的事项</option>
                    {todos.map(item => (
                      <option key={item.id} value={item.id}>[{item.title}]</option>
                    ))}
                  </select>
                </label>
                {editTodoId ? (
                  <div className="edit-fields">
                <label>事项内容
                  <input value={editTodoTitle} onChange={e => setEditTodoTitle(e.target.value)} placeholder="修改后的事项" />
                </label>
                <label>备注
                  <textarea value={editTodoRemark} onChange={e => setEditTodoRemark(e.target.value)} placeholder="修改后的备注" />
                </label>
                <label>关联项目
                  <ProjectSelect value={editTodoProjectId} onChange={setEditTodoProjectId} projects={projectOptions} />
                </label>
                <label>创建时间
                  <input type="datetime-local" value={toDateTimeLocal(editTodoCreatedAt)} onChange={e => setEditTodoCreatedAt(e.target.value)} />
                </label>
                <label>完成时间
                  <input type="datetime-local" value={toDateTimeLocal(editTodoCompletedAt)} onChange={e => setEditTodoCompletedAt(e.target.value)} />
                </label>
                <button className="primary-btn" onClick={updateTodo}>保存修改</button>
                  </div>
                ) : (
                  <p className="form-hint">选中一条事项后，字段会在这里展开。</p>
                )}
              </div>

              <div className="form-section">
                <h3><i className="fs-no">C</i>标记事项完成<em className="fs-en">DONE</em></h3>
                <label>选择未完成事项
                  <select value={completeTodoId} onChange={e => setCompleteTodoId(e.target.value)}>
                    <option value="">请选择要完成的事项</option>
                    {unfinishedTodos.map(item => (
                      <option key={item.id} value={item.id}>{item.title}</option>
                    ))}
                  </select>
                </label>
                <label>完成时间
                  <input type="datetime-local" value={toDateTimeLocal(completeTodoTime)} onChange={e => { setCompleteTodoTime(e.target.value); setCompleteTodoTimeTouched(true) }} />
                </label>
                <button className="success-btn" onClick={() => markTodoComplete(completeTodoId, completeTodoTime)}>标记完成</button>
              </div>
            </div>

            <div className="panel list-panel">
              <div className="panel-title-row">
                <h2>待办事项</h2>
                <div className="title-meta">
                  <span title="含日程">{unfinishedTodos.filter(x => !x.isSchedule).length} 待办{unfinishedTodos.some(x => x.isSchedule) ? ` · ${unfinishedTodos.filter(x => x.isSchedule).length} 日程` : ''}</span>
                  <label className="select-all">
                    <input type="checkbox" checked={allCurrentSelected(unfinishedTodos)} onChange={() => toggleSelectAll(unfinishedTodos)} />
                    全选
                  </label>
                </div>
              </div>

              {toolbar}
              {bulkBar}

              {unfinishedTodos.length === 0 ? (
                <div className="empty">当前没有匹配的待办事项，很棒哦～</div>
              ) : (
                <div className={`todo-list ${density}`}>
                  {density === 'compact' && (
                    <div className="todo-head" aria-hidden="true">
                      <span className="th-c" />
                      <span className="th-n">序号</span>
                      <span className="th-s">状态</span>
                      <span className="th-t">事项</span>
                      <span className="th-p">项目</span>
                      <span className="th-a">操作</span>
                    </div>
                  )}
                  {unfinishedTodos.map((item, idx) => {
                    // 日程事项：专属展示（紫色日程徽章 + 起止时间 + 取消日程）
                    if (item.isSchedule) {
                      return (
                        <div className={`todo-row schedule-row ${density}`} data-status="schedule" key={item.id}>
                          <span className="row-check-ph" aria-hidden="true" />
                          <span className="seq-no">{pad(idx + 1)}</span>
                          <span className="status schedule">日程</span>
                          <h4 className="row-title" title={item.title}>{item.title}</h4>
                          <span className="schedule-row-time" title={`${item.createdAt} → ${item.completedAt}`}>{(item.createdAt || '').slice(5)} → {(item.createdAt || '').slice(0, 10) === (item.completedAt || '').slice(0, 10) ? (item.completedAt || '').slice(11) : (item.completedAt || '').slice(5)}</span>
                          <div className="row-actions">
                            <button data-act="cancel" className="danger-text" onClick={() => cancelSchedule(item.scheduleId)}>取消</button>
                          </div>
                        </div>
                      )
                    }
                    // 内联编辑状态：在条目内直接改
                    if (editingInlineId === item.id) {
                      return (
                        <div className="inline-edit" key={item.id}>
                          <label>事项内容
                            <input value={inlineTitle} onChange={e => setInlineTitle(e.target.value)} placeholder="事项内容" />
                          </label>
                          <label>备注
                            <input value={inlineRemark} onChange={e => setInlineRemark(e.target.value)} placeholder="备注" />
                          </label>
                          <label>关联项目
                            <ProjectSelect value={inlineProjectId} onChange={setInlineProjectId} projects={projectOptions} />
                          </label>
                          <div className="inline-time-row">
                            <label>创建时间
                              <input type="datetime-local" value={inlineCreatedAt} onChange={e => setInlineCreatedAt(e.target.value)} />
                            </label>
                            <label>完成时间
                              <input type="datetime-local" value={inlineCompletedAt} onChange={e => setInlineCompletedAt(e.target.value)} />
                            </label>
                          </div>
                          <div className="inline-actions">
                            <button className="primary-btn" onClick={saveInlineEdit}>保存</button>
                            <button onClick={cancelInlineEdit}>取消</button>
                          </div>
                        </div>
                      )
                    }
                    // 紧凑：一行一条，操作按钮靠右，不显示备注
                    if (density === 'compact') {
                      const isLeaving = leaving && leaving.id === item.id
                      return (
                        <div
                          ref={isLeaving ? leavingRef : null}
                          className={'todo-row' + (isLeaving ? ` leaving ${leaving.type} ${leavingPhase}` : '')}
                          data-status={item.status}
                          key={item.id}
                          style={isLeaving ? { maxHeight: leavingPhase === 'exit' ? 0 : leavingH, overflow: 'hidden', transition: leavingPhase === 'exit' ? 'max-height 1s ease, opacity 0.9s ease' : 'none' } : undefined}
                        >
                          <input
                            type="checkbox"
                            className="row-check"
                            checked={selectedIds.includes(item.id)}
                            onChange={() => toggleSelect(item.id)}
                          />
                          <span className="seq-no">{pad(idx + 1)}</span>
                          <span className={statusClass(item.status)}>{statusText(item.status)}</span>
                          <h4 className="row-title" title={item.title} onClick={() => startInlineEdit(item.id)}>{item.title}</h4>
                          {linkRowId === item.id ? (
                            <span className="proj-inline">
                              <ProjectSelect
                                value={item.projectId || ''}
                                projects={projectOptions}
                                placeholder="选择项目…"
                                onChange={v => { setTodoProject(item.id, v); setLinkRowId('') }}
                              />
                            </span>
                          ) : item.projectId && projectMap[item.projectId] ? (
                            <span className="proj-chip" title={'关联项目：' + (projectMap[item.projectId].projectName || '') + '（点击可修改）'}>
                              <button type="button" onClick={() => setLinkRowId(item.id)}>
                                {projectMap[item.projectId].projectNo || '项目'}
                              </button>
                            </span>
                          ) : null}
                          {isLeaving && leaving.type === 'cancel' && (
                            <div className="particle-burst">
                              {LEAVE_SHARDS.map((s, i) => (
                                <span key={i} className="shard" style={{ left: s.x, top: s.y, '--dx': s.dx, '--dy': s.dy, '--del': s.d }} />
                              ))}
                            </div>
                          )}
                          <div className="row-actions">
                            <span className="row-more">
                              <button type="button" className="more-btn" aria-haspopup="menu" aria-expanded={moreRowId === item.id} aria-label="更多操作" title="更多操作" onClick={() => setMoreRowId(moreRowId === item.id ? '' : item.id)}>⋯</button>
                              {moreRowId === item.id && (
                                <div className="row-more-menu" role="menu">
                                  <button role="menuitem" onClick={() => { setLinkRowId(item.id); setMoreRowId('') }}>{item.projectId ? '换项目' : '关联项目'}</button>
                                  <button role="menuitem" onClick={() => { startInlineEdit(item.id); setMoreRowId('') }}>修改</button>
                                  <hr />
                                  <button role="menuitem" className="danger-text" onClick={() => { setMoreRowId(''); triggerLeave(item.id, 'cancel') }}>取消事项</button>
                                </div>
                              )}
                            </span>
                            <button data-act="complete" onClick={() => triggerLeave(item.id, 'complete')}>完成</button>
                          </div>
                        </div>
                      )
                    }
                    // 舒适：保持原有卡片显示
                    const isSComfortLeaving = leaving && leaving.id === item.id
                    return (
                      <article
                        ref={isSComfortLeaving ? leavingRef : null}
                        className={'todo-card' + (isSComfortLeaving ? ` leaving ${leaving.type} ${leavingPhase}` : '')}
                        data-status={item.status}
                        key={item.id}
                        style={isSComfortLeaving ? { maxHeight: leavingPhase === 'exit' ? 0 : leavingH, overflow: 'hidden', transition: leavingPhase === 'exit' ? 'max-height 1s ease, opacity 0.9s ease' : 'none' } : undefined}
                      >
                        <div className="todo-card-header">
                          <div className="todo-title-wrap">
                            <input
                              type="checkbox"
                              className="row-check"
                              checked={selectedIds.includes(item.id)}
                              onChange={() => toggleSelect(item.id)}
                            />
                            <span className="seq-no">{pad(idx + 1)}</span>
                            <h3>{item.title}</h3>
                          </div>
                          <span className={statusClass(item.status)}>{statusText(item.status)}</span>
                        </div>
                        {item.remark && <p>{item.remark}</p>}
                        {linkRowId === item.id ? (
                          <div className="proj-inline">
                            <ProjectSelect
                              value={item.projectId || ''}
                              projects={projectOptions}
                              placeholder="选择项目…"
                              onChange={v => { setTodoProject(item.id, v); setLinkRowId('') }}
                            />
                          </div>
                        ) : item.projectId && projectMap[item.projectId] ? (
                          <div className="meta proj-meta">
                            关联项目：{projectMap[item.projectId].projectNo}
                            {projectMap[item.projectId].projectName ? ' · ' + projectMap[item.projectId].projectName : ''}
                            <button type="button" className="link-btn" onClick={() => setLinkRowId(item.id)}>修改</button>
                          </div>
                        ) : null}
                        <div className="meta">创建时间：{item.createdAt}</div>
                        {isSComfortLeaving && leaving.type === 'cancel' && (
                          <div className="particle-burst">
                            {LEAVE_SHARDS.map((s, i) => (
                              <span key={i} className="shard" style={{ left: s.x, top: s.y, '--dx': s.dx, '--dy': s.dy, '--del': s.d }} />
                            ))}
                          </div>
                        )}
                        <div className="card-actions">
                          <button data-act="link" onClick={() => setLinkRowId(linkRowId === item.id ? '' : item.id)}>
                            {item.projectId ? '换项目' : '关联项目'}
                          </button>
                          <button data-act="edit" onClick={() => startInlineEdit(item.id)}>修改</button>
                          <button data-act="complete" onClick={() => triggerLeave(item.id, 'complete')}>完成</button>
                          <button data-act="cancel" className="danger-text" onClick={() => triggerLeave(item.id, 'cancel')}>取消</button>
                        </div>
                      </article>
                    )
                  })}
                </div>
              )}
            </div>
          </section>
        )}

        {/* 所有事项查看 */}
        {activeTab === 'all' && (
          <section className="panel">
            <div className="panel-title-row">
              <h2>全部记录台账</h2>
              <span>共 {allViewTodos.length} 项</span>
            </div>

            <div className="filter-bar">
              <div className="filter-group"><span className="fb-label">筛选</span>
                {['all', 'pending', 'completed', 'cancelled'].map(st => (
                  <button key={st} data-st={st} className={allStatusFilter === st ? 'active' : ''} onClick={() => setAllStatusFilter(st)}>
                    {statusLabel(st)}<b>{st === 'all' ? displayTodos.length : displayTodos.filter(t => t.status === st).length}</b>
                  </button>
                ))}
              </div>
              <div className="sort-group"><span className="fb-label">排序</span>
                <button className={allSortKey === 'created' ? 'active' : ''} onClick={() => setAllSortKey('created')}>创建时间</button>
                <button className={allSortKey === 'completed' ? 'active' : ''} onClick={() => setAllSortKey('completed')}>完成时间</button>
                <button onClick={() => setAllSortDir(d => (d === 'asc' ? 'desc' : 'asc'))}>{allSortDir === 'asc' ? '↑ 升序' : '↓ 降序'}</button>
              </div>
            </div>

            {toolbar}
            {bulkBar}

            {allViewTodos.length === 0 ? (
              <div className="empty">还没有匹配的任何事项，去新增一个吧～</div>
            ) : (
              <div className={`table-wrap ${density}`}>
                <table>
                  <thead>
                    <tr>
                      <th className="th-check">
                        <input
                          type="checkbox"
                          checked={allCurrentSelected(allViewTodos)}
                          onChange={() => toggleSelectAll(allViewTodos)}
                        />
                      </th>
                      <th>序号</th>
                      <th>待办事项</th>
                      <th>关联项目</th>
                      <th>备注</th>
                      <th>状态</th>
                      <th>创建时间</th>
                      <th>完成时间</th>
                      <th>操作</th>
                    </tr>
                  </thead>

                  <tbody>
                    {allViewTodos.map((item, idx) => {
                      // 日程事项：专属表格行
                      if (item.isSchedule) {
                        return (
                          <tr key={item.id} className="schedule-table-row" data-status="schedule">
                            <td className="td-check"></td>
                            <td className="td-no">{pad(idx + 1)}</td>
                            <td className="td-title"><span className="status schedule">日程</span> {item.title}</td>
                            <td>—</td>
                            <td>{item.remark}</td>
                            <td><span className="status schedule">{item.status === 'completed' ? '已完成' : '待开始'}</span></td>
                            <td className="td-time">{item.createdAt}</td>
                            <td className="td-time">{item.completedAt}</td>
                            <td><button className="danger-text" onClick={() => cancelSchedule(item.scheduleId)}>取消</button></td>
                          </tr>
                        )
                      }
                      if (editingInlineId === item.id) {
                        return (
                          <tr key={item.id} className="inline-edit-row">
                            <td colSpan={9}>
                              <div className="inline-edit">
                                <label>事项内容
                                  <input value={inlineTitle} onChange={e => setInlineTitle(e.target.value)} placeholder="事项内容" />
                                </label>
                                <label>备注
                                  <input value={inlineRemark} onChange={e => setInlineRemark(e.target.value)} placeholder="备注" />
                                </label>
                                <label>关联项目
                                  <ProjectSelect value={inlineProjectId} onChange={setInlineProjectId} projects={projectOptions} />
                                </label>
                                <div className="inline-time-row">
                                  <label>创建时间
                                    <input type="datetime-local" value={inlineCreatedAt} onChange={e => setInlineCreatedAt(e.target.value)} />
                                  </label>
                                  <label>完成时间
                                    <input type="datetime-local" value={inlineCompletedAt} onChange={e => setInlineCompletedAt(e.target.value)} />
                                  </label>
                                </div>
                                <div className="inline-actions">
                                  <button className="primary-btn" onClick={saveInlineEdit}>保存</button>
                                  <button onClick={cancelInlineEdit}>取消</button>
                                </div>
                              </div>
                            </td>
                          </tr>
                        )
                      }
                      return (
                        <tr key={item.id} data-status={item.status}>
                          <td className="td-check">
                            <input
                              type="checkbox"
                              className="row-check"
                              checked={selectedIds.includes(item.id)}
                              onChange={() => toggleSelect(item.id)}
                            />
                          </td>
                          <td className="td-no">{pad(idx + 1)}</td>
                          <td className="td-title" title={item.title}>{item.title}</td>
                          <td>
                            {item.projectId && projectMap[item.projectId] ? (
                              <span className="proj-chip" title={projectMap[item.projectId].projectName || ''}>
                                {projectMap[item.projectId].projectNo || '项目'}
                              </span>
                            ) : <span className="muted">—</span>}
                          </td>
                          <td className="td-remark" title={item.remark || ''}>{item.remark || <span className="muted">—</span>}</td>
                          <td>
                            <span className={statusClass(item.status)}>{statusText(item.status)}</span>
                          </td>
                          <td className="td-time">{item.createdAt}</td>
                          <td className="td-time">{item.completedAt || <span className="muted">—</span>}</td>
                          <td>
                            <div className="table-actions">
                              <button onClick={() => startInlineEdit(item.id)}>修改</button>
                              {item.status === 'completed' && (
                                <button onClick={() => restoreTodo(item.id)}>恢复</button>
                              )}
                              {item.status === 'pending' && (
                                <>
                                  <button onClick={() => markTodoComplete(item.id, nowStr())}>完成</button>
                                  <button onClick={() => cancelTodo(item.id)}>取消</button>
                                </>
                              )}
                              {item.status === 'cancelled' && (
                                <button onClick={() => restoreTodo(item.id)}>恢复</button>
                              )}
                              <button className="danger-text" onClick={() => deleteTodo(item.id)}>删除</button>
                            </div>
                          </td>
                        </tr>
                      )
                    })}
                  </tbody>
                </table>
              </div>
            )}
          </section>
        )}

        {/* 日历视图 */}
        {activeTab === 'calendar' && (
          <section className="panel calendar-panel">
            <div className="cal-layout">
            <div className="cal-main">
            <div className="panel-title-row">
              <h2>月度总览</h2>
              <span>搜索可将命中日期高亮</span>
            </div>

            {toolbar}

            <div className="cal-controls">
              <button className="outline-btn" onClick={() => changeMonth(-1)}><Icon name="prev" /> 上月</button>
              <span className="cal-title">{calYear}年{calMonth + 1}月</span>
              <button className="outline-btn" onClick={() => changeMonth(1)}>下月 <Icon name="next" /></button>
              <button className="outline-btn" onClick={goToday}>今天</button>
            </div>

            <div className="cal-legend" aria-label="图例">
              <span className="cal-key"><i className="cal-dot schedule"></i>日程</span>
              <span className="cal-key"><i className="cal-dot pending"></i>待完成</span>
              <span className="cal-key"><i className="cal-dot completed"></i>已完成</span>
              <span className="cal-key"><i className="cal-dot cancelled"></i>已取消</span>
              <span className="cal-scale" aria-label="底色深浅 = 当天事项数">
                <em className="cal-scale-title">事项数</em>
                {[['1', 1], ['2–3', 2], ['4–6', 3], ['7–9', 4], ['10+', 5]].map(([t, h]) => (
                  <span key={h} className="cal-scale-item"><i className="cal-scale-step" data-heat={h} /><b>{t}</b></span>
                ))}
              </span>
              <span className="cal-hint">右上角数字 = 当天全部事项（含日程、已完成、已取消）· 点击日期查看详情</span>
            </div>

            <div className={`cal-grid ${density}`}>
              {WEEKDAYS.map(w => (
                <div className="cal-weekday" key={w}>周{w}</div>
              ))}
              {calCells.map((cell, i) => {
                const col = i % 7
                const above = i >= 7 ? calCells[i - 7] : null
                const left = i % 7 > 0 ? calCells[i - 1] : null
                const below = i + 7 < calCells.length ? calCells[i + 7] : null
                const edgeTop = !!above && !!above.outside !== !!cell.outside
                const edgeLeft = !!left && !!left.outside !== !!cell.outside
                const edgeBottom = !!below && !!below.outside !== !!cell.outside
                if (cell.outside) {
                  return (
                    <div className={'cal-cell outside-cell' + (col >= 5 ? ' weekend' : '') + (edgeTop ? ' edge-top' : '') + (edgeLeft ? ' edge-left' : '') + (edgeBottom ? ' edge-bottom' : '')} key={'o' + cell.date} aria-hidden="true">
                      <div className="cal-cell-head">
                        <span className="cal-day-num">{cell.day}</span>
                        {cell.day === 1 && <span className="cal-month-tag">{Number(cell.date.slice(5, 7))}月</span>}
                      </div>
                    </div>
                  )
                }
                const dayTodos = todosOnDate(cell.date)
                const pendingN = dayTodos.filter(t => t.status === 'pending').length
                const completedN = dayTodos.filter(t => t.status === 'completed').length
                const cancelledN = dayTodos.filter(t => t.status === 'cancelled').length
                const daySch = schedules.filter(s => (s.startTime || '').slice(0, 10) === cell.date)
                const schedN = daySch.length
                const total = dayTodos.length + schedN
                const isToday = cell.date === `${today.getFullYear()}-${pad(today.getMonth() + 1)}-${pad(today.getDate())}`
                const isSearchHit = !!searchQuery.trim() && dayTodos.some(matchesSearch)
                const heat = total === 0 ? 0 : total === 1 ? 1 : total <= 3 ? 2 : total <= 6 ? 3 : total <= 9 ? 4 : 5
                // 舒适模式：直接在格子里列出标题（日程优先，其次待完成，再其次其它），最多 2 条
                const rank = { pending: 0, completed: 1, cancelled: 2 }
                const previews = [
                  ...daySch.map(s => ({ k: 's' + s.id, cls: 'schedule', text: s.title })),
                  ...[...dayTodos].sort((x, y) => rank[x.status] - rank[y.status]).map(t => ({ k: t.id, cls: t.status, text: t.title }))
                ]
                const shown = previews.slice(0, 2)
                const more = previews.length - shown.length
                return (
                  <div
                    className={'cal-cell' + (col >= 5 ? ' weekend' : '') + (edgeTop ? ' edge-top' : '') + (edgeLeft ? ' edge-left' : '') + (edgeBottom ? ' edge-bottom' : '') + (isToday ? ' today-cell' : '') + (selectedCalDate === cell.date ? ' selected-cell' : '') + (isSearchHit ? ' search-hit' : '') + (flashCalDate === cell.date ? ' flash' : '') + (schedN > 0 ? ' has-schedule' : '')}
                    data-heat={heat}
                    key={cell.date}
                    role="button"
                    tabIndex={0}
                    aria-label={`${cell.date}，${total ? `共 ${total} 项` : '无事项'}${isToday ? '，今天' : ''}`}
                    aria-pressed={selectedCalDate === cell.date}
                    onClick={() => setSelectedCalDate(cell.date)}
                    onKeyDown={e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); setSelectedCalDate(cell.date) } }}
                    title={dayTodos.length ? `点击查看 ${cell.date} 共 ${dayTodos.length} 项` : (schedN ? `${cell.date} 有 ${schedN} 个日程` : '当天无事项')}
                  >
                    <div className="cal-cell-head">
                      <span className="cal-day-num">{cell.day}</span>
                      {cell.day === 1 && <span className="cal-month-tag">{Number(cell.date.slice(5, 7))}月</span>}
                      {isToday && <span className="cal-today-tag">今天</span>}
                      {total > 0 && <span className="cal-total">{total}</span>}
                    </div>
                    {total > 0 && (
                      <div className={'cal-count ' + density}>
                        {schedN > 0 && <span className="cal-count-item schedule" title={`日程 ${schedN}`}><i className="cal-dot schedule"></i>{schedN}</span>}
                        {pendingN > 0 && <span className="cal-count-item pending" title={`待完成 ${pendingN}`}><i className="cal-dot pending"></i>{pendingN}</span>}
                        {completedN > 0 && <span className="cal-count-item completed" title={`已完成 ${completedN}`}><i className="cal-dot completed"></i>{completedN}</span>}
                        {cancelledN > 0 && <span className="cal-count-item cancelled" title={`已取消 ${cancelledN}`}><i className="cal-dot cancelled"></i>{cancelledN}</span>}
                      </div>
                    )}
                    {density === 'comfortable' && shown.length > 0 && (
                      <ul className="cal-previews">
                        {shown.map(p => <li key={p.k} className={'cal-prev ' + p.cls} title={p.text}>{p.text}</li>)}
                        {more > 0 && <li className="cal-more">还有 {more} 项</li>}
                      </ul>
                    )}
                  </div>
                )
              })}
            </div>

            {searchQuery.trim() && (
              <div className="cal-search-results">
                <div className="cal-search-head">
                  <h3>搜索结果 ｜ 共 {calSearchResults.length} 项</h3>
                </div>
                {calSearchResults.length === 0 ? (
                  <div className="empty">没有匹配的事项</div>
                ) : (
                  <div className="cal-detail-list">
                    {calSearchResults.map(t => (
                      <div className="cal-detail-row" key={t.id}>
                        <span className={statusClass(t.status)}>{statusText(t.status)}</span>
                        <span className="cal-detail-title" title={t.title} onClick={() => flashToDate(t.createdAt)}>{t.title}</span>
                        {t.remark && <span className="cal-detail-remark">{t.remark}</span>}
                        <span className="cal-detail-time">{t.createdAt}</span>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            )}

            {selectedCalDate && (() => {
              const dateTodos = todosOnDate(selectedCalDate)
              const dateLabel = selectedCalDate.replace(/-/g, '.')
              return (
                <div className="cal-detail">
                  <div className="cal-detail-head">
                    <h3>{dateLabel} ｜ 共 {dateTodos.length} 项</h3>
                    <button className="outline-btn" onClick={() => setSelectedCalDate('')}><Icon name="x" /> 关闭</button>
                  </div>
                  <div className="cal-detail-list">
                    {dateTodos.length === 0 ? (
                      <div className="empty">当天没有事项</div>
                    ) : (
                      dateTodos.map(t => (
                        <div className="cal-detail-row" key={t.id}>
                          <span className={statusClass(t.status)}>{statusText(t.status)}</span>
                          <span
                            className="cal-detail-title"
                            title={t.title}
                            onClick={() => flashToDate(t.createdAt)}
                          >{t.title}</span>
                          {t.remark && <span className="cal-detail-remark">{t.remark}</span>}
                          <span className="cal-detail-time">{t.createdAt}</span>
                        </div>
                      ))
                    )}
                  </div>
                </div>
              )
            })()}

            </div>

            <div className="cal-side">
              <div className="schedule-panel">
                <div className="schedule-head">
                  <h3>日程{selectedCalDate ? ` ｜ ${selectedCalDate.replace(/-/g, '.')}` : ''}</h3>
                  <span>{daySchedules.length} 条</span>
                </div>

                <div className="schedule-form">
                  <label className="is-req">日程标题
                    <input type="text" value={scheduleTitle} onChange={e => setScheduleTitle(e.target.value)} placeholder="如：项目评审会" />
                  </label>
                  <label>开始时间
                    <input type="datetime-local" value={toDateTimeLocal(scheduleStart)} onChange={e => { setScheduleStart(e.target.value); setScheduleStartTouched(true) }} />
                  </label>
                  <label>结束时间
                    <input type="datetime-local" value={toDateTimeLocal(scheduleEnd)} onChange={e => { setScheduleEnd(e.target.value); setScheduleEndTouched(true) }} />
                  </label>
                  <div className="schedule-remind-row">
                    <label>开始前提醒
                      <span className="unit-input"><input type="number" min="0" inputMode="numeric" value={scheduleRemindStart} onChange={e => setScheduleRemindStart(e.target.value)} /><em>分钟</em></span>
                    </label>
                    <label>结束前提醒
                      <span className="unit-input"><input type="number" min="0" inputMode="numeric" value={scheduleRemindEnd} onChange={e => setScheduleRemindEnd(e.target.value)} /><em>分钟</em></span>
                    </label>
                  </div>
                  <button className="primary-btn" onClick={addSchedule}>新增日程</button>
                </div>

                <div className="schedule-list">
                  {!selectedCalDate ? (
                    <div className="empty">点击日历中的日期，查看当天日程</div>
                  ) : daySchedules.length === 0 ? (
                    <div className="empty">当天暂无日程</div>
                  ) : (
                    daySchedules.map(s => (
                      <div className="schedule-item" key={s.id}>
                        <div className="schedule-item-main">
                          <div className="schedule-item-title"><i className="cal-dot schedule"></i>{s.title}</div>
                          <div className="schedule-item-time">{s.startTime} → {s.endTime}</div>
                          <div className="schedule-item-remind">
                            {s.remindBeforeStart > 0 ? `开始前${s.remindBeforeStart}分钟提醒` : ''}
                            {s.remindBeforeStart > 0 && s.remindBeforeEnd > 0 ? ' · ' : ''}
                            {s.remindBeforeEnd > 0 ? `结束前${s.remindBeforeEnd}分钟提醒` : ''}
                          </div>
                        </div>
                        <button className="danger-text schedule-cancel" onClick={() => cancelSchedule(s.id)}>取消日程</button>
                      </div>
                    ))
                  )}
                </div>
              </div>
            </div>
            </div>
          </section>
        )}

        {/* 便签 */}
        {activeTab === 'notes' && (
          <section className="notes-layout">
            <div className="panel note-editor">
              <h2>{editingNoteId ? '编辑便签' : '新增便签'}</h2>
              <textarea value={noteContent} onChange={e => setNoteContent(e.target.value)} placeholder="写点什么吧，例如灵感、计划、提醒、小心情……" />
              <div className="note-actions">
                <button className="primary-btn" onClick={saveNote}>
                  {editingNoteId ? '保存便签' : '新增便签'}
                </button>
                {editingNoteId && (
                  <button onClick={() => { setEditingNoteId(null); setNoteContent('') }}>取消编辑</button>
                )}
              </div>
            </div>

            <div className="panel">
              <div className="panel-title-row">
                <h2>我的便签</h2>
                <span>{notes.length} 条</span>
              </div>

              {notes.length === 0 ? (
                <div className="empty">暂无便签，记录第一条小想法吧～</div>
              ) : (
                <div className="note-list">
                  {notes.map(note => (
                    <article className="note-card" key={note.id}>
                      <p>{note.content}</p>
                      <div className="meta">
                        创建时间：{note.createdAt}
                        {note.updatedAt && ` ｜ 更新时间：${note.updatedAt}`}
                      </div>
                      <div className="card-actions">
                        <button onClick={() => editNote(note)}>编辑</button>
                        <button className="danger-text" onClick={() => deleteNote(note.id)}>删除</button>
                      </div>
                    </article>
                  ))}
                </div>
              )}
            </div>
          </section>
        )}

        {/* 项目记录 */}
        {activeTab === 'projects' && (
          <section className="panel projects-panel">
            <div className="panel-title-row">
              <div>
                <h2>项目记录</h2>
                <p className="panel-sub">导入「受控邮件汇总」类表格即可批量建档；待办可关联到这里的项目</p>
              </div>
              <span>共 {projects.length} 个项目 · {projectCustomers.length} 个客户</span>
            </div>

            <div className="proj-toolbar">
              <label className="search-box">
                <span className="search-ic"><Icon name="search" /></span>
                <input
                  value={projectQuery}
                  onChange={e => setProjectQuery(e.target.value)}
                  placeholder="搜索客户 / 项目号 / 合同号 / 设计文件编号 / 项目名称…"
                />
                {projectQuery && <button className="clear-search" onClick={() => setProjectQuery('')} aria-label="清除搜索"><Icon name="x" /></button>}
              </label>
              <select className="proj-filter" value={projectCustomer} onChange={e => setProjectCustomer(e.target.value)}>
                <option value="all">全部客户（{projectCustomers.length}）</option>
                {projectCustomers.map(c => <option key={c} value={c}>{c}</option>)}
              </select>
              <div className="toolbar-actions">
                <button className="outline-btn" onClick={() => projectFileRef.current && projectFileRef.current.click()}><Icon name="import" /> 导入项目 Excel</button>
                <button className="outline-btn" onClick={exportProjects}><Icon name="export" /> 导出项目 Excel</button>
              </div>
              <input
                ref={projectFileRef}
                type="file"
                accept=".xlsx,.xls"
                style={{ display: 'none' }}
                onChange={handleProjectFile}
              />
            </div>

            <div className="proj-form" ref={projFormRef}>
              <h3>{projectEditingId ? '编辑项目' : '新增项目'}</h3>
              <div className="proj-form-grid">
                {[...PROJECT_FIELDS.filter(f => f.key !== 'remark')].sort((x, y) => PROJ_FORM_ORDER.indexOf(x.key) - PROJ_FORM_ORDER.indexOf(y.key)).map(f => (
                  <label key={f.key} className={f.key === 'projectNo' || f.key === 'projectName' ? 'is-req' : ''}>{f.label}
                    <input
                      type={f.key === 'date' ? 'date' : 'text'}
                      value={projForm[f.key] || ''}
                      onChange={e => {
                        const v = e.target.value
                        setProjForm(s => ({ ...s, [f.key]: v }))
                        if (f.key === 'date') setProjDateTouched(true)
                      }}
                      placeholder={PROJ_PLACEHOLDER[f.key] || ''}
                      title={f.key === 'date' ? '默认跟随今天（每 15 秒刷新一次），手动改过后不再自动覆盖' : undefined}
                    />
                  </label>
                ))}
                <label className="proj-form-wide">备注
                  <input
                    value={projForm.remark || ''}
                    onChange={e => setProjForm(s => ({ ...s, remark: e.target.value }))}
                    placeholder="备注"
                  />
                </label>
              </div>
              <div className="proj-form-actions">
                <button className="primary-btn" onClick={saveProject}>{projectEditingId ? '保存修改' : '新增项目'}</button>
                {projectEditingId && <button onClick={resetProjForm}>取消编辑</button>}
              </div>
            </div>

            {filteredProjects.length === 0 ? (
              <div className="empty">
                {projects.length === 0
                  ? '还没有项目记录 —— 点「导入项目 Excel」选一份表格即可批量建档'
                  : '没有匹配的项目，换个关键词或清空筛选试试'}
              </div>
            ) : (
              <div className="table-wrap compact proj-table">
                <table>
                  <colgroup>
                    <col className="cg-no" />
                    <col className="cg-customer" />
                    <col className="cg-date" />
                    <col className="cg-projectNo" />
                    <col className="cg-contractNo" />
                    <col className="cg-designNo" />
                    <col className="cg-projectName" />
                    <col className="cg-remark" />
                    <col className="cg-count" />
                    <col className="cg-op" />
                  </colgroup>
                  <thead>
                    <tr>
                      <th className="pc-no">序号</th>
                      {PROJECT_FIELDS.map(f => <th key={f.key} className={'pc-' + f.key}>{f.label}</th>)}
                      <th className="pc-count">关联待办</th>
                      <th className="pc-op">操作</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredProjects.map((p, i) => (
                      <tr key={p.id}>
                        <td className="pc-no">{i + 1}</td>
                        {PROJECT_FIELDS.map(f => (
                          <td key={f.key} className={'pc-' + f.key + (f.key === 'projectName' ? ' td-title' : '')} title={p[f.key] || ''}>
                            {p[f.key] || '-'}
                          </td>
                        ))}
                        <td className="pc-count">
                          {projectTodoCount[p.id]
                            ? <span className="proj-count">{projectTodoCount[p.id]}</span>
                            : <span className="muted">0</span>}
                        </td>
                        <td className="pc-op">
                          <div className="table-actions">
                            <button onClick={() => editProject(p)}>修改</button>
                            <button className="danger-text" onClick={() => deleteProject(p.id)}>删除</button>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </section>
        )}

        {/* 数据看板 */}
        {activeTab === 'dashboard' && (
          <section className="panel dash-panel">
            <div className="panel-title-row">
              <div>
                <h2>数据看板</h2>
                <p className="panel-sub">
                  统计范围 {dash.rangeLabel} · {dash.grain === 'day' ? '按天' : '按月'}聚合
                </p>
              </div>
              <div className="dash-range-group">
                <div className="dash-range">
                  {[
                    ['week', '本周'],
                    ['month', '本月'],
                    ['m6', '近 6 月'],
                    ['m12', '近 12 月'],
                    ['custom', '自定义']
                  ].map(([key, label]) => {
                    const active = key === 'm6'
                      ? dashRange === 'months' && dashMonths === 6
                      : key === 'm12'
                        ? dashRange === 'months' && dashMonths === 12
                        : dashRange === key
                    return (
                      <button
                        key={key}
                        className={active ? 'active' : ''}
                        onClick={() => {
                          if (key === 'm6') { setDashRange('months'); setDashMonths(6) }
                          else if (key === 'm12') { setDashRange('months'); setDashMonths(12) }
                          else if (key === 'custom') {
                            setDashRange('custom')
                            if (!dashCustomStart || !dashCustomEnd) {
                              const now = new Date()
                              const first = `${now.getFullYear()}-${pad(now.getMonth() + 1)}-01`
                              setDashCustomStart(first)
                              setDashCustomEnd(todayStr())
                            }
                          } else setDashRange(key)
                        }}
                      >{label}</button>
                    )
                  })}
                </div>
                {dashRange === 'custom' && (
                  <div className="dash-custom">
                    <input type="date" value={dashCustomStart} max={dashCustomEnd || undefined} onChange={e => setDashCustomStart(e.target.value)} />
                    <span>→</span>
                    <input type="date" value={dashCustomEnd} min={dashCustomStart || undefined} onChange={e => setDashCustomEnd(e.target.value)} />
                  </div>
                )}
              </div>
            </div>

            <div className="kpi-row">
              <div className="kpi-card">
                <em>项目 · 期内</em>
                <b>{dash.projIn.length}</b>
                <span>{dash.customers} 个客户</span>
              </div>
              <div className="kpi-card">
                <em>期内新增待办</em>
                <b>{dash.todoIn.length}</b>
                <span>待完成 {dash.pending} 条</span>
              </div>
              <div className="kpi-card">
                <em>期内完成</em>
                <b>{dash.doneIn.length}</b>
                <span>已取消 {dash.canceled} 条</span>
              </div>
              <div className="kpi-card">
                <em>完成率 · 期内</em>
                <b>{dash.todoIn.length ? Math.round((dash.completed / dash.todoIn.length) * 100) : 0}<i>%</i></b>
                <span>{dash.completed} / {dash.todoIn.length} 条已完成</span>
              </div>
              <div className="kpi-card">
                <em>关联项目 · 期内</em>
                <b>{dash.todoIn.length ? Math.round((dash.linked / dash.todoIn.length) * 100) : 0}<i>%</i></b>
                <span>{dash.linked} 条已关联</span>
              </div>
            </div>

            {projects.length === 0 && todos.length === 0 ? (
              <div className="empty">还没有数据 —— 先去「05 项目记录」导入项目，或在「01 待办管理」添加事项</div>
            ) : (
              <div className="chart-grid">
                <div className="chart-card chart-wide">
                  <div className="chart-head">
                    <h3>项目新增趋势</h3>
                    <em>按月 · 面积图</em>
                  </div>
                  {dash.projTrend.some(d => d.value > 0)
                    ? <AreaChart data={dash.projTrend} id="proj" />
                    : <div className="chart-empty">本范围内暂无项目</div>}
                </div>

                <div className="chart-card">
                  <div className="chart-head">
                    <h3>客户项目分布</h3>
                    <em>Top 10 · 条形图</em>
                  </div>
                  {dash.topCustomers.length ? <HBarChart data={dash.topCustomers} /> : <div className="chart-empty">暂无项目数据</div>}
                </div>

                <div className="chart-card chart-wide">
                  <div className="chart-head">
                    <h3>事项动态</h3>
                    <em>按月 · 新增 / 完成 · 柱状图</em>
                  </div>
                  {dash.todoNew.some(v => v > 0) || dash.todoDone.some(v => v > 0)
                    ? <GroupedBarChart
                        labels={dash.months.map(m => m.label)}
                        series={[
                          { name: '新增', values: dash.todoNew, color: 'var(--ark-signal-ink)', cls: 'is-new' },
                          { name: '完成', values: dash.todoDone, color: 'var(--ark-state-ink)', cls: 'is-done' }
                        ]}
                      />
                    : <div className="chart-empty">本范围内暂无事项</div>}
                  <ul className="chart-legend">
                    <li><i className="lg-dot is-new" />新增事项</li>
                    <li><i className="lg-dot is-done" />完成事项</li>
                  </ul>
                </div>

                <div className="chart-card">
                  <div className="chart-head">
                    <h3>待办状态构成</h3>
                    <em>占比</em>
                  </div>
                  <SegmentBar
                    parts={[
                      { label: '已完成', value: dash.completed, cls: 'seg-state' },
                      { label: '待完成', value: dash.pending, cls: 'seg-signal' },
                      { label: '已取消', value: dash.canceled, cls: 'seg-muted' }
                    ]}
                  />
                  <div className="dash-mini">
                    <div className="dash-mini-head">
                      <span>期内待办关联项目</span>
                      <b>{dash.linked} / {dash.todoIn.length}</b>
                    </div>
                    <span className="dash-mini-track">
                      <i style={{ width: (dash.todoIn.length ? Math.round((dash.linked / dash.todoIn.length) * 100) : 0) + '%' }} />
                    </span>
                  </div>
                  <div className="dash-mini">
                    <div className="dash-mini-head">
                      <span>期内完成率</span>
                      <b>{dash.todoIn.length ? Math.round((dash.completed / dash.todoIn.length) * 100) : 0}%</b>
                    </div>
                    <span className="dash-mini-track">
                      <i style={{ width: (dash.todoIn.length ? Math.round((dash.completed / dash.todoIn.length) * 100) : 0) + '%' }} />
                    </span>
                  </div>
                </div>
              </div>
            )}
          </section>
        )}

        {/* 风格切换（07 家族） */}
        {activeTab === 'theme' && (
          <section className="panel theme-panel">
            <div className="panel-title-row">
              <h2>家族风格</h2>
              <span>5 套风格 · 选择后立即生效并记住</span>
            </div>
            <div className="theme-grid">
              {ARK_THEMES.map((t, i) => (
                <button
                  key={t.value}
                  type="button"
                  className={theme === t.value ? 'theme-card active' : 'theme-card'}
                  aria-pressed={theme === t.value}
                  onClick={() => setTheme(t.value)}
                >
                  <span className="theme-card-idx">{pad(i + 1)}</span>
                  <span className="theme-card-name">{t.name}</span>
                  <span className="theme-card-latin">{t.latin}</span>
                  <span className="theme-card-desc">{t.desc}</span>
                  <span className="theme-swatch" aria-hidden="true">
                    {(t.value === 'custom'
                      ? [custom.ink, custom.paper, custom.signal]
                      : t.swatch
                    ).map((c, k) => (
                      <i key={k} style={{ background: c }} />
                    ))}
                  </span>
                  <span className="theme-card-state">{theme === t.value ? '使用中' : '切换'}</span>
                </button>
              ))}
            </div>

            {theme === 'custom' && (
              <div className="custom-editor">
                <div className="custom-sec">
                  <h3 className="custom-sec-title">配色</h3>
                  <div className="custom-grid">
                    <ColorRow
                      label="主色 · 文字 / 线条"
                      value={custom.ink}
                      onChange={v => setCustom(c => ({ ...c, ink: v, line: c.line === c.ink ? v : c.line }))}
                    />
                    <ColorRow
                      label="底色 · 页面背景"
                      value={custom.paper}
                      onChange={v => setCustom(c => ({ ...c, paper: v }))}
                    />
                    <ColorRow
                      label="强调色 · 信号"
                      value={custom.signal}
                      onChange={v => setCustom(c => ({ ...c, signal: v, glow: c.glow === c.signal ? v : c.glow }))}
                    />
                    <ColorRow
                      label="完成色 · 状态"
                      value={custom.state}
                      onChange={v => setCustom(c => ({ ...c, state: v }))}
                    />
                    <ColorRow
                      label="背景线条 · 底纹线色"
                      value={custom.line || custom.ink}
                      onChange={v => setCustom(c => ({ ...c, line: v }))}
                    />
                    <ColorRow
                      label="流云辉光 · 动效光色"
                      value={custom.glow || custom.signal}
                      onChange={v => setCustom(c => ({ ...c, glow: v }))}
                    />
                  </div>
                  <p className="custom-hint">
                    「背景线条」默认跟随主色、「流云辉光」默认跟随强调色；单独改过之后就不再联动。
                  </p>
                </div>

                <div className="custom-sec">
                  <h3 className="custom-sec-title">维度组合</h3>
                  <div className="custom-grid">
                    <label className="custom-field">
                      <span>背景美术</span>
                      <select value={custom.bg} onChange={e => setCustom(c => ({ ...c, bg: e.target.value }))}>
                        {BG_OPTIONS.map(o => (
                          <option key={o.value} value={o.value}>{o.name}</option>
                        ))}
                      </select>
                    </label>
                    <label className="custom-field">
                      <span>环境动效</span>
                      <select value={custom.fx} onChange={e => setCustom(c => ({ ...c, fx: e.target.value }))}>
                        {FX_OPTIONS.map(o => (
                          <option key={o.value} value={o.value}>{o.name}</option>
                        ))}
                      </select>
                    </label>
                    <label className="custom-field">
                      <span>形态语言</span>
                      <select value={custom.shape} onChange={e => setCustom(c => ({ ...c, shape: e.target.value }))}>
                        {SHAPE_OPTIONS.map(o => (
                          <option key={o.value} value={o.value}>{o.name}</option>
                        ))}
                      </select>
                    </label>
                    <label className="custom-field">
                      <span>正文字体</span>
                      <select
                        value={custom.fontBody}
                        onChange={e => setCustom(c => ({ ...c, fontBody: e.target.value }))}
                      >
                        {FONT_LIST.map(o => (
                          <option key={o.value} value={o.value} style={{ fontFamily: o.css }}>{o.name}</option>
                        ))}
                      </select>
                    </label>
                    <label className="custom-field">
                      <span>标题字体</span>
                      <select
                        value={custom.fontTitle}
                        onChange={e => setCustom(c => ({ ...c, fontTitle: e.target.value }))}
                      >
                        {FONT_LIST.map(o => (
                          <option key={o.value} value={o.value} style={{ fontFamily: o.css }}>{o.name}</option>
                        ))}
                      </select>
                    </label>
                  </div>

                  {custom.bg === 'custom' && (
                    <div className="svg-import">
                      <div className="svg-import-row">
                        <input
                          ref={svgFileRef}
                          type="file"
                          accept=".svg,image/svg+xml"
                          className="svg-file-input"
                          onChange={handleSvgFile}
                        />
                        <button
                          type="button"
                          className="btn"
                          onClick={() => svgFileRef.current && svgFileRef.current.click()}
                        >
                          选择 SVG 文件…
                        </button>
                        {custom.bgCode && (
                          <button
                            type="button"
                            className="btn btn-danger"
                            onClick={() => setCustom(c => ({ ...c, bgCode: '' }))}
                          >
                            清除图案
                          </button>
                        )}
                      </div>
                      <textarea
                        placeholder="或者把 <svg> … </svg> 代码直接粘到这里"
                        value={custom.bgCode}
                        spellCheck={false}
                        onChange={e => setCustom(c => ({ ...c, bgCode: e.target.value }))}
                      />
                      <label className="custom-field">
                        <span>排列方式</span>
                        <select
                          value={custom.bgFit || 'tile'}
                          onChange={e => setCustom(c => ({ ...c, bgFit: e.target.value }))}
                        >
                          {BG_FIT_OPTIONS.map(o => (
                            <option key={o.value} value={o.value}>{o.name}</option>
                          ))}
                        </select>
                      </label>
                      <label className="custom-field">
                        <span>
                          图案{custom.bgFit === 'tile' ? '间距' : '尺寸'} · {custom.bgTile || 420}px
                          {custom.bgFit === 'tile' ? '（越小越密）' : '（仅平铺/居中生效）'}
                        </span>
                        <input
                          type="range"
                          min="120"
                          max="1200"
                          step="20"
                          value={custom.bgTile || 420}
                          onChange={e => setCustom(c => ({ ...c, bgTile: Number(e.target.value) }))}
                        />
                      </label>
                      <label className="custom-field">
                        <span>图案浓度 · {custom.bgOpacity ?? 100}%</span>
                        <input
                          type="range"
                          min="5"
                          max="100"
                          step="5"
                          value={custom.bgOpacity ?? 100}
                          onChange={e => setCustom(c => ({ ...c, bgOpacity: Number(e.target.value) }))}
                        />
                      </label>
                      <p className={'svg-import-status ' + svgStatus.cls}>{svgStatus.text}</p>
                    </div>
                  )}

                  {custom.fx === 'cloud' && (
                    <label className="custom-field cloud-speed">
                      <span>
                        流云速度 · {(custom.cloudSpeed || 1).toFixed(1)}×
                        {' '}（越大漂移越快，单程约{' '}
                        {Math.round(16 / (custom.cloudSpeed || 1))}–{Math.round(21 / (custom.cloudSpeed || 1))} 秒）
                      </span>
                      <input
                        type="range"
                        min="0.3"
                        max="3"
                        step="0.1"
                        value={custom.cloudSpeed || 1}
                        onChange={e => setCustom(c => ({ ...c, cloudSpeed: Number(e.target.value) }))}
                      />
                    </label>
                  )}
                </div>

                <div className="custom-sec">
                  <h3 className="custom-sec-title">我的皮肤</h3>
                  <div className="skin-save">
                    <input
                      className="skin-name-input"
                      placeholder="给这套皮肤起个名字…"
                      value={skinName}
                      maxLength={24}
                      onChange={e => setSkinName(e.target.value)}
                      onKeyDown={e => {
                        if (e.key === 'Enter') saveSkin()
                      }}
                    />
                    <button type="button" className="btn-primary" onClick={saveSkin}>
                      保存当前
                    </button>
                    <button type="button" className="btn" onClick={() => setCustom(DEFAULT_CUSTOM)}>
                      恢复默认
                    </button>
                  </div>
                  {skins.length === 0 ? (
                    <p className="skin-empty">还没有保存的皮肤 —— 调好之后点「保存当前」即可存下来，可以存多套。</p>
                  ) : (
                    <ul className="skin-list">
                      {skins.map(s => (
                        <li key={s.id} className="skin-item">
                          <span className="skin-swatch" aria-hidden="true">
                            {[s.config.ink, s.config.paper, s.config.signal].map((c, k) => (
                              <i key={k} style={{ background: c }} />
                            ))}
                          </span>
                          <span className="skin-item-name">{s.name}</span>
                          <button type="button" className="btn" onClick={() => loadSkin(s)}>载入</button>
                          <button type="button" className="btn btn-danger" onClick={() => deleteSkin(s.id)}>删除</button>
                        </li>
                      ))}
                    </ul>
                  )}
                </div>
              </div>
            )}
          </section>
        )}
      </main>
    </div>
  )
}

export default App
