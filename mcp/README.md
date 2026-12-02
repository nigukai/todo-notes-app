# L2 · MCP 服务（让 AI 直接操作待办）

这个目录里是一个 **MCP 服务**：把「待办管理与便签」的本地 HTTP 接口（L1）包装成 14 个工具，
让 AI 助手可以直接查/加/改你的待办、项目、日程，而不用截图点鼠标。

## 前提

应用（exe）**正在运行**。它在启动时会自动开一个本地接口：

```
http://127.0.0.1:7788          ← 只监听本机回环，外部访问不到
%APPDATA%\todo-notes-app\api.token   ← 访问令牌（首次启动自动生成）
%APPDATA%\todo-notes-app\api.json    ← {"enabled": true, "port": 7788}
```

## 注册到 Hermes（一次性）

```bash
hermes mcp add todo-notes -- node "C:\Users\Administrator\Desktop\待办\exe\mcp\server.js"
```

或者手工写进 `%LOCALAPPDATA%\hermes\config.yaml`：

```yaml
mcp_servers:
  todo-notes:
    command: node
    args: ["C:/Users/Administrator/Desktop/待办/exe/mcp/server.js"]
```

注册后在 Hermes 里执行 `hermes mcp list` 应该能看到 `todo-notes`，工具名形如
`mcp__todo-notes__todo_list`。

> 服务会自己去读 `api.json` / `api.token`，**不需要把端口或 token 写进配置**。
> 想换端口：改 `api.json` 里的 `port`；想换令牌：删掉 `api.token` 重启应用。

## 提供的工具（14 个）

| 工具 | 作用 | 必填参数 |
|---|---|---|
| `app_health` | 应用状态、条数、数据文件路径 | — |
| `todo_list` | 查事项（可按状态/关键词/项目过滤） | — |
| `todo_add` | 新增事项 | `title` |
| `todo_update` | 改事项字段 | `id` |
| `todo_complete` / `todo_cancel` | 标记完成 / 取消 | `id` |
| `todo_delete` | 彻底删除 | `id`, `confirm: true` |
| `project_list` | 查项目（含关联待办数） | — |
| `project_add` | 新增项目 | — |
| `project_link` | 把事项关联到项目 | `todoId`, `projectId` |
| `schedule_list` | 列日程 | — |
| `schedule_add` | 新增日程 | `title`, `startTime` |
| `dashboard_query` | 看板聚合（week/month/months/custom） | — |
| `data_backup` | 立刻做一份数据快照 | — |

**写入会立刻反映到界面**（主进程写入后广播，界面自动刷新，不需要重开）。

## 手工试跑（调试用）

```bash
echo '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{}}}' | node mcp/server.js
echo '{"jsonrpc":"2.0","id":2,"method":"tools/list"}' | node mcp/server.js
```

也可以直接用 HTTP 接口（不经过 MCP）：

```bash
TOKEN=$(cat "%APPDATA%\todo-notes-app\api.token")
curl -s -H "X-Api-Token: %TOKEN%" http://127.0.0.1:7788/api/health
curl -s -H "X-Api-Token: %TOKEN%" "http://127.0.0.1:7788/api/todos?status=pending&limit=5"
```

⚠️ **发送中文请注意编码**：Windows 上用 `curl -d '{"title":"中文"}'` 会按 GBK 发送，
接口会返回「请求体不是合法的 UTF-8」。正确做法：

```bash
# 先把 JSON 写进 UTF-8 文件
python -c "import json;json.dump({'title':'中文标题'},open('body.json','w',encoding='utf-8'),ensure_ascii=False)"
curl -s -X POST http://127.0.0.1:7788/api/todos \
     -H "X-Api-Token: %TOKEN%" -H "Content-Type: application/json" \
     --data-binary @body.json
```

## 关闭接口

把 `%APPDATA%\todo-notes-app\api.json` 里的 `"enabled"` 改成 `false`，重启应用即可。
（MCP 服务本身不启动就完全不占资源，注册不等于常驻。）
