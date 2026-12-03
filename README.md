# 待办管理与便签

一个 Windows 便携版（单 exe）的本地待办 / 便签 / 日程 / 项目记录 / 数据看板工具。
界面是一套工业信息系统风格的深色外壳 + 可换的四套视觉家族，数据全部保存在本机，不联网。

> 📖 **接手前请先读 [`交接文档.md`](交接文档.md)** —— 架构地图、数据模型、设计系统、已知问题、踩过的坑、协作流程与自检清单，都写在里面。

## 功能

| 栏目 | 内容 |
|---|---|
| 01 待办管理 | 新增 / 内联编辑 / 完成 / 取消，批量操作，Excel 导入导出，可按项目关联 |
| 02 所有事项查看 | 全量台账，状态筛选与时间排序 |
| 03 日历视图 | 月历 + 事项热力 + 日程面板，日程到期走 Windows 系统通知 |
| 04 便签 | 轻量文本便签 |
| 05 项目记录 | 从「受控邮件汇总」类表格批量导入项目（客户 / 日期 / 项目号 / 合同号 / 设计文件编号 / 项目名称 / 备注），支持搜索、客户筛选、导出 |
| 06 数据看板 | 本周 / 本月 / 近 6 月 / 近 12 月 / 自定义范围；面积图、柱状图、条形图、状态占比 |
| 07 风格切换 | 四套视觉家族 + 自定义配色 / 底纹 / 动效 / 字体，支持导入 SVG 图案与保存皮肤 |

## 本地接口 & AI 工具

- 应用从 **v2.5.0** 起内置本地接口：`127.0.0.1:7788`（开关与端口见数据目录的 `api.json`，令牌见 `api.token`）
- 希望 AI 直接读写待办？用配套的独立项目 **[todo-notes-mcp](https://github.com/nigukai/todo-notes-mcp)**（MCP 服务 + 一键安装器）
- 接口参考见该仓库的 `docs/api.md`

## 技术栈

- Electron 31 + React 19 + Vite 7
- 业务代码集中在 `src/App.jsx`，样式集中在 `src/style.css`
- 表格导入导出用 `xlsx`
- 数据存储：localStorage → `%APPDATA%\todo-notes-app\Local Storage\leveldb\`

## 开发

```bash
npm install
npm run dev          # 网页端预览 http://localhost:5173
npm run electron:dev # 用 Electron 打开（需先构建 dist）
```

## 打包

```bash
npm run electron:build   # vite build + electron-builder（portable 单文件 exe）
```

产物输出到 `release/`，版本历史记录见 `release/更新记录.md`，成品 exe 见本仓库的 **Releases**。

## 数据位置

```
旧版：%APPDATA%\todo-notes-app\Local Storage\leveldb\
新版：%APPDATA%\todo-notes-app\date.json
```

升级 / 回滚不会影响数据；换电脑时需要连同该目录一起拷贝。
