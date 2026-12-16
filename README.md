<p align="center">
  <img src="assets/logo.svg" width="96" height="96" alt="Word Paper Studio Logo" />
</p>

<h1 align="center">Word 论文伴侣 (Antigravity Word Paper Studio)</h1>

<p align="center">
  <strong>在 Google Antigravity 侧边栏直接打开本地 Word (<code>.docx</code>) 论文，图文表高清预览 + 选段一键互动改写 + 原生修订痕迹与批注无损写回</strong>
</p>

<p align="center">
  <a href="#快速安装">快速安装</a> •
  <a href="#核心特性">核心特性</a> •
  <a href="#使用指南">使用指南</a> •
  <a href="#工具清单">MCP 工具清单</a> •
  <a href="#常见问题">常见问题</a>
</p>

---

## 为什么做这个插件？

在 **Antigravity** 中用 AI 润色、降重或审阅学术论文时，默认文件查看器无法预览二进制 `.docx`（点击只会提示“此文件类型不支持预览”），反复在 Word 与聊天框之间复制粘贴效率低，且直接转 Markdown 改写极易破坏论文原有的**排版样式、公式、插图、三线表与交叉引用**。

**Word Paper Studio** 基于 Antigravity 原生 **MCP Apps** 协议开发，把一个专为学术论文打造的沉浸式审阅与交互编辑面板直接嵌入 Antigravity 右侧辅助侧边栏（`aux_pane`）和主对话中，实现 **“看论文 → 选段落 → AI 改写 → 侧边栏实时刷新 → 回 Word 逐条审阅修订”** 的完整闭环。

---

## 核心特性

### 1. 侧边栏高保真论文预览（图文表全支持）
- **结构化渲染**：自动解析章节大纲目录（H1–H4 一键跳转）、段落编号（`#0`, `#1`, …）、中英文字数统计、列表、对齐方式与三线表/实验数据表。
- **嵌入图片高清渲染**：支持正文段落与表格单元格内的嵌入插图（PNG / JPEG / WebP / GIF / TIFF / SVG 及 Windows EMF / WMF 矢量图），采用视口懒加载与智能 WebP 压缩，**点击任意插图可弹出高清灯箱（最高 1800px）自由缩放查看细节**。
- **主题自适应**：自动跟随 Antigravity 亮色 / 暗色主题，论文插图统一采用柔和白底保护，暗色模式下透明底黑字曲线图依然清晰锐利。

### 2. 主对话文档卡片，一点即开侧边栏
- 对话中提及、列出或 AI 刚改完 `.docx` 论文时，主对话自动渲染精致的 **可点击 Word 文档卡片**（附带字数、段落数、修订数、批注数与修改定位）。
- **零消息无缝预览**：侧边栏已开启时点击卡片 **< 1 秒零 Token 消耗直切文档**；侧边栏未开启时自动锁定为默认文档并在卡片内**原地展开速览**，绝不向对话发送多余文字。

### 3. 选段 / 划词一键联动 AI 改论文
- 支持单击复选框选段、`Shift` 连选多段、鼠标划选局部词句或选中整个表格。
- 底部自动弹出交互操作台：
  - **📎 附加到对话**（`updateModelContext`）：将选中段落原文、精确段落编号与写回模式挂到输入框上下文胶囊，方便继续输入复杂要求。
  - **一键快捷指令**：`✨ 学术润色`、`📉 降重改写`、`🔍 逻辑语法审查`、`💬 写入批注建议` 以及自定义修改指令输入框。
- **双击任意段落**可直接在侧边栏手动微调错别字并写回 `.docx`。

### 4. 双模式无损写回 + 自动备份防丢稿
- **Word 原生修订痕迹模式（`track_changes`，推荐）**：基于中英文智能词/字级 Diff 直接生成符合 OOXML 标准的 `<w:del>` 与 `<w:ins>` 修订节点并保留原 `<w:rPr>` 格式。拿回 Microsoft Word / WPS 打开时，AI 的每一处增删改都是可逐条审阅的真实修订痕迹；同时支持在侧边栏直接逐段 **「✓ 接受 / ✕ 拒绝」**。
- **直接替换模式（`replace`）**：保留段落样式与首段字体格式直接更新正文，并在侧边栏提供本次修改的红绿 Diff 对比。
- **Word 原生批注（`word/comments.xml`）**：完整支持写入与无损删除符合 OOXML 规范的原生批注（同步清理正文锚点与 Office 365 扩展批注表），侧边栏可逐条删除、按段清空或二次确认一键清空全文批注。
- **自动历史快照**：每次写入前自动备份原文件（最多保留 30 个快照），侧边栏点击 **🕘** 随时一键回滚到任意历史版本。

---

## 快速安装

> **环境要求**：Python 3.10+ 或 [uv](https://docs.astral.sh/uv/)（推荐，无需 Node.js，插件已内置打包好的 `@modelcontextprotocol/ext-apps` 单文件 SDK）。

### Windows (PowerShell 一键安装)

```powershell
irm https://raw.githubusercontent.com/Shiro-Shi-Hao/antigravity-word-paper-studio/main/install.ps1 | iex
```

### macOS / Linux (一键安装)

```bash
curl -fsSL https://raw.githubusercontent.com/Shiro-Shi-Hao/antigravity-word-paper-studio/main/install.sh | bash
```

### 手动安装（开发者）

```bash
git clone https://github.com/Shiro-Shi-Hao/antigravity-word-paper-studio.git
cd antigravity-word-paper-studio
# Windows
.\install.ps1
# macOS / Linux
bash install.sh
```

安装完成后插件位于 `~/.gemini/config/plugins/word-paper-studio/`。如果 Antigravity 已经打开，请在 **MCP Servers** 设置中刷新或重启一次客户端。

---

## 使用指南

1. **打开侧边栏**：在 Antigravity 对话右侧辅助侧边栏点击 **`+`**，选择 **「Word 论文」**（也可从左侧全局导航栏全屏打开，或直接把 `.docx` 路径发给 AI）。
2. **加载论文**：点击顶栏文件名胶囊，通过内置文件夹浏览器（含桌面 / 文档 / 下载快捷入口和最近打开记录）或直接粘贴路径打开 `.docx`。
3. **选择写回模式**：在顶栏一键切换 **「修订痕迹」** 或 **「直接替换」**，AI 修改时会自动遵循你的选择。
4. **选段互动修改**：勾选段落或划词 → 点「学术润色 / 降重改写 / 附加到对话 / 输入自定义指令」→ AI 写回后侧边栏自动刷新并高亮修改段落。

---

## 工具清单

插件注册了 `word-paper-studio_word_studio` MCP 服务，包含 10 个模型可见工具与 10 个仅 UI 内部调用的 App-only 工具（不占用对话上下文）：

| 工具名 | 作用 |
| :--- | :--- |
| `open_word_doc` | 在右侧侧边栏打开 / 刷新 `.docx` 并高亮指定段落 |
| `show_word_card` | 在主对话渲染可点击 Word 文档卡片（支持单文件、多文件或目录扫描） |
| `read_word_paragraphs` | 按段落范围精准读取正文、样式、批注与修订状态（节省上下文 Token） |
| `search_word_doc` | 按关键词检索段落与表格单元格 |
| `edit_word_paragraphs` | 批量无损修改段落（支持 `track_changes` / `replace` 及同步写批注，自动附带主对话卡片） |
| `add_word_comments` | 批量写入符合 OOXML 标准的 Word 原生批注 |
| `delete_word_comments` | 无损删除指定 ID、指定段落或全文 Word 原生批注（自动留快照） |
| `insert_word_paragraph` | 在指定段落前/后插入继承样式的新段落 |
| `edit_word_table_cell` | 修改指定表格单元格文本并保留原有格式 |
| `restore_word_backup` | 回滚文档到任意历史自动备份快照 |

---

## 项目结构

```text
antigravity-word-paper-studio/
├── plugin.json                   # Antigravity 插件清单
├── mcp_config.example.json       # MCP Server 配置示例
├── requirements.txt              # Python 依赖 (mcp, python-docx, lxml, pillow)
├── install.ps1 / install.sh      # 跨平台一键安装脚本
├── assets/logo.svg               # 插件图标
├── server/
│   ├── main.py                   # MCP App Server（工具、UI 资源与跨视图心跳总线）
│   └── docx_engine.py            # .docx 解析、OOXML 修订痕迹/批注无损写回、图片提取与备份引擎
├── ui/
│   ├── app.html                  # 侧边栏交互主界面（含懒加载图片与高清灯箱）
│   ├── card.html                 # 主对话内联可点击文档卡片
│   └── app-with-deps.js          # 内联的 @modelcontextprotocol/ext-apps SDK
├── rules/AGENTS.md               # 插件内置 Agent 协作规则
└── skills/word-paper-studio/SKILL.md
```

---

## 常见问题

- **写入时提示“文件正被 Word/WPS 占用锁定”？**  
  Windows 下 Microsoft Word / WPS 打开 `.docx` 时会独占文件锁。先在 Word 中关闭该文档即可正常写回；写回完成后再回 Word 打开审阅修订痕迹。
- **为什么仅支持 `.docx`？**  
  旧版 `.doc` 为二进制 OLE 格式，请在 Word 中选择「另存为 `.docx`」后再打开。
- **修改会破坏公式或排版吗？**  
  后端直接操作 OOXML 节点，保留段落样式（`<w:pPr>`）、首段 run 字体样式（`<w:rPr>`）、图片与公式节点，且每次写入前都会自动留存完整 `.docx` 快照，随时可一键恢复。

---

## 致谢与协议

- 前端通信桥接基于官方 [`@modelcontextprotocol/ext-apps`](https://github.com/modelcontextprotocol/ext-apps)（SEP-1865）。
- 本项目基于 [MIT License](LICENSE) 开源，欢迎提 Issue / PR 共同完善科研写作体验！
