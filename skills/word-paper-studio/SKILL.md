---
name: word-paper-studio
description: 在 Antigravity 侧边栏打开、阅读并与用户交互式修改本地 Word (.docx) 论文。支持在主对话渲染可点击文档卡片（点击即在侧边栏打开）、按段落精准定位、直接替换或写入 Word 原生修订痕迹 (Track Changes) 与原生批注 (Comments)、以及自动备份回滚。
---

# Word 论文伴侣协作规范

当用户要求打开、列出、预览、润色、降重、审阅或修改本地 Word (`.docx`) 论文时，优先使用 `word-paper-studio` 插件提供的 MCP 工具完成端到端交互。

## 标准改论文工作流

1. **主对话可点击文档卡片（点一下直开侧边栏）**：
   - 当你在主对话中向用户展示、检索到、列出多个或刚保存/生成本地 `.docx` 文件时，调用 `show_word_card(path=...)` 或 `show_word_card(paths=[...])`（也可直接传目录路径自动列出该目录下所有 `.docx`）。
   - 用户在主对话里点击任意文档卡片即可直接在侧边栏打开（侧边栏已开时零延迟秒切；未开时会自动发送 `[Word侧边栏打开]` 消息）。
2. **在侧边栏打开并刷新**：
   - 收到 `[Word侧边栏打开]` 唤起消息、或用户发来 `.docx` 路径希望打开预览时，直接调用 `open_word_doc(path=..., highlight_paragraphs=...)` 在右侧辅助边栏打开交互视图。
3. **按需精准读取（节省上下文）**：
   - 如需阅读更多段落，使用 `read_word_paragraphs(path=..., start_index=..., end_index=...)` 分段读取，或用 `search_word_doc` 快速定位关键词所在段落号 `#para_index`。
4. **双模式无损写回**：
   - 修改正文段落：调用 `edit_word_paragraphs(path=..., edits=[{"para_index": ..., "new_text": ..., "comment": "..."}], mode="auto", summary=...)`。
     - 默认传 `mode="auto"`，自动遵循用户在侧边栏切换的模式（`track_changes` Word 原生修订痕迹 或 `replace` 直接替换原文）；若用户明确指定某种模式，则传对应值。
     - 可在同一项 `edit` 中同时填写 `comment`，在修改正文的同时写入一条 Word 原生批注说明修改理由。
   - 仅写审稿建议不改正文：调用 `add_word_comments(path=..., comments=[{"para_index": ..., "text": "..."}])`。
   - 删除已处理批注：调用 `delete_word_comments(path=..., comment_ids=[...])`、`para_indices=[...]` 或 `delete_all=True`。
   - 新增段落：调用 `insert_word_paragraph`。
   - 修改表格：调用 `edit_word_table_cell`。
5. **每次写入后刷新侧边栏高亮**：
   - 每次写入（修改段落、写入批注、插入段落、回滚快照）成功后，**立刻调用 `open_word_doc(path=..., highlight_paragraphs=[...], status_note="...")`**，让侧边栏自动刷新并滚动高亮刚修改的段落。
6. **格式与安全保护**：
   - 如遇文件正被 Microsoft Word / WPS 占用锁定导致的写入错误，提示用户在 Word 中先关闭该文件再重试。
   - 每次写入前后端均会自动留存备份快照，用户随时可在侧边栏历史面板或通过 `restore_word_backup` 一键回滚。
