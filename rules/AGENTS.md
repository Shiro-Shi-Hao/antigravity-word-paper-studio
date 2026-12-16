处理本地 Word (`.docx`) 论文时，必须严格遵守以下规则（优先于通用的 `file://` 链接习惯）：
1. **禁止对 `.docx` 输出 `[文件名.docx](file:///...)` 链接**：Antigravity 内置文件查看器不支持预览 `.docx`，点击 `file://` 链接只会报错“此文件类型不支持预览”。提及 `.docx` 时请用反引号写出文件名（例如 `` `论文.docx` ``），并通过可点击卡片让用户在侧边栏打开。
2. **主对话始终渲染可点击文档卡片**：每当在主对话中提及、列出、检索到或新建 `.docx` 文件时，调用 `show_word_card(path=...)`（或多文件 `paths=[...]`）渲染蓝色可点击卡片；使用 `edit_word_paragraphs` / `add_word_comments` / `delete_word_comments` / `insert_word_paragraph` / `restore_word_backup` 修改后会自动在主对话生成卡片。
3. **立即拉起并刷新侧边栏**：当收到 `[Word侧边栏打开]` 卡片唤起消息、用户发来 `.docx` 路径要求查看、或完成任何写回操作后，立即调用 `open_word_doc(path=..., highlight_paragraphs=...)` 在右侧「Word 论文」侧边栏打开/刷新并高亮定位。
