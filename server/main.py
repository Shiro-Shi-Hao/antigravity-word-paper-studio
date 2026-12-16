"""Word 论文伴侣 MCP App Server：提供侧边栏 UI 资源与无损 Word 论文读写工具。"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
from pathlib import Path
from typing import Any

import mcp.types as types
from mcp.server.mcpserver import MCPServer

# 确保可导入同目录下的 docx_engine
SERVER_DIR = Path(__file__).resolve().parent
PLUGIN_ROOT = SERVER_DIR.parent
UI_DIR = PLUGIN_ROOT / "ui"
if str(SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(SERVER_DIR))

from docx_engine import WordStudioEngine  # noqa: E402

APP_URI = "ui://word-paper-studio/app-v140.html"
CARD_URI = "ui://word-paper-studio/card-v141.html"

PANE_META = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {"type": "aux_pane", "title": "Word 论文"},
            {"type": "global", "title": "Word 论文"},
        ]
    },
}

CARD_META = {
    "ui": {"resourceUri": CARD_URI},
}

APP_ONLY_META = {
    "ui": {"visibility": ["app"]},
}


def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Word Paper Studio MCP Server")
    parser.add_argument(
        "--data-dir",
        default=str(PLUGIN_ROOT / "data"),
        help="持久化状态与自动备份目录",
    )
    return parser.parse_args()


def _transform_sdk_for_inline(sdk_js: str) -> str:
    """将 app-with-deps.js 末尾的 ESM export{...} 转换为挂载到 window.__MCP_APPS__，用于纯内联无外部请求加载。"""
    m = re.search(r"export\s*\{([^}]+)\}\s*;?\s*$", sdk_js)
    if not m:
        raise RuntimeError("无法识别 app-with-deps.js 末尾 export 语句")
    pairs: list[str] = []
    for item in m.group(1).split(","):
        item = item.strip()
        if not item:
            continue
        if " as " in item:
            local_name, export_name = [p.strip() for p in item.split(" as ", 1)]
            pairs.append(f'"{export_name}":{local_name}')
        else:
            pairs.append(f'"{item}":{item}')
    replacement = "window.__MCP_APPS__={" + ",".join(pairs) + "};"
    return sdk_js[: m.start()] + replacement


_SDK_CACHE: str | None = None


def _build_inline_html(filename: str, env_var: str = "") -> str:
    """动态组装单文件 HTML（读取指定模板并内联 app-with-deps.js）。"""
    global _SDK_CACHE
    override = os.environ.get(env_var) if env_var else ""
    html_path = Path(override or (UI_DIR / filename))
    sdk_path = UI_DIR / "app-with-deps.js"

    html = html_path.read_text(encoding="utf-8")
    if _SDK_CACHE is None:
        raw_sdk = sdk_path.read_text(encoding="utf-8")
        _SDK_CACHE = _transform_sdk_for_inline(raw_sdk)
    return html.replace("/*__MCP_EXT_APPS_SDK__*/", _SDK_CACHE, 1)


def _build_app_html() -> str:
    return _build_inline_html("app.html", "WORD_STUDIO_APP_HTML")


def _build_card_html() -> str:
    return _build_inline_html("card.html", "WORD_STUDIO_CARD_HTML")


def _ok_result(text: str, data: dict[str, Any]) -> types.CallToolResult:
    return types.CallToolResult(
        content=[types.TextContent(type="text", text=text)],
        structured_content=data,
    )


def _err_result(message: str) -> types.CallToolResult:
    return types.CallToolResult(
        content=[types.TextContent(type="text", text=f"错误：{message}")],
        structured_content={"error": message},
        is_error=True,
    )


def create_server(data_dir: str) -> MCPServer:
    engine = WordStudioEngine(data_dir=data_dir)
    mcp = MCPServer("word-paper-studio")

    # 跨视图（主对话卡片 <-> 侧边栏）零延迟同步总线
    pane_bus: dict[str, Any] = {
        "lastHeartbeat": 0.0,
        "activePath": "",
        "requestSeq": 0,
        "requestedPath": "",
        "requestedHighlights": [],
        "requestedNote": "",
    }

    @mcp.resource(
        APP_URI,
        name="Word 论文侧边栏应用",
        description="交互式 Word (.docx) 论文阅读、选段对话联动与双模式修订视图",
        mime_type="text/html;profile=mcp-app",
        meta={"ui": {"prefersBorder": False}},
    )
    def app_html_resource() -> str:
        return _build_app_html()

    # 兼容历史版本会话缓存的旧 URI，确保旧对话点击卡片或调用 open_word_doc 永远正常加载新版界面
    for _legacy_uri in (
        "ui://word-paper-studio/app.html",
        "ui://word-paper-studio/app-v131.html",
    ):
        @mcp.resource(
            _legacy_uri,
            name="Word 论文侧边栏应用 (兼容别名)",
            mime_type="text/html;profile=mcp-app",
            meta={"ui": {"prefersBorder": False}},
        )
        def _legacy_app_html_resource() -> str:
            return _build_app_html()

    @mcp.resource(
        CARD_URI,
        name="Word 论文对话文档卡片",
        description="嵌入主对话的可点击 Word 文档卡片，支持侧边栏零消息秒切或原地速览",
        mime_type="text/html;profile=mcp-app",
        meta={"ui": {"prefersBorder": False}},
    )
    def card_html_resource() -> str:
        return _build_card_html()

    @mcp.resource(
        "ui://word-paper-studio/card.html",
        name="Word 论文对话文档卡片 (兼容别名)",
        mime_type="text/html;profile=mcp-app",
        meta={"ui": {"prefersBorder": False}},
    )
    def _legacy_card_html_resource() -> str:
        return _build_card_html()

    # ==================== 主对话内联文档卡片（点击直开侧边栏） ====================

    @mcp.tool(
        name="show_word_card",
        title="在主对话中显示可点击的 Word 文档卡片",
        description=(
            "在主对话消息中渲染可点击的 Word (.docx) 文档卡片（支持单个 path、多个 paths 或一个包含 .docx 的目录）。"
            "用户在主对话点击卡片即可直接在右侧侧边栏打开该文档（若侧边栏已开启则零延迟秒切，未开启则自动唤起）。"
            "每当在对话中提及、列出、检索到或刚编辑完本地 .docx 论文时，推荐调用此工具呈现交互卡片，避免仅输出点不开的 file:// 链接。"
        ),
        meta=CARD_META,
    )
    def show_word_card(
        path: str = "",
        paths: list[str] | None = None,
        title: str = "",
        highlight_paragraphs: list[int] | None = None,
        note: str = "",
    ) -> types.CallToolResult:
        raw_inputs: list[str] = []
        if path.strip():
            raw_inputs.append(path.strip())
        if paths:
            raw_inputs.extend(str(p).strip() for p in paths if str(p).strip())

        if not raw_inputs:
            last_p = engine.get_state_summary().get("lastOpenedPath", "")
            if last_p:
                raw_inputs.append(last_p)

        resolved_files: list[str] = []
        seen: set[str] = set()
        missing: list[str] = []

        for item in raw_inputs:
            p_clean = item.strip().strip('"').strip("'")
            if os.path.isdir(p_clean):
                for entry in sorted(Path(p_clean).iterdir(), key=lambda x: x.name.lower()):
                    if entry.is_file() and entry.suffix.lower() == ".docx" and not entry.name.startswith("~$"):
                        ap = str(entry.resolve())
                        key = os.path.normcase(ap)
                        if key not in seen:
                            seen.add(key)
                            resolved_files.append(ap)
            elif os.path.isfile(p_clean) and p_clean.lower().endswith(".docx"):
                ap = os.path.abspath(p_clean)
                key = os.path.normcase(ap)
                if key not in seen:
                    seen.add(key)
                    resolved_files.append(ap)
            else:
                missing.append(p_clean)

        if not resolved_files:
            err_hint = f"未找到有效的 .docx 文件：{', '.join(missing)}" if missing else "请提供至少一个有效的 .docx 文件路径或包含 .docx 的目录。"
            return _err_result(err_hint)

        hl = [int(i) for i in (highlight_paragraphs or [])]
        docs_cards: list[dict[str, Any]] = []
        for fpath in resolved_files[:20]:
            try:
                parsed = engine.parse_document(fpath, max_blocks=1)
                docs_cards.append(
                    {
                        "path": parsed["path"],
                        "fileName": parsed["fileName"],
                        "fileSize": parsed["fileSize"],
                        "modifiedAt": parsed["modifiedAt"],
                        "stats": parsed["stats"],
                        "outline": parsed["outline"][:4],
                        "highlightParagraphs": hl if len(resolved_files) == 1 else [],
                    }
                )
            except Exception as exc:
                docs_cards.append(
                    {
                        "path": fpath,
                        "fileName": os.path.basename(fpath),
                        "error": str(exc),
                    }
                )

        names = "、".join(d["fileName"] for d in docs_cards[:5])
        summary_text = f"已在主对话生成可点击文档卡片（共 {len(docs_cards)} 篇：{names}），点击任意卡片即可在侧边栏打开。"
        return _ok_result(
            summary_text,
            {
                "title": title.strip(),
                "note": note.strip(),
                "writeMode": engine.get_write_mode(),
                "docs": docs_cards,
                "paneAlive": (time.monotonic() - pane_bus["lastHeartbeat"]) < 8.0,
            },
        )

    # ==================== UI 入口工具（侧边栏 + 全局） ====================

    @mcp.tool(
        name="open_word_doc",
        title="在侧边栏打开或刷新 Word 论文",
        description=(
            "在 Antigravity 侧边栏打开指定的本地 .docx 论文并渲染大纲、正文、批注与修订痕迹。"
            "若 path 留空，则打开上次使用的文档或文件选择界面。"
            "每次修改完 Word 文档后再次调用此工具，即可实时刷新侧边栏并高亮刚修改的段落。"
        ),
        meta=PANE_META,
    )
    def open_word_doc(
        path: str = "",
        highlight_paragraphs: list[int] | None = None,
        status_note: str = "",
    ) -> types.CallToolResult:
        state = engine.get_state_summary()
        target_path = path.strip() or state.get("lastOpenedPath", "")
        hl = [int(i) for i in (highlight_paragraphs or [])]

        if not target_path or not os.path.isfile(target_path):
            msg = (
                "已打开 Word 论文侧边栏，请在侧边栏中选择或输入本地 `.docx` 论文路径。"
                if not path.strip()
                else f"未找到指定文件：`{path}`，请在侧边栏重新选择本地 `.docx` 文件。"
            )
            return _ok_result(
                msg,
                {
                    "action": "open",
                    "path": "",
                    "notFoundPath": path.strip() if path.strip() else "",
                    "highlightParagraphs": [],
                    "statusNote": status_note,
                    "writeMode": state["writeMode"],
                    "recentFiles": state["recentFiles"],
                    "refreshToken": time.time(),
                },
            )

        try:
            # 校验文件可解析并返回精简摘要给模型（完整内容由前端调用 app_load_doc 加载，避免超 1 MiB）
            doc_data = engine.parse_document(target_path, max_blocks=1)
            st = doc_data["stats"]
            outline_preview = "\n".join(
                f"  - [#{o['paraIndex']}] {'#' * o['level']} {o['text']}"
                for o in doc_data["outline"][:25]
            )
            mode_label = "Word 原生修订痕迹" if doc_data["writeMode"] == "track_changes" else "直接替换原文"
            text_summary = (
                f"已在侧边栏打开 `{doc_data['fileName']}`（路径：`{doc_data['path']}`）。\n"
                f"- 规模：{st['paragraphCount']} 段 / {st['tableCount']} 表 / 约 {st['estimatedWords']} 字（中文 {st['zhChars']}，英文词 {st['enWords']}）\n"
                f"- 批注：{st['commentCount']} 条 | 含修订段落：{st['revisionParagraphCount']} 段 | 当前默认写回模式：{mode_label}\n"
                + (f"- 章节大纲（前 25 项）：\n{outline_preview}" if outline_preview else "- 章节大纲：未检测到标题样式")
            )
            return _ok_result(
                text_summary,
                {
                    "action": "open",
                    "path": doc_data["path"],
                    "fileName": doc_data["fileName"],
                    "highlightParagraphs": hl,
                    "statusNote": status_note,
                    "writeMode": doc_data["writeMode"],
                    "stats": st,
                    "refreshToken": time.time(),
                },
            )
        except Exception as exc:
            return _err_result(str(exc))

    # ==================== 模型专用改论文工具 ====================

    @mcp.tool(
        name="read_word_paragraphs",
        title="按范围读取 Word 论文段落",
        description=(
            "按段落索引范围 [start_index, end_index] 读取 .docx 段落文本、样式、公式/图片标记、"
            "已有批注与修订状态。end_index=-1 表示读到末尾（建议单次读取 30~80 段以节省上下文）。"
        ),
    )
    def read_word_paragraphs(
        path: str = "", start_index: int = 0, end_index: int = 49
    ) -> types.CallToolResult:
        target = path.strip() or engine.get_state_summary().get("lastOpenedPath", "")
        if not target:
            return _err_result("请提供 .docx 文件路径，或先在侧边栏打开一篇论文。")
        try:
            res = engine.read_paragraphs_range(target, start_index, end_index)
            lines = [
                f"文件：{res['fileName']} | 段落范围：#{res['range'][0]}~#{res['range'][1]} / 共 {res['totalParagraphs']} 段 | 当前写回模式：{res['writeMode']}"
            ]
            for p in res["paragraphs"]:
                tags = []
                if p["headingLevel"] > 0:
                    tags.append(f"H{p['headingLevel']}")
                if p["hasFormula"]:
                    tags.append("含公式")
                if p["hasImage"]:
                    tags.append("含图")
                if p["hasRevisions"]:
                    tags.append("有修订")
                if p["comments"]:
                    tags.append(f"{len(p['comments'])}批注")
                tag_str = f" [{' '.join(tags)}]" if tags else ""
                lines.append(f"[#{p['paraIndex']}]{tag_str} {p['text']}")
                for c in p["comments"]:
                    lines.append(f"    ↳ 批注({c['author']}): {c['text']}")
            return _ok_result("\n".join(lines), res)
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(
        name="search_word_doc",
        title="在 Word 论文中搜索内容",
        description="按关键词搜索 .docx 正文段落与表格单元格，返回匹配的段落索引与内容。",
    )
    def search_word_doc(query: str, path: str = "") -> types.CallToolResult:
        target = path.strip() or engine.get_state_summary().get("lastOpenedPath", "")
        if not target:
            return _err_result("请提供 .docx 文件路径，或先在侧边栏打开一篇论文。")
        try:
            hits = engine.search_document(target, query)
            if not hits:
                return _ok_result(f"未在文档中找到匹配“{query}”的内容。", {"hits": []})
            lines = [f"共找到 {len(hits)} 处匹配“{query}”："]
            for h in hits[:30]:
                if h["kind"] == "paragraph":
                    lines.append(f"- [#{h['paraIndex']}] {h['text'][:200]}")
                else:
                    lines.append(f"- [表#{h['tableIndex']} 行{h['row']}列{h['col']}] {h['text'][:200]}")
            return _ok_result("\n".join(lines), {"hits": hits})
        except Exception as exc:
            return _err_result(str(exc))

    def _build_single_card_doc(
        fpath: str, highlight_paragraphs: list[int] | None = None
    ) -> dict[str, Any]:
        parsed = engine.parse_document(fpath, max_blocks=1)
        return {
            "path": parsed["path"],
            "fileName": parsed["fileName"],
            "fileSize": parsed["fileSize"],
            "modifiedAt": parsed["modifiedAt"],
            "stats": parsed["stats"],
            "outline": parsed["outline"][:4],
            "highlightParagraphs": [int(i) for i in (highlight_paragraphs or [])],
        }

    def _with_card(
        fpath: str,
        payload: dict[str, Any],
        highlight_paragraphs: list[int] | None = None,
        note: str = "",
    ) -> dict[str, Any]:
        """给写操作工具结果自动附带内联卡片数据，让主对话无需额外调用工具即可直接点击卡片打开侧边栏。"""
        enriched = dict(payload)
        try:
            enriched["docs"] = [_build_single_card_doc(fpath, highlight_paragraphs)]
        except Exception:
            enriched["docs"] = [{"path": fpath, "fileName": os.path.basename(fpath)}]
        enriched["title"] = ""
        enriched["note"] = note
        enriched["writeMode"] = engine.get_write_mode()
        enriched["paneAlive"] = (time.monotonic() - pane_bus["lastHeartbeat"]) < 8.0
        return enriched

    @mcp.tool(
        name="edit_word_paragraphs",
        title="无损批量修改 Word 段落（支持修订痕迹与批注）",
        description=(
            "按段落编号批量修改 .docx 段落并自动保留原段落样式与格式，修改前自动创建历史备份快照。"
            "edits 为列表，每项包含 para_index (int)、new_text (str) 及可选 comment (str，同步写入 Word 原生批注)。"
            "mode 可选 'auto'（默认，遵循用户侧边栏当前选择）、'track_changes'（写入 Word 原生修订痕迹 <w:del>/<w:ins>）、'replace'（直接替换文本）。"
            "工具结果会自动在主对话渲染可点击的 Word 文档卡片；修改完成后请同时调用 open_word_doc(path=..., highlight_paragraphs=...) 刷新侧边栏。"
        ),
        meta=CARD_META,
    )
    def edit_word_paragraphs(
        edits: list[dict[str, Any]],
        path: str = "",
        mode: str = "auto",
        summary: str = "",
    ) -> types.CallToolResult:
        target = path.strip() or engine.get_state_summary().get("lastOpenedPath", "")
        if not target:
            return _err_result("请提供 .docx 文件路径，或先在侧边栏打开一篇论文。")
        try:
            res = engine.edit_paragraphs(target, edits=edits, mode=mode, summary=summary)
            mode_label = "Word 原生修订痕迹" if res["mode"] == "track_changes" else "直接替换原文"
            p_list = ", ".join(f"#{i}" for i in res["updatedParagraphs"])
            cmt_note = f"，并附带写入 {len(res['addedComments'])} 条原生批注" if res["addedComments"] else ""
            formula_warns = [
                f"#{d['paraIndex']}" for d in res["details"] if d.get("hasFormulaNotice")
            ]
            warn_txt = (
                f"\n注意：段落 {', '.join(formula_warns)} 含公式节点，已尽量保留非文本节点，建议在 Word 中核对公式位置。"
                if formula_warns
                else ""
            )
            msg = (
                f"已使用【{mode_label}】模式更新 {res['updatedCount']} 个段落（{p_list}）{cmt_note}。\n"
                f"自动快照 ID：`{res['backup']['id']}`。请调用 `open_word_doc` 刷新侧边栏高亮查看（不要在回复中输出 .docx 的 file:// 链接）。{warn_txt}"
            )
            card_note = f"已用【{mode_label}】更新 {res['updatedCount']} 处（快照 {res['backup']['id']}），点击卡片在侧边栏定位查看"
            return _ok_result(msg, _with_card(res["path"], res, res["updatedParagraphs"], card_note))
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(
        name="add_word_comments",
        title="向 Word 段落写入原生批注",
        description=(
            "向指定段落写入符合 OOXML 标准的 Word 原生批注（可在 Microsoft Word / WPS 审阅栏查看）。"
            "comments 为列表，每项包含 para_index (int) 和 text (str)。工具结果会自动渲染主对话可点击文档卡片，并建议同步调用 open_word_doc 刷新侧边栏。"
        ),
        meta=CARD_META,
    )
    def add_word_comments(
        comments: list[dict[str, Any]], path: str = ""
    ) -> types.CallToolResult:
        target = path.strip() or engine.get_state_summary().get("lastOpenedPath", "")
        if not target:
            return _err_result("请提供 .docx 文件路径，或先在侧边栏打开一篇论文。")
        try:
            res = engine.add_comments(target, comments)
            p_indices = [int(c["para_index"]) for c in res["addedComments"]]
            p_list = ", ".join(f"#{i}" for i in p_indices)
            card_note = f"已写入 {res['addedCount']} 条 Word 批注，点击卡片在侧边栏查看"
            return _ok_result(
                f"已为段落 {p_list} 写入 {res['addedCount']} 条 Word 原生批注（快照 ID：`{res['backup']['id']}`）。",
                _with_card(res["path"], res, p_indices, card_note),
            )
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(
        name="delete_word_comments",
        title="删除 Word 段落中的原生批注",
        description=(
            "无损删除 .docx 中的 Word 原生批注（自动清理正文锚点与 comments.xml，删除前自动备份快照）。"
            "支持按 comment_ids（批注 ID 列表）、para_indices（删除指定段落全部批注）或 delete_all=True（清空全文批注）。"
            "完成后建议调用 open_word_doc 刷新侧边栏。"
        ),
        meta=CARD_META,
    )
    def delete_word_comments(
        path: str = "",
        comment_ids: list[str] | None = None,
        para_indices: list[int] | None = None,
        delete_all: bool = False,
    ) -> types.CallToolResult:
        target = path.strip() or engine.get_state_summary().get("lastOpenedPath", "")
        if not target:
            return _err_result("请提供 .docx 文件路径，或先在侧边栏打开一篇论文。")
        try:
            res = engine.delete_comments(
                target,
                comment_ids=comment_ids,
                para_indices=para_indices,
                delete_all=delete_all,
            )
            cnt = res["deletedCount"]
            if cnt == 0:
                return _ok_result("未找到匹配的批注，文档未做修改。", _with_card(res["path"], res, [], "未找到匹配的批注"))
            aff = res.get("affectedParagraphs", [])
            card_note = f"已删除 {cnt} 条 Word 批注（快照 {res['backup']['id']}），点击卡片在侧边栏查看"
            return _ok_result(
                f"已删除 {cnt} 条 Word 原生批注（涉及段落：{', '.join(f'#{i}' for i in aff) or '无'}，快照 ID：`{res['backup']['id']}`）。",
                _with_card(res["path"], res, aff, card_note),
            )
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(
        name="insert_word_paragraph",
        title="在指定段落前或后插入新段落",
        description=(
            "在 anchor_para_index 段落之前（before）或之后（after）插入新段落，默认继承锚点段落样式。"
            "mode 可选 'auto'、'track_changes'、'replace'。"
        ),
        meta=CARD_META,
    )
    def insert_word_paragraph(
        anchor_para_index: int,
        text: str,
        position: str = "after",
        path: str = "",
        mode: str = "auto",
        style: str = "",
    ) -> types.CallToolResult:
        target = path.strip() or engine.get_state_summary().get("lastOpenedPath", "")
        if not target:
            return _err_result("请提供 .docx 文件路径，或先在侧边栏打开一篇论文。")
        try:
            res = engine.insert_paragraph(
                target,
                anchor_para_index=anchor_para_index,
                text=text,
                position=position,
                mode=mode,
                style=style,
            )
            idx = res["insertedParaIndex"]
            return _ok_result(
                f"已在段落 #{anchor_para_index} ({position}) 插入新段落，新索引为 #{idx}（模式：{res['mode']}）。",
                _with_card(res["path"], res, [idx], f"已插入段落 #{idx}，点击卡片在侧边栏查看"),
            )
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(
        name="edit_word_table_cell",
        title="修改 Word 表格单元格",
        description="修改指定 table_index 表格的 (row, col) 单元格文本（0-based），保留单元格内原有字体格式。",
        meta=CARD_META,
    )
    def edit_word_table_cell(
        table_index: int, row: int, col: int, new_text: str, path: str = ""
    ) -> types.CallToolResult:
        target = path.strip() or engine.get_state_summary().get("lastOpenedPath", "")
        if not target:
            return _err_result("请提供 .docx 文件路径，或先在侧边栏打开一篇论文。")
        try:
            res = engine.edit_table_cell(target, table_index, row, col, new_text)
            return _ok_result(
                f"已更新表格 #{table_index} 第 {row + 1} 行第 {col + 1} 列单元格。",
                _with_card(res["path"], res, [], f"已更新表格 #{table_index}，点击卡片在侧边栏查看"),
            )
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(
        name="restore_word_backup",
        title="回滚 Word 文档到历史备份快照",
        description="将 .docx 恢复到最近一次或指定 backup_id 的自动备份快照。",
        meta=CARD_META,
    )
    def restore_word_backup(path: str = "", backup_id: str = "") -> types.CallToolResult:
        target = path.strip() or engine.get_state_summary().get("lastOpenedPath", "")
        if not target:
            return _err_result("请提供 .docx 文件路径。")
        try:
            restored = engine.restore_backup(target, backup_id=backup_id)
            return _ok_result(
                f"已恢复文档到快照 `{restored['id']}`（{restored['time']} - {restored['summary']}）。",
                _with_card(target, {"path": target, "restored": restored}, [], f"已回滚至快照 {restored['id']}，点击卡片在侧边栏查看"),
            )
        except Exception as exc:
            return _err_result(str(exc))

    # ==================== App-only 交互工具（仅侧边栏 UI 调用） ====================

    @mcp.tool(name="app_load_doc", meta=APP_ONLY_META)
    def app_load_doc(path: str = "") -> types.CallToolResult:
        state = engine.get_state_summary()
        target = path.strip() or state.get("lastOpenedPath", "")
        if not target or not os.path.isfile(target):
            return _ok_result(
                "no_doc",
                {
                    "hasDoc": False,
                    "writeMode": state["writeMode"],
                    "recentFiles": state["recentFiles"],
                    "missingPath": path.strip(),
                },
            )
        try:
            data = engine.parse_document(target)
            data["hasDoc"] = True
            return _ok_result("ok", data)
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_browse_dir", meta=APP_ONLY_META)
    def app_browse_dir(dir_path: str = "") -> types.CallToolResult:
        try:
            return _ok_result("ok", engine.browse_directory(dir_path))
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_set_write_mode", meta=APP_ONLY_META)
    def app_set_write_mode(mode: str) -> types.CallToolResult:
        try:
            saved = engine.set_write_mode(mode)
            return _ok_result("ok", {"writeMode": saved})
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_edit_paragraph_manual", meta=APP_ONLY_META)
    def app_edit_paragraph_manual(
        path: str, para_index: int, new_text: str, mode: str = "replace"
    ) -> types.CallToolResult:
        try:
            engine.edit_paragraphs(
                path,
                edits=[{"para_index": para_index, "new_text": new_text}],
                mode=mode,
                summary=f"手动编辑段落 #{para_index}",
                author="User",
            )
            data = engine.parse_document(path)
            data["hasDoc"] = True
            return _ok_result("ok", data)
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_resolve_revision", meta=APP_ONLY_META)
    def app_resolve_revision(
        path: str, para_index: int, action: str
    ) -> types.CallToolResult:
        try:
            engine.resolve_paragraph_revisions(path, para_index, action)
            data = engine.parse_document(path)
            data["hasDoc"] = True
            return _ok_result("ok", data)
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_delete_comments", meta=APP_ONLY_META)
    def app_delete_comments(
        path: str,
        comment_ids: list[str] | None = None,
        para_indices: list[int] | None = None,
        delete_all: bool = False,
    ) -> types.CallToolResult:
        try:
            del_res = engine.delete_comments(
                path,
                comment_ids=comment_ids,
                para_indices=para_indices,
                delete_all=delete_all,
            )
            data = engine.parse_document(path)
            data["hasDoc"] = True
            data["deletedCount"] = del_res["deletedCount"]
            return _ok_result("ok", data)
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_restore_backup", meta=APP_ONLY_META)
    def app_restore_backup(path: str, backup_id: str) -> types.CallToolResult:
        try:
            restored = engine.restore_backup(path, backup_id)
            data = engine.parse_document(path)
            data["hasDoc"] = True
            data["restored"] = restored
            return _ok_result("ok", data)
        except Exception as exc:
            return _err_result(str(exc))

    @mcp.tool(name="app_pane_sync", meta=APP_ONLY_META)
    def app_pane_sync(current_path: str = "", last_seq: int = 0) -> types.CallToolResult:
        """侧边栏轻量心跳，同步检测主对话文档卡片发出的切换请求。"""
        pane_bus["lastHeartbeat"] = time.monotonic()
        if current_path:
            pane_bus["activePath"] = current_path
        seq = pane_bus["requestSeq"]
        if seq > last_seq and pane_bus["requestedPath"]:
            return _ok_result(
                "switch",
                {
                    "hasRequest": True,
                    "seq": seq,
                    "path": pane_bus["requestedPath"],
                    "highlightParagraphs": pane_bus["requestedHighlights"],
                    "statusNote": pane_bus["requestedNote"],
                },
            )
        return _ok_result("idle", {"hasRequest": False, "seq": seq})

    @mcp.tool(name="app_request_open_doc", meta=APP_ONLY_META)
    def app_request_open_doc(
        path: str,
        highlight_paragraphs: list[int] | None = None,
        status_note: str = "",
    ) -> types.CallToolResult:
        """主对话卡片点击后调用：写入待打开文档并告知侧边栏当前是否活跃可见。"""
        abs_path = os.path.abspath(path.strip())
        if not os.path.isfile(abs_path):
            return _err_result(f"文件不存在：{abs_path}")
        engine.record_opened(abs_path)
        pane_bus["requestSeq"] += 1
        pane_bus["requestedPath"] = abs_path
        pane_bus["requestedHighlights"] = [int(i) for i in (highlight_paragraphs or [])]
        pane_bus["requestedNote"] = status_note or f"已切换至：{os.path.basename(abs_path)}"
        pane_alive = (time.monotonic() - pane_bus["lastHeartbeat"]) < 8.0
        return _ok_result(
            "ok",
            {
                "ok": True,
                "path": abs_path,
                "fileName": os.path.basename(abs_path),
                "seq": pane_bus["requestSeq"],
                "paneAlive": pane_alive,
            },
        )

    @mcp.tool(name="app_get_image", meta=APP_ONLY_META)
    def app_get_image(
        path: str, target: str, max_width: int = 960
    ) -> types.CallToolResult:
        """按需提取 .docx 内嵌入图片并返回可直接渲染的 data URI（支持懒加载与高清放大）。"""
        try:
            res = engine.get_image_data_uri(path, target, max_width=max_width)
            return _ok_result("ok", res)
        except Exception as exc:
            return _err_result(str(exc))

    return mcp


def main() -> None:
    args = _parse_args()
    server = create_server(data_dir=args.data_dir)
    server.run(transport="stdio")


if __name__ == "__main__":
    main()
