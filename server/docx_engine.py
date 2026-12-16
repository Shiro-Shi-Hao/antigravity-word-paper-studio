"""Word (.docx) 解析、无损双模式写回（直接替换 / 原生修订痕迹）、原生批注与备份引擎。"""

from __future__ import annotations

import base64
import copy
import difflib
import hashlib
import io
import json
import os
import posixpath
import re
import shutil
import tempfile
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from docx import Document
from lxml import etree
from PIL import Image

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
V_NS = "urn:schemas-microsoft-com:vml"
XML_NS = "http://www.w3.org/XML/1998/namespace"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"

COMMENTS_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
)
COMMENTS_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
)

W = f"{{{W_NS}}}"
M = f"{{{M_NS}}}"
XML_SPACE = f"{{{XML_NS}}}space"

DEFAULT_AUTHOR = "Antigravity AI"


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _local_now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _doc_hash(path: str) -> str:
    norm = os.path.normcase(os.path.abspath(path))
    return hashlib.sha1(norm.encode("utf-8")).hexdigest()[:16]


def _tokenize_for_diff(text: str) -> list[str]:
    """智能中英文分词：中文按单字、英文/数字按单词、空白和标点独立，生成自然易读的 Word 修订。"""
    return re.findall(r"[A-Za-z0-9]+(?:[-'][A-Za-z0-9]+)*|\s+|[\u4e00-\u9fff]|.", text)


def compute_inline_diff(old_text: str, new_text: str) -> list[dict[str, str]]:
    """计算细粒度词/字级 Diff 片段列表。"""
    old_tokens = _tokenize_for_diff(old_text)
    new_tokens = _tokenize_for_diff(new_text)
    matcher = difflib.SequenceMatcher(a=old_tokens, b=new_tokens, autojunk=False)
    segs: list[dict[str, str]] = []
    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            t = "".join(old_tokens[i1:i2])
            if t:
                segs.append({"type": "equal", "text": t})
        elif tag == "delete":
            t = "".join(old_tokens[i1:i2])
            if t:
                segs.append({"type": "del", "text": t})
        elif tag == "insert":
            t = "".join(new_tokens[j1:j2])
            if t:
                segs.append({"type": "ins", "text": t})
        elif tag == "replace":
            dt = "".join(old_tokens[i1:i2])
            it = "".join(new_tokens[j1:j2])
            if dt:
                segs.append({"type": "del", "text": dt})
            if it:
                segs.append({"type": "ins", "text": it})
    return segs


def _count_words(text: str) -> dict[str, int]:
    """统计中文字数、英文词数与非空总字符数。"""
    zh_chars = len(re.findall(r"[\u4e00-\u9fff]", text))
    en_words = len(re.findall(r"[A-Za-z0-9]+(?:[-'][A-Za-z0-9]+)*", text))
    non_space = len(re.sub(r"\s+", "", text))
    return {
        "zhChars": zh_chars,
        "enWords": en_words,
        "nonSpaceChars": non_space,
        "estimatedWords": zh_chars + en_words,
    }


def _extract_heading_level(p_el: etree._Element, style_name: str) -> int:
    """从样式名或段落大纲级别提取标题层级 (1~6)，正文返回 0。"""
    if style_name:
        m = re.match(r"^(?:Heading|标题)\s*(\d+)$", style_name.strip(), re.IGNORECASE)
        if m:
            lvl = int(m.group(1))
            if 1 <= lvl <= 6:
                return lvl
        if style_name.strip().lower() in ("title", "标题"):
            return 1
    p_pr = p_el.find(f"{W}pPr")
    if p_pr is not None:
        outline = p_pr.find(f"{W}outlineLvl")
        if outline is not None:
            val = outline.get(f"{W}val")
            if val is not None and val.isdigit():
                lvl = int(val) + 1
                if 1 <= lvl <= 6:
                    return lvl
    return 0


def _extract_alignment(p_el: etree._Element) -> str:
    p_pr = p_el.find(f"{W}pPr")
    if p_pr is not None:
        jc = p_pr.find(f"{W}jc")
        if jc is not None:
            val = (jc.get(f"{W}val") or "").lower()
            if val in ("center", "right", "both", "distribute"):
                return "justify" if val in ("both", "distribute") else val
    return "left"


def _extract_run_text(r_el: etree._Element, deleted: bool = False) -> str:
    tag_name = f"{W}delText" if deleted else f"{W}t"
    parts: list[str] = []
    for child in r_el:
        if child.tag == tag_name:
            if child.text:
                parts.append(child.text)
        elif child.tag == f"{W}tab":
            parts.append("\t")
        elif child.tag in (f"{W}br", f"{W}cr"):
            parts.append("\n")
    return "".join(parts)


def _extract_paragraph_segments(p_el: etree._Element) -> tuple[str, list[dict[str, Any]], bool]:
    """解析段落的当前可见文本以及包含修订痕迹的片段列表。"""
    segments: list[dict[str, Any]] = []
    visible_parts: list[str] = []
    has_revisions = False

    def append_seg(seg_type: str, text: str, author: str = "", date: str = "") -> None:
        if not text:
            return
        if (
            segments
            and segments[-1]["type"] == seg_type
            and segments[-1].get("author", "") == author
        ):
            segments[-1]["text"] += text
        else:
            item: dict[str, Any] = {"type": seg_type, "text": text}
            if author:
                item["author"] = author
            if date:
                item["date"] = date
            segments.append(item)

    def walk(node: etree._Element) -> None:
        nonlocal has_revisions
        for child in node:
            tag = child.tag
            if tag == f"{W}r":
                t = _extract_run_text(child, deleted=False)
                if t:
                    visible_parts.append(t)
                    append_seg("equal", t)
            elif tag == f"{W}ins":
                has_revisions = True
                author = child.get(f"{W}author") or ""
                date = child.get(f"{W}date") or ""
                ins_parts: list[str] = []
                for sub in child.iter(f"{W}r"):
                    ins_parts.append(_extract_run_text(sub, deleted=False))
                t = "".join(ins_parts)
                if t:
                    visible_parts.append(t)
                    append_seg("ins", t, author, date)
            elif tag == f"{W}del":
                has_revisions = True
                author = child.get(f"{W}author") or ""
                date = child.get(f"{W}date") or ""
                del_parts: list[str] = []
                for sub in child.iter(f"{W}r"):
                    del_parts.append(_extract_run_text(sub, deleted=True))
                t = "".join(del_parts)
                if t:
                    append_seg("del", t, author, date)
            elif tag in (f"{W}hyperlink", f"{W}smartTag", f"{W}sdt", f"{W}sdtContent"):
                walk(child)

    walk(p_el)
    return "".join(visible_parts), segments, has_revisions


def _read_comments_map(path: str) -> dict[str, dict[str, str]]:
    """直接从 .docx zip 包读取 word/comments.xml 映射。"""
    result: dict[str, dict[str, str]] = {}
    try:
        with zipfile.ZipFile(path, "r") as zf:
            if "word/comments.xml" not in zf.namelist():
                return result
            raw = zf.read("word/comments.xml")
        root = etree.fromstring(raw)
        for c in root.findall(f"{W}comment"):
            cid = c.get(f"{W}id")
            if cid is None:
                continue
            texts = [t.text for t in c.iter(f"{W}t") if t.text]
            result[cid] = {
                "id": cid,
                "author": c.get(f"{W}author") or "",
                "date": c.get(f"{W}date") or "",
                "text": "".join(texts).strip(),
            }
    except Exception:
        pass
    return result


def _read_image_rels_map(path: str) -> dict[str, str]:
    """读取 word/_rels/document.xml.rels 中所有媒体关系，返回 rId -> zip 内规范路径。"""
    rels_map: dict[str, str] = {}
    try:
        with zipfile.ZipFile(path, "r") as zf:
            rels_path = "word/_rels/document.xml.rels"
            if rels_path not in zf.namelist():
                return rels_map
            names = set(zf.namelist())
            root = etree.fromstring(zf.read(rels_path))
        for rel in root.findall(f"{{{REL_NS}}}Relationship"):
            rid = rel.get("Id")
            target = rel.get("Target") or ""
            mode = (rel.get("TargetMode") or "").lower()
            if not rid or not target or mode == "external":
                continue
            norm = target.replace("\\", "/")
            if norm.startswith("/"):
                zip_target = norm.lstrip("/")
            else:
                zip_target = posixpath.normpath(posixpath.join("word", norm))
            if zip_target in names:
                rels_map[rid] = zip_target
    except Exception:
        pass
    return rels_map


def _extract_images_from_element(
    el: etree._Element, rels_map: dict[str, str]
) -> list[dict[str, Any]]:
    """提取段落或单元格内的全部嵌入图片元信息（支持 DrawingML 与 VML）。"""
    images: list[dict[str, Any]] = []
    if not rels_map:
        return images

    # 1. DrawingML (<w:drawing> -> <wp:inline>/<wp:anchor> -> <a:blip r:embed="...">)
    for drawing in el.iter(f"{W}drawing"):
        w_px = 0
        h_px = 0
        name = ""
        alt = ""
        extent = drawing.find(f".//{{{WP_NS}}}extent")
        if extent is not None:
            cx = extent.get("cx")
            cy = extent.get("cy")
            if cx and cx.isdigit():
                w_px = max(1, int(int(cx) / 9525))
            if cy and cy.isdigit():
                h_px = max(1, int(int(cy) / 9525))
        doc_pr = drawing.find(f".//{{{WP_NS}}}docPr")
        if doc_pr is not None:
            name = (doc_pr.get("name") or "").strip()
            alt = (doc_pr.get("descr") or doc_pr.get("title") or "").strip()

        for blip in drawing.iter(f"{{{A_NS}}}blip"):
            rid = blip.get(f"{{{R_NS}}}embed") or blip.get(f"{{{R_NS}}}link")
            if rid and rid in rels_map:
                target = rels_map[rid]
                ext = posixpath.splitext(target)[1].lstrip(".").lower()
                images.append(
                    {
                        "rId": rid,
                        "target": target,
                        "name": name or posixpath.basename(target),
                        "alt": alt,
                        "widthPx": w_px,
                        "heightPx": h_px,
                        "ext": ext,
                    }
                )

    # 2. 旧版 VML (<w:pict> -> <v:imagedata r:id="...">)
    for pict in el.iter(f"{W}pict"):
        for img_data in pict.iter(f"{{{V_NS}}}imagedata"):
            rid = img_data.get(f"{{{R_NS}}}id")
            if rid and rid in rels_map:
                target = rels_map[rid]
                ext = posixpath.splitext(target)[1].lstrip(".").lower()
                images.append(
                    {
                        "rId": rid,
                        "target": target,
                        "name": (img_data.get("title") or "").strip() or posixpath.basename(target),
                        "alt": "",
                        "widthPx": 0,
                        "heightPx": 0,
                        "ext": ext,
                    }
                )

    return images


def _get_max_rev_id(root: etree._Element) -> int:
    max_id = 100
    for el in root.iter():
        val = el.get(f"{W}id")
        if val and val.isdigit():
            max_id = max(max_id, int(val))
    return max_id


def _find_template_rpr(p_el: etree._Element) -> etree._Element | None:
    """获取段落首个含文本 run 的 rPr 作为格式模板。"""
    for r in p_el.iter(f"{W}r"):
        rpr = r.find(f"{W}rPr")
        if rpr is not None:
            return copy.deepcopy(rpr)
    return None


def _make_run(text: str, rpr: etree._Element | None, deleted: bool = False) -> etree._Element:
    r = etree.Element(f"{W}r")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    lines = text.split("\n")
    tag_name = f"{W}delText" if deleted else f"{W}t"
    for idx, part in enumerate(lines):
        if idx > 0:
            r.append(etree.Element(f"{W}br"))
        if part or len(lines) == 1:
            t_el = etree.SubElement(r, tag_name)
            t_el.set(XML_SPACE, "preserve")
            t_el.text = part
    return r


def _strip_paragraph_text_nodes(p_el: etree._Element) -> list[etree._Element]:
    """清除段落内文本/修订 run，保留 pPr、bookmark、commentRange 等锚点与公式/图片 run。"""
    preserved_complex: list[etree._Element] = []
    for child in list(p_el):
        tag = child.tag
        if tag == f"{W}pPr":
            continue
        if tag in (
            f"{W}bookmarkStart",
            f"{W}bookmarkEnd",
            f"{W}commentRangeStart",
            f"{W}commentRangeEnd",
        ):
            continue
        if tag == f"{W}r":
            # 保留批注引用、图片、嵌入对象的 run
            if (
                child.find(f"{W}commentReference") is not None
                or child.find(f"{W}drawing") is not None
                or child.find(f"{W}pict") is not None
                or child.find(f"{W}object") is not None
            ):
                preserved_complex.append(child)
                continue
            p_el.remove(child)
        elif tag in (f"{W}ins", f"{W}del", f"{W}hyperlink"):
            p_el.remove(child)
    return preserved_complex


def _insert_before_comment_end(p_el: etree._Element, nodes: list[etree._Element]) -> None:
    """将新生成的 run/ins/del 插入段落，放在 commentRangeEnd / commentReference 之前。"""
    insert_idx = len(p_el)
    for i, child in enumerate(p_el):
        if child.tag == f"{W}commentRangeEnd" or (
            child.tag == f"{W}r" and child.find(f"{W}commentReference") is not None
        ):
            insert_idx = i
            break
    for offset, node in enumerate(nodes):
        p_el.insert(insert_idx + offset, node)


def _save_doc_atomic(doc: Document, path: str) -> None:
    """原子保存 .docx，若文件被 Word 锁定则给出明确中文错误。"""
    abs_path = os.path.abspath(path)
    parent = os.path.dirname(abs_path) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=".wps_tmp_", suffix=".docx", dir=parent)
    os.close(fd)
    try:
        doc.save(tmp_path)
        try:
            os.replace(tmp_path, abs_path)
        except PermissionError as exc:
            raise PermissionError(
                f"无法写入文件（可能正被 Microsoft Word 或 WPS 占用锁定），请先在 Word 中关闭该文件后重试：{abs_path}"
            ) from exc
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass


def _append_ooxml_comments(
    path: str,
    comment_items: list[dict[str, Any]],
    author: str = DEFAULT_AUTHOR,
) -> list[dict[str, Any]]:
    """直接以符合 OOXML 规范的方式向 .docx 写入原生批注（word/comments.xml + 关系与内容类型）。"""
    abs_path = os.path.abspath(path)
    now_iso = _utc_now_iso()
    initials = "".join(ch for ch in author if ch.isupper())[:3] or "AI"

    with zipfile.ZipFile(abs_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    if "word/document.xml" not in entries:
        raise ValueError("无效的 .docx 文件：缺少 word/document.xml")

    doc_root = etree.fromstring(entries["word/document.xml"])
    body = doc_root.find(f"{W}body")
    if body is None:
        raise ValueError("无效的 .docx 文件：缺少 w:body")

    # 读取或初始化 word/comments.xml
    if "word/comments.xml" in entries:
        comments_root = etree.fromstring(entries["word/comments.xml"])
    else:
        comments_root = etree.Element(f"{W}comments", nsmap={"w": W_NS})

    existing_ids = [
        int(c.get(f"{W}id"))
        for c in comments_root.findall(f"{W}comment")
        if (c.get(f"{W}id") or "").isdigit()
    ]
    next_cid = (max(existing_ids) + 1) if existing_ids else 1

    # 获取全部顶层正文段落（与 doc.paragraphs 索引严格一致）
    paragraphs = body.findall(f"{W}p")
    added: list[dict[str, Any]] = []

    for item in comment_items:
        pidx = int(item["para_index"])
        text = str(item["text"]).strip()
        if not text:
            continue
        if pidx < 0 or pidx >= len(paragraphs):
            raise IndexError(f"段落索引 #{pidx} 超出范围（共 {len(paragraphs)} 段）")

        cid_str = str(next_cid)
        next_cid += 1

        # 1. 添加 <w:comment> 节点
        c_el = etree.SubElement(
            comments_root,
            f"{W}comment",
            {
                f"{W}id": cid_str,
                f"{W}author": author,
                f"{W}date": now_iso,
                f"{W}initials": initials,
            },
        )
        for line in text.splitlines() or [text]:
            cp = etree.SubElement(c_el, f"{W}p")
            cr = etree.SubElement(cp, f"{W}r")
            ct = etree.SubElement(cr, f"{W}t")
            ct.set(XML_SPACE, "preserve")
            ct.text = line

        # 2. 在目标段落包裹 commentRangeStart / commentRangeEnd / commentReference
        p_el = paragraphs[pidx]
        start_pos = 1 if (len(p_el) > 0 and p_el[0].tag == f"{W}pPr") else 0
        p_el.insert(start_pos, etree.Element(f"{W}commentRangeStart", {f"{W}id": cid_str}))
        p_el.append(etree.Element(f"{W}commentRangeEnd", {f"{W}id": cid_str}))
        ref_run = etree.Element(f"{W}r")
        ref_rpr = etree.SubElement(ref_run, f"{W}rPr")
        etree.SubElement(ref_rpr, f"{W}rStyle", {f"{W}val": "CommentReference"})
        etree.SubElement(ref_run, f"{W}commentReference", {f"{W}id": cid_str})
        p_el.append(ref_run)

        added.append({"comment_id": cid_str, "para_index": pidx, "text": text})

    if not added:
        return []

    # 3. 确保 [Content_Types].xml 注册了 /word/comments.xml
    ct_root = etree.fromstring(entries["[Content_Types].xml"])
    has_ct = any(
        el.get("PartName") == "/word/comments.xml"
        for el in ct_root.findall(f"{{{CT_NS}}}Override")
    )
    if not has_ct:
        etree.SubElement(
            ct_root,
            f"{{{CT_NS}}}Override",
            {"PartName": "/word/comments.xml", "ContentType": COMMENTS_CONTENT_TYPE},
        )
    entries["[Content_Types].xml"] = etree.tostring(
        ct_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    # 4. 确保 word/_rels/document.xml.rels 注册了 comments 关系
    rels_path = "word/_rels/document.xml.rels"
    if rels_path in entries:
        rels_root = etree.fromstring(entries[rels_path])
    else:
        rels_root = etree.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})

    has_rel = any(
        el.get("Type") == COMMENTS_REL_TYPE
        for el in rels_root.findall(f"{{{REL_NS}}}Relationship")
    )
    if not has_rel:
        used_rids = {
            el.get("Id") for el in rels_root.findall(f"{{{REL_NS}}}Relationship")
        }
        rid_num = 1
        while f"rId{rid_num}" in used_rids:
            rid_num += 1
        etree.SubElement(
            rels_root,
            f"{{{REL_NS}}}Relationship",
            {"Id": f"rId{rid_num}", "Type": COMMENTS_REL_TYPE, "Target": "comments.xml"},
        )
    entries[rels_path] = etree.tostring(
        rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    entries["word/document.xml"] = etree.tostring(
        doc_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    entries["word/comments.xml"] = etree.tostring(
        comments_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    # 5. 原子写回 zip
    parent = os.path.dirname(abs_path) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=".wps_cmt_", suffix=".docx", dir=parent)
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for name, data in entries.items():
                zout.writestr(name, data)
        try:
            os.replace(tmp_path, abs_path)
        except PermissionError as exc:
            raise PermissionError(
                f"无法写入批注（文件正被 Word/WPS 锁定），请先关闭文件后重试：{abs_path}"
            ) from exc
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass

    return added


W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml"
W16CID_NS = "http://schemas.microsoft.com/office/word/2016/wordml/cid"
W16CEX_NS = "http://schemas.microsoft.com/office/word/2018/wordml/cex"


def _delete_ooxml_comments(
    path: str,
    comment_ids: list[str] | None = None,
    para_indices: list[int] | None = None,
    delete_all: bool = False,
) -> dict[str, Any]:
    """无损删除 Word 原生批注，同步清理 document.xml、comments.xml 及新版 Office 扩展批注节点。"""
    abs_path = os.path.abspath(path)
    with zipfile.ZipFile(abs_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    if "word/document.xml" not in entries:
        raise ValueError("无效的 .docx 文件：缺少 word/document.xml")

    doc_root = etree.fromstring(entries["word/document.xml"])
    body = doc_root.find(f"{W}body")
    if body is None:
        raise ValueError("无效的 .docx 文件：缺少 w:body")

    comments_root = (
        etree.fromstring(entries["word/comments.xml"])
        if "word/comments.xml" in entries
        else None
    )

    target_ids: set[str] = set()
    if comment_ids:
        target_ids.update(str(cid).strip() for cid in comment_ids if str(cid).strip())

    paragraphs = body.findall(f"{W}p")
    if para_indices:
        for pidx in para_indices:
            i = int(pidx)
            if i < 0 or i >= len(paragraphs):
                raise IndexError(f"段落索引 #{i} 超出范围（共 {len(paragraphs)} 段）")
            p_el = paragraphs[i]
            for tag in (f"{W}commentReference", f"{W}commentRangeStart", f"{W}commentRangeEnd"):
                for node in p_el.iter(tag):
                    cid = node.get(f"{W}id")
                    if cid is not None:
                        target_ids.add(cid)

    if delete_all:
        if comments_root is not None:
            for c in comments_root.findall(f"{W}comment"):
                cid = c.get(f"{W}id")
                if cid is not None:
                    target_ids.add(cid)
        for tag in (f"{W}commentReference", f"{W}commentRangeStart", f"{W}commentRangeEnd"):
            for node in doc_root.iter(tag):
                cid = node.get(f"{W}id")
                if cid is not None:
                    target_ids.add(cid)

    if not target_ids:
        return {"deletedIds": [], "deletedCount": 0, "affectedParagraphs": []}

    # 1. 从 word/comments.xml 删除目标 <w:comment>，并记录其 paraId 以便清理 Office 365 扩展批注表
    removed_ids: list[str] = []
    removed_para_ids: set[str] = set()
    if comments_root is not None:
        for c in list(comments_root.findall(f"{W}comment")):
            cid = c.get(f"{W}id")
            if cid in target_ids:
                for sub_p in c.findall(f"{W}p"):
                    pid = sub_p.get(f"{{{W14_NS}}}paraId")
                    if pid:
                        removed_para_ids.add(pid)
                comments_root.remove(c)
                removed_ids.append(cid)
        entries["word/comments.xml"] = etree.tostring(
            comments_root, xml_declaration=True, encoding="UTF-8", standalone=True
        )

    # 2. 清理 word/document.xml 中的批注起止锚点与引用 run，记录受影响段落
    affected_paras: set[int] = set()
    p_index_map = {p_el: idx for idx, p_el in enumerate(paragraphs)}

    def _find_top_para_idx(node: etree._Element) -> int | None:
        cur = node
        while cur is not None:
            if cur in p_index_map:
                return p_index_map[cur]
            cur = cur.getparent()
        return None

    for tag in (f"{W}commentRangeStart", f"{W}commentRangeEnd"):
        for node in list(doc_root.iter(tag)):
            cid = node.get(f"{W}id")
            if cid in target_ids:
                pidx = _find_top_para_idx(node)
                if pidx is not None:
                    affected_paras.add(pidx)
                parent = node.getparent()
                if parent is not None:
                    parent.remove(node)

    for ref in list(doc_root.iter(f"{W}commentReference")):
        cid = ref.get(f"{W}id")
        if cid in target_ids:
            if cid not in removed_ids:
                removed_ids.append(cid)
            pidx = _find_top_para_idx(ref)
            if pidx is not None:
                affected_paras.add(pidx)
            run_el = ref.getparent()
            if run_el is not None and run_el.tag == f"{W}r":
                run_el.remove(ref)
                # 若该 run 除 rPr 外不再包含其他可见内容，整体移除避免留下空 run
                remaining = [ch for ch in run_el if ch.tag != f"{W}rPr"]
                if not remaining:
                    run_parent = run_el.getparent()
                    if run_parent is not None:
                        run_parent.remove(run_el)
            elif run_el is not None:
                run_el.remove(ref)

    entries["word/document.xml"] = etree.tostring(
        doc_root, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    # 3. 同步清理 Office 365 扩展批注文件（如存在），避免线程批注残留
    if removed_para_ids:
        if "word/commentsExtended.xml" in entries:
            ext_root = etree.fromstring(entries["word/commentsExtended.xml"])
            for node in list(ext_root):
                if node.get(f"{{{W15_NS}}}paraId") in removed_para_ids:
                    ext_root.remove(node)
            entries["word/commentsExtended.xml"] = etree.tostring(
                ext_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
        if "word/commentsIds.xml" in entries:
            ids_root = etree.fromstring(entries["word/commentsIds.xml"])
            removed_durable: set[str] = set()
            for node in list(ids_root):
                if node.get(f"{{{W16CID_NS}}}paraId") in removed_para_ids:
                    dur = node.get(f"{{{W16CID_NS}}}durableId")
                    if dur:
                        removed_durable.add(dur)
                    ids_root.remove(node)
            entries["word/commentsIds.xml"] = etree.tostring(
                ids_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            if removed_durable and "word/commentsExtensible.xml" in entries:
                cex_root = etree.fromstring(entries["word/commentsExtensible.xml"])
                for node in list(cex_root):
                    if node.get(f"{{{W16CEX_NS}}}durableId") in removed_durable:
                        cex_root.remove(node)
                entries["word/commentsExtensible.xml"] = etree.tostring(
                    cex_root, xml_declaration=True, encoding="UTF-8", standalone=True
                )

    if not removed_ids:
        return {"deletedIds": [], "deletedCount": 0, "affectedParagraphs": []}

    # 4. 原子写回 zip
    parent = os.path.dirname(abs_path) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=".wps_delcmt_", suffix=".docx", dir=parent)
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for name, data in entries.items():
                zout.writestr(name, data)
        try:
            os.replace(tmp_path, abs_path)
        except PermissionError as exc:
            raise PermissionError(
                f"无法删除批注（文件正被 Word/WPS 锁定），请先关闭文件后重试：{abs_path}"
            ) from exc
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except OSError:
                pass

    return {
        "deletedIds": removed_ids,
        "deletedCount": len(removed_ids),
        "affectedParagraphs": sorted(affected_paras),
    }


class WordStudioEngine:
    """管理文档解析、状态持久化、备份历史、双模式写回与修订处理。"""

    def __init__(self, data_dir: str) -> None:
        self.data_dir = Path(data_dir)
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.backups_root = self.data_dir / "backups"
        self.backups_root.mkdir(parents=True, exist_ok=True)
        self.state_file = self.data_dir / "state.json"

    def _load_state(self) -> dict[str, Any]:
        default = {
            "writeMode": "track_changes",
            "lastOpenedPath": "",
            "recentFiles": [],
            "lastDiffs": {},
        }
        if not self.state_file.exists():
            return default
        try:
            data = json.loads(self.state_file.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                default.update(data)
        except Exception:
            pass
        return default

    def _save_state(self, state: dict[str, Any]) -> None:
        tmp = self.state_file.with_suffix(".tmp")
        tmp.write_text(json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, self.state_file)

    def get_write_mode(self) -> str:
        mode = self._load_state().get("writeMode", "track_changes")
        return mode if mode in ("replace", "track_changes") else "track_changes"

    def set_write_mode(self, mode: str) -> str:
        if mode not in ("replace", "track_changes"):
            raise ValueError("writeMode 仅支持 'replace' 或 'track_changes'")
        state = self._load_state()
        state["writeMode"] = mode
        self._save_state(state)
        return mode

    def get_state_summary(self) -> dict[str, Any]:
        state = self._load_state()
        recents = [p for p in state.get("recentFiles", []) if os.path.isfile(p)]
        return {
            "writeMode": state.get("writeMode", "track_changes"),
            "lastOpenedPath": state.get("lastOpenedPath", ""),
            "recentFiles": recents[:12],
        }

    def record_opened(self, path: str) -> None:
        abs_path = os.path.abspath(path)
        state = self._load_state()
        state["lastOpenedPath"] = abs_path
        recents = [p for p in state.get("recentFiles", []) if os.path.normcase(p) != os.path.normcase(abs_path)]
        recents.insert(0, abs_path)
        state["recentFiles"] = recents[:15]
        self._save_state(state)

    def _record_last_diffs(self, path: str, diff_map: dict[int, dict[str, Any]]) -> None:
        state = self._load_state()
        h = _doc_hash(path)
        diffs = state.setdefault("lastDiffs", {})
        diffs[h] = {
            "updatedAt": _local_now_str(),
            "paragraphs": {str(k): v for k, v in diff_map.items()},
        }
        # 仅保留最近 10 个文档的 diff 缓存
        if len(diffs) > 10:
            for old_key in list(diffs.keys())[:-10]:
                diffs.pop(old_key, None)
        self._save_state(state)

    def _get_last_diffs(self, path: str) -> dict[str, Any]:
        state = self._load_state()
        return state.get("lastDiffs", {}).get(_doc_hash(path), {})

    def create_backup(self, path: str, summary: str, mode: str = "") -> dict[str, Any]:
        abs_path = os.path.abspath(path)
        doc_dir = self.backups_root / _doc_hash(abs_path)
        doc_dir.mkdir(parents=True, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:19]
        backup_id = ts
        backup_file = doc_dir / f"{backup_id}.docx"
        shutil.copy2(abs_path, backup_file)

        index_file = doc_dir / "index.json"
        entries: list[dict[str, Any]] = []
        if index_file.exists():
            try:
                entries = json.loads(index_file.read_text(encoding="utf-8"))
            except Exception:
                entries = []
        entry = {
            "id": backup_id,
            "time": _local_now_str(),
            "summary": summary or "修改前自动快照",
            "mode": mode,
            "size": backup_file.stat().st_size,
        }
        entries.insert(0, entry)

        # 最多保留 30 份历史快照
        for stale in entries[30:]:
            stale_file = doc_dir / f"{stale['id']}.docx"
            if stale_file.exists():
                try:
                    stale_file.unlink()
                except OSError:
                    pass
        entries = entries[:30]
        index_file.write_text(json.dumps(entries, ensure_ascii=False, indent=2), encoding="utf-8")
        return entry

    def list_backups(self, path: str) -> list[dict[str, Any]]:
        doc_dir = self.backups_root / _doc_hash(path)
        index_file = doc_dir / "index.json"
        if not index_file.exists():
            return []
        try:
            entries = json.loads(index_file.read_text(encoding="utf-8"))
            return [e for e in entries if (doc_dir / f"{e['id']}.docx").exists()]
        except Exception:
            return []

    def restore_backup(self, path: str, backup_id: str = "") -> dict[str, Any]:
        abs_path = os.path.abspath(path)
        backups = self.list_backups(abs_path)
        if not backups:
            raise FileNotFoundError("当前文档暂无可回滚的历史备份快照。")
        target = backups[0] if not backup_id else next((b for b in backups if b["id"] == backup_id), None)
        if target is None:
            raise FileNotFoundError(f"未找到指定快照：{backup_id}")

        # 回滚前先保存当前状态，防止误回滚
        self.create_backup(abs_path, f"回滚至 {target['time']} 前的安全快照", mode="restore")

        src = self.backups_root / _doc_hash(abs_path) / f"{target['id']}.docx"
        parent = os.path.dirname(abs_path) or "."
        fd, tmp_path = tempfile.mkstemp(prefix=".wps_rst_", suffix=".docx", dir=parent)
        os.close(fd)
        try:
            shutil.copy2(src, tmp_path)
            try:
                os.replace(tmp_path, abs_path)
            except PermissionError as exc:
                raise PermissionError(
                    f"无法回滚文件（正被 Word/WPS 占用锁定），请先关闭文件后重试：{abs_path}"
                ) from exc
        finally:
            if os.path.exists(tmp_path):
                try:
                    os.remove(tmp_path)
                except OSError:
                    pass
        # 清理旧 diff 标记
        self._record_last_diffs(abs_path, {})
        return target

    def parse_document(self, path: str, max_blocks: int = 1200) -> dict[str, Any]:
        """解析 .docx 为结构化视图数据（段落、表格、大纲、批注、修订、字数、备份列表）。"""
        abs_path = os.path.abspath(path)
        if not os.path.isfile(abs_path):
            raise FileNotFoundError(f"文件不存在：{abs_path}")
        if not abs_path.lower().endswith(".docx"):
            raise ValueError("目前仅支持 .docx 格式（旧版 .doc 请先在 Word 中另存为 .docx）")

        doc = Document(abs_path)
        comments_map = _read_comments_map(abs_path)
        image_rels_map = _read_image_rels_map(abs_path)
        self.record_opened(abs_path)

        blocks: list[dict[str, Any]] = []
        outline: list[dict[str, Any]] = []
        all_texts: list[str] = []

        para_idx = 0
        table_idx = 0
        revision_para_count = 0
        total_comments = len(comments_map)
        total_images = 0

        # 建立 style_id -> style_name 映射
        style_map: dict[str, str] = {}
        try:
            for st in doc.styles:
                if st.style_id:
                    style_map[st.style_id] = st.name or st.style_id
        except Exception:
            pass

        body = doc.element.body
        for child in body:
            if child.tag == f"{W}p":
                style_name = ""
                p_pr = child.find(f"{W}pPr")
                is_list = False
                if p_pr is not None:
                    ps = p_pr.find(f"{W}pStyle")
                    if ps is not None:
                        sid = ps.get(f"{W}val") or ""
                        style_name = style_map.get(sid, sid)
                    is_list = p_pr.find(f"{W}numPr") is not None

                visible_text, segments, has_revs = _extract_paragraph_segments(child)
                heading_level = _extract_heading_level(child, style_name)
                alignment = _extract_alignment(child)
                has_formula = (
                    child.find(f".//{M}oMath") is not None
                    or child.find(f".//{M}oMathPara") is not None
                )
                para_images = _extract_images_from_element(child, image_rels_map)
                has_image = bool(para_images) or (
                    child.find(f".//{W}drawing") is not None
                    or child.find(f".//{W}pict") is not None
                )
                total_images += len(para_images)

                # 收集该段落关联的批注
                para_comment_ids: list[str] = []
                for ref in child.iter(f"{W}commentReference"):
                    cid = ref.get(f"{W}id")
                    if cid and cid not in para_comment_ids:
                        para_comment_ids.append(cid)
                for rs in child.iter(f"{W}commentRangeStart"):
                    cid = rs.get(f"{W}id")
                    if cid and cid not in para_comment_ids:
                        para_comment_ids.append(cid)
                para_comments = [comments_map[cid] for cid in para_comment_ids if cid in comments_map]

                if has_revs:
                    revision_para_count += 1
                if visible_text.strip():
                    all_texts.append(visible_text)

                if heading_level > 0 and visible_text.strip():
                    outline.append(
                        {
                            "paraIndex": para_idx,
                            "level": heading_level,
                            "text": visible_text.strip()[:120],
                        }
                    )

                if len(blocks) < max_blocks:
                    blocks.append(
                        {
                            "kind": "paragraph",
                            "paraIndex": para_idx,
                            "text": visible_text,
                            "style": style_name or "Normal",
                            "headingLevel": heading_level,
                            "isList": is_list,
                            "alignment": alignment,
                            "hasFormula": has_formula,
                            "hasImage": has_image,
                            "images": para_images,
                            "hasRevisions": has_revs,
                            "segments": segments if has_revs else [],
                            "comments": para_comments,
                        }
                    )
                para_idx += 1

            elif child.tag == f"{W}tbl":
                rows_data: list[list[str]] = []
                cell_images: dict[str, list[dict[str, Any]]] = {}
                for r_i, tr in enumerate(child.findall(f"{W}tr")):
                    row_cells: list[str] = []
                    for c_i, tc in enumerate(tr.findall(f"{W}tc")):
                        cell_paras = []
                        for cp in tc.findall(f"{W}p"):
                            ctext, _, _ = _extract_paragraph_segments(cp)
                            if ctext.strip():
                                cell_paras.append(ctext.strip())
                        cell_str = "\n".join(cell_paras)
                        row_cells.append(cell_str)
                        if cell_str:
                            all_texts.append(cell_str)
                        if r_i < 40:
                            c_imgs = _extract_images_from_element(tc, image_rels_map)
                            if c_imgs:
                                cell_images[f"{r_i},{c_i}"] = c_imgs
                                total_images += len(c_imgs)
                    rows_data.append(row_cells)

                if len(blocks) < max_blocks:
                    blocks.append(
                        {
                            "kind": "table",
                            "tableIndex": table_idx,
                            "rowCount": len(rows_data),
                            "colCount": max((len(r) for r in rows_data), default=0),
                            "rows": rows_data[:40],
                            "cellImages": cell_images,
                            "truncatedRows": len(rows_data) > 40,
                        }
                    )
                table_idx += 1

        stats = _count_words("\n".join(all_texts))
        stats.update(
            {
                "paragraphCount": para_idx,
                "tableCount": table_idx,
                "commentCount": total_comments,
                "revisionParagraphCount": revision_para_count,
                "imageCount": total_images,
            }
        )

        stat = os.stat(abs_path)
        return {
            "path": abs_path,
            "fileName": os.path.basename(abs_path),
            "modifiedAt": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
            "fileSize": stat.st_size,
            "writeMode": self.get_write_mode(),
            "stats": stats,
            "outline": outline,
            "blocks": blocks,
            "truncatedBlocks": (para_idx + table_idx) > max_blocks,
            "backups": self.list_backups(abs_path)[:15],
            "lastDiffs": self._get_last_diffs(abs_path),
            "recentFiles": self.get_state_summary()["recentFiles"],
        }

    def read_paragraphs_range(
        self, path: str, start_index: int = 0, end_index: int = -1
    ) -> dict[str, Any]:
        """按范围读取段落（给 Agent 精准省 token 读论文用）。"""
        data = self.parse_document(path, max_blocks=100000)
        paras = [b for b in data["blocks"] if b["kind"] == "paragraph"]
        total = len(paras)
        s = max(0, start_index)
        e = total - 1 if end_index < 0 else min(total - 1, end_index)
        sliced = paras[s : e + 1] if s <= e else []
        return {
            "path": data["path"],
            "fileName": data["fileName"],
            "totalParagraphs": total,
            "range": [s, e],
            "writeMode": data["writeMode"],
            "stats": data["stats"],
            "outline": data["outline"],
            "paragraphs": sliced,
        }

    def search_document(self, path: str, query: str) -> list[dict[str, Any]]:
        data = self.parse_document(path, max_blocks=100000)
        q = query.strip().lower()
        if not q:
            return []
        hits: list[dict[str, Any]] = []
        for b in data["blocks"]:
            if b["kind"] == "paragraph":
                if q in b["text"].lower():
                    hits.append(
                        {
                            "kind": "paragraph",
                            "paraIndex": b["paraIndex"],
                            "style": b["style"],
                            "text": b["text"],
                        }
                    )
            elif b["kind"] == "table":
                for r_idx, row in enumerate(b["rows"]):
                    for c_idx, cell in enumerate(row):
                        if q in cell.lower():
                            hits.append(
                                {
                                    "kind": "table",
                                    "tableIndex": b["tableIndex"],
                                    "row": r_idx,
                                    "col": c_idx,
                                    "text": cell,
                                }
                            )
        return hits[:50]

    def edit_paragraphs(
        self,
        path: str,
        edits: list[dict[str, Any]],
        mode: str = "auto",
        summary: str = "",
        author: str = DEFAULT_AUTHOR,
    ) -> dict[str, Any]:
        """批量无损写回段落，支持 replace（直接替换）与 track_changes（Word 原生修订痕迹），并可附带批注。"""
        abs_path = os.path.abspath(path)
        if not os.path.isfile(abs_path):
            raise FileNotFoundError(f"文件不存在：{abs_path}")
        if not edits:
            raise ValueError("edits 不能为空")

        effective_mode = self.get_write_mode() if mode == "auto" else mode
        if effective_mode not in ("replace", "track_changes"):
            raise ValueError(f"不支持的写回模式：{effective_mode}")

        backup = self.create_backup(
            abs_path,
            summary or f"AI 修改 {len(edits)} 个段落",
            mode=effective_mode,
        )

        doc = Document(abs_path)
        body = doc.element.body
        paragraphs = body.findall(f"{W}p")
        next_rev_id = _get_max_rev_id(doc.element) + 1
        now_iso = _utc_now_iso()

        results: list[dict[str, Any]] = []
        diff_cache: dict[int, dict[str, Any]] = {}
        pending_comments: list[dict[str, Any]] = []

        for item in edits:
            pidx = int(item["para_index"])
            new_text = str(item["new_text"])
            comment_text = str(item.get("comment") or "").strip()

            if pidx < 0 or pidx >= len(paragraphs):
                raise IndexError(f"段落索引 #{pidx} 超出范围（文档共 {len(paragraphs)} 段）")

            p_el = paragraphs[pidx]
            old_text, _, _ = _extract_paragraph_segments(p_el)
            rpr = _find_template_rpr(p_el)
            has_formula = (
                p_el.find(f".//{M}oMath") is not None
                or p_el.find(f".//{M}oMathPara") is not None
            )

            diff_segs = compute_inline_diff(old_text, new_text)
            _strip_paragraph_text_nodes(p_el)

            new_nodes: list[etree._Element] = []
            if effective_mode == "replace":
                new_nodes.append(_make_run(new_text, rpr, deleted=False))
            else:
                for seg in diff_segs:
                    st = seg["type"]
                    txt = seg["text"]
                    if st == "equal":
                        new_nodes.append(_make_run(txt, rpr, deleted=False))
                    elif st == "del":
                        del_el = etree.Element(
                            f"{W}del",
                            {
                                f"{W}id": str(next_rev_id),
                                f"{W}author": author,
                                f"{W}date": now_iso,
                            },
                        )
                        next_rev_id += 1
                        del_el.append(_make_run(txt, rpr, deleted=True))
                        new_nodes.append(del_el)
                    elif st == "ins":
                        ins_el = etree.Element(
                            f"{W}ins",
                            {
                                f"{W}id": str(next_rev_id),
                                f"{W}author": author,
                                f"{W}date": now_iso,
                            },
                        )
                        next_rev_id += 1
                        ins_el.append(_make_run(txt, rpr, deleted=False))
                        new_nodes.append(ins_el)

            _insert_before_comment_end(p_el, new_nodes)

            if comment_text:
                pending_comments.append({"para_index": pidx, "text": comment_text})

            diff_cache[pidx] = {
                "mode": effective_mode,
                "oldText": old_text,
                "newText": new_text,
                "segments": diff_segs,
            }
            results.append(
                {
                    "paraIndex": pidx,
                    "mode": effective_mode,
                    "oldLength": len(old_text),
                    "newLength": len(new_text),
                    "hasFormulaNotice": has_formula,
                }
            )

        _save_doc_atomic(doc, abs_path)

        added_comments: list[dict[str, Any]] = []
        if pending_comments:
            added_comments = _append_ooxml_comments(abs_path, pending_comments, author=author)

        self._record_last_diffs(abs_path, diff_cache)
        return {
            "path": abs_path,
            "mode": effective_mode,
            "backup": backup,
            "updatedCount": len(results),
            "updatedParagraphs": [r["paraIndex"] for r in results],
            "details": results,
            "addedComments": added_comments,
        }

    def add_comments(
        self, path: str, comments: list[dict[str, Any]], author: str = DEFAULT_AUTHOR
    ) -> dict[str, Any]:
        abs_path = os.path.abspath(path)
        if not os.path.isfile(abs_path):
            raise FileNotFoundError(f"文件不存在：{abs_path}")
        backup = self.create_backup(abs_path, f"添加 {len(comments)} 条 Word 批注", mode="comment")
        added = _append_ooxml_comments(abs_path, comments, author=author)
        return {
            "path": abs_path,
            "backup": backup,
            "addedCount": len(added),
            "addedComments": added,
        }

    def delete_comments(
        self,
        path: str,
        comment_ids: list[str] | None = None,
        para_indices: list[int] | None = None,
        delete_all: bool = False,
    ) -> dict[str, Any]:
        """删除指定 ID、指定段落或全文全部 Word 原生批注，删除前自动创建备份快照。"""
        abs_path = os.path.abspath(path)
        if not os.path.isfile(abs_path):
            raise FileNotFoundError(f"文件不存在：{abs_path}")
        if not delete_all and not comment_ids and not para_indices:
            raise ValueError("请至少提供 comment_ids、para_indices 或将 delete_all 设为 True")

        if delete_all:
            summary = "清空全文 Word 批注"
        elif para_indices:
            p_desc = ", ".join(f"#{i}" for i in para_indices[:4])
            summary = f"删除段落 {p_desc} 的批注"
        else:
            summary = f"删除 {len(comment_ids or [])} 条 Word 批注"

        backup = self.create_backup(abs_path, summary, mode="delete_comment")
        res = _delete_ooxml_comments(
            abs_path,
            comment_ids=comment_ids,
            para_indices=para_indices,
            delete_all=delete_all,
        )
        res["path"] = abs_path
        res["backup"] = backup
        return res

    def insert_paragraph(
        self,
        path: str,
        anchor_para_index: int,
        text: str,
        position: str = "after",
        mode: str = "auto",
        style: str = "",
        author: str = DEFAULT_AUTHOR,
    ) -> dict[str, Any]:
        """在指定段落前/后插入新段落，继承邻近段落样式。"""
        abs_path = os.path.abspath(path)
        if not os.path.isfile(abs_path):
            raise FileNotFoundError(f"文件不存在：{abs_path}")
        effective_mode = self.get_write_mode() if mode == "auto" else mode
        backup = self.create_backup(
            abs_path, f"在段落 #{anchor_para_index} {position} 插入新段落", mode=effective_mode
        )

        doc = Document(abs_path)
        body = doc.element.body
        paragraphs = body.findall(f"{W}p")
        if anchor_para_index < 0 or anchor_para_index >= len(paragraphs):
            raise IndexError(f"锚点段落 #{anchor_para_index} 超出范围")

        anchor_el = paragraphs[anchor_para_index]
        rpr = _find_template_rpr(anchor_el)
        new_p = etree.Element(f"{W}p")

        # 继承段落样式
        if style:
            ppr = etree.SubElement(new_p, f"{W}pPr")
            etree.SubElement(ppr, f"{W}pStyle", {f"{W}val": style})
        else:
            anchor_ppr = anchor_el.find(f"{W}pPr")
            if anchor_ppr is not None:
                new_p.append(copy.deepcopy(anchor_ppr))

        if effective_mode == "track_changes":
            rev_id = str(_get_max_rev_id(doc.element) + 1)
            ins_el = etree.SubElement(
                new_p,
                f"{W}ins",
                {f"{W}id": rev_id, f"{W}author": author, f"{W}date": _utc_now_iso()},
            )
            ins_el.append(_make_run(text, rpr, deleted=False))
        else:
            new_p.append(_make_run(text, rpr, deleted=False))

        body_idx = list(body).index(anchor_el)
        if position == "before":
            body.insert(body_idx, new_p)
            new_para_index = anchor_para_index
        else:
            body.insert(body_idx + 1, new_p)
            new_para_index = anchor_para_index + 1

        _save_doc_atomic(doc, abs_path)
        self._record_last_diffs(
            abs_path,
            {
                new_para_index: {
                    "mode": effective_mode,
                    "oldText": "",
                    "newText": text,
                    "segments": [{"type": "ins", "text": text}],
                }
            },
        )
        return {
            "path": abs_path,
            "mode": effective_mode,
            "backup": backup,
            "insertedParaIndex": new_para_index,
        }

    def edit_table_cell(
        self, path: str, table_index: int, row: int, col: int, new_text: str
    ) -> dict[str, Any]:
        abs_path = os.path.abspath(path)
        if not os.path.isfile(abs_path):
            raise FileNotFoundError(f"文件不存在：{abs_path}")
        backup = self.create_backup(
            abs_path, f"修改表格 #{table_index} ({row},{col})", mode="replace"
        )
        doc = Document(abs_path)
        if table_index < 0 or table_index >= len(doc.tables):
            raise IndexError(f"表格索引 #{table_index} 超出范围（共 {len(doc.tables)} 个表格）")
        tbl = doc.tables[table_index]
        if row < 0 or row >= len(tbl.rows):
            raise IndexError(f"行号 {row} 超出范围")
        if col < 0 or col >= len(tbl.rows[row].cells):
            raise IndexError(f"列号 {col} 超出范围")

        cell = tbl.rows[row].cells[col]
        old_text = cell.text
        if cell.paragraphs:
            p0 = cell.paragraphs[0]._element
            rpr = _find_template_rpr(p0)
            _strip_paragraph_text_nodes(p0)
            p0.append(_make_run(new_text, rpr, deleted=False))
            # 移除多余段落
            for extra_p in cell.paragraphs[1:]:
                extra_p._element.getparent().remove(extra_p._element)
        else:
            cell.text = new_text

        _save_doc_atomic(doc, abs_path)
        return {
            "path": abs_path,
            "tableIndex": table_index,
            "row": row,
            "col": col,
            "oldText": old_text,
            "newText": new_text,
            "backup": backup,
        }

    def resolve_paragraph_revisions(
        self, path: str, para_index: int, action: str
    ) -> dict[str, Any]:
        """在侧边栏直接接受（accept）或拒绝（reject）指定段落的全部 Word 修订痕迹。"""
        if action not in ("accept", "reject"):
            raise ValueError("action 仅支持 'accept' 或 'reject'")
        abs_path = os.path.abspath(path)
        backup = self.create_backup(
            abs_path, f"{'接受' if action == 'accept' else '拒绝'}段落 #{para_index} 修订", mode=action
        )
        doc = Document(abs_path)
        paragraphs = doc.element.body.findall(f"{W}p")
        if para_index < 0 or para_index >= len(paragraphs):
            raise IndexError(f"段落索引 #{para_index} 超出范围")
        p_el = paragraphs[para_index]

        if action == "accept":
            for del_el in list(p_el.findall(f"{W}del")):
                p_el.remove(del_el)
            for ins_el in list(p_el.findall(f"{W}ins")):
                idx = list(p_el).index(ins_el)
                for offset, sub in enumerate(list(ins_el)):
                    p_el.insert(idx + offset, sub)
                p_el.remove(ins_el)
        else:
            for ins_el in list(p_el.findall(f"{W}ins")):
                p_el.remove(ins_el)
            for del_el in list(p_el.findall(f"{W}del")):
                idx = list(p_el).index(del_el)
                for offset, sub in enumerate(list(del_el)):
                    # 将 delText 还原为正常 t
                    for dt in sub.findall(f"{W}delText"):
                        dt.tag = f"{W}t"
                    p_el.insert(idx + offset, sub)
                p_el.remove(del_el)

        _save_doc_atomic(doc, abs_path)
        return {"path": abs_path, "paraIndex": para_index, "action": action, "backup": backup}

    def browse_directory(self, dir_path: str = "") -> dict[str, Any]:
        """浏览本地目录（仅列出子文件夹和 .docx 文件），便于在侧边栏直接点选论文文件。"""
        home = Path.home()
        shortcuts = []
        for label, p in [
            ("桌面", home / "Desktop"),
            ("文档", home / "Documents"),
            ("下载", home / "Downloads"),
            ("主目录", home),
        ]:
            if p.exists():
                shortcuts.append({"label": label, "path": str(p)})

        target = Path(dir_path) if dir_path and os.path.isdir(dir_path) else (home / "Desktop" if (home / "Desktop").exists() else home)
        target = target.resolve()

        dirs: list[dict[str, Any]] = []
        files: list[dict[str, Any]] = []
        try:
            for entry in sorted(target.iterdir(), key=lambda x: (not x.is_dir(), x.name.lower())):
                name = entry.name
                if name.startswith(".") or name.startswith("~$"):
                    continue
                try:
                    if entry.is_dir():
                        dirs.append({"name": name, "path": str(entry)})
                    elif entry.is_file() and name.lower().endswith(".docx"):
                        st = entry.stat()
                        files.append(
                            {
                                "name": name,
                                "path": str(entry),
                                "size": st.st_size,
                                "modifiedAt": datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M"),
                            }
                        )
                except OSError:
                    continue
        except OSError as exc:
            return {
                "currentDir": str(target),
                "parentDir": str(target.parent) if target.parent != target else "",
                "shortcuts": shortcuts,
                "dirs": [],
                "files": [],
                "error": str(exc),
            }

        return {
            "currentDir": str(target),
            "parentDir": str(target.parent) if target.parent != target else "",
            "shortcuts": shortcuts,
            "dirs": dirs[:100],
            "files": files[:100],
        }

    def get_image_data_uri(
        self, path: str, target: str, max_width: int = 960
    ) -> dict[str, Any]:
        """按需从 .docx 内提取图片并智能压缩/转码为浏览器可直接渲染的 data URI。"""
        abs_path = os.path.abspath(path)
        if not os.path.isfile(abs_path):
            raise FileNotFoundError(f"文件不存在：{abs_path}")

        norm_target = target.replace("\\", "/").lstrip("/")
        if not norm_target.startswith("word/") or ".." in norm_target.split("/"):
            raise ValueError(f"非法的文档媒体路径：{target}")

        with zipfile.ZipFile(abs_path, "r") as zf:
            if norm_target not in zf.namelist():
                raise FileNotFoundError(f"文档中未找到图片：{norm_target}")
            raw = zf.read(norm_target)

        ext = posixpath.splitext(norm_target)[1].lstrip(".").lower()
        max_w = max(240, min(2400, int(max_width or 960)))

        # SVG 矢量图直接内联
        if ext == "svg":
            b64 = base64.b64encode(raw).decode("ascii")
            return {
                "target": norm_target,
                "mime": "image/svg+xml",
                "dataUri": f"data:image/svg+xml;base64,{b64}",
                "origWidth": 0,
                "origHeight": 0,
                "width": 0,
                "height": 0,
                "bytes": len(raw),
            }

        try:
            with Image.open(io.BytesIO(raw)) as im:
                orig_w, orig_h = im.size
                direct_mimes = {
                    "png": "image/png",
                    "jpg": "image/jpeg",
                    "jpeg": "image/jpeg",
                    "webp": "image/webp",
                    "gif": "image/gif",
                }
                # 体积适中且宽度未超限的标准 Web 图片直接零损返回
                if ext in direct_mimes and orig_w <= max_w and len(raw) <= 260_000:
                    mime = direct_mimes[ext]
                    b64 = base64.b64encode(raw).decode("ascii")
                    return {
                        "target": norm_target,
                        "mime": mime,
                        "dataUri": f"data:{mime};base64,{b64}",
                        "origWidth": orig_w,
                        "origHeight": orig_h,
                        "width": orig_w,
                        "height": orig_h,
                        "bytes": len(raw),
                    }

                # 缩放与智能压缩（确保清晰度且单张远低于 1 MiB 协议上限）
                work = im
                if orig_w > max_w:
                    ratio = max_w / float(orig_w)
                    new_h = max(1, int(round(orig_h * ratio)))
                    work = im.resize((max_w, new_h), Image.Resampling.LANCZOS)
                out_w, out_h = work.size

                has_alpha = (
                    work.mode in ("RGBA", "LA")
                    or (work.mode == "P" and "transparency" in work.info)
                )

                buf = io.BytesIO()
                if has_alpha:
                    if work.mode != "RGBA":
                        work = work.convert("RGBA")
                    work.save(buf, format="WEBP", quality=88, method=4)
                    mime = "image/webp"
                else:
                    if work.mode != "RGB":
                        work = work.convert("RGB")
                    work.save(buf, format="WEBP", quality=86, method=4)
                    mime = "image/webp"

                out_bytes = buf.getvalue()
                # 兜底：若仍超过 480 KB，适当降质量
                if len(out_bytes) > 480_000:
                    buf = io.BytesIO()
                    work.save(buf, format="WEBP", quality=72, method=4)
                    out_bytes = buf.getvalue()

                b64 = base64.b64encode(out_bytes).decode("ascii")
                return {
                    "target": norm_target,
                    "mime": mime,
                    "dataUri": f"data:{mime};base64,{b64}",
                    "origWidth": orig_w,
                    "origHeight": orig_h,
                    "width": out_w,
                    "height": out_h,
                    "bytes": len(out_bytes),
                }
        except Exception as exc:
            raise ValueError(f"暂无法解码此图片格式（.{ext or 'unknown'}）：{exc}") from exc
