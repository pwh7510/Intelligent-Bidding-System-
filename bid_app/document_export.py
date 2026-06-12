# -*- coding: utf-8 -*-
"""
投标 Word 文档导出排版。

按常见标书版式：章标题黑体居中、条标题黑体、正文宋体小四、首行缩进、固定行距。
"""

from __future__ import annotations

import re

_RE_DOCX_SECTION_CN = re.compile(r"^[一二三四五六七八九十百千〇零]+、\s*\S")
_RE_DOCX_SECTION_PAREN = re.compile(r"^（[一二三四五六七八九十〇零\d]+）\s*\S")
_RE_DOCX_CHAPTER_HEAD = re.compile(r"^第[0-9一二三四五六七八九十百千]+章")


def _set_run_font(run, east_asia: str, size_pt: float, *, bold: bool = False) -> None:
    from docx.oxml.ns import qn  # type: ignore
    from docx.shared import Pt  # type: ignore

    run.font.bold = bold
    run.font.size = Pt(size_pt)
    run.font.name = east_asia
    try:
        run._element.rPr.rFonts.set(qn("w:eastAsia"), east_asia)  # type: ignore[attr-defined]
    except Exception:
        pass


def configure_bid_document(doc) -> None:
    """设置 A4 页面与常用页边距。"""
    from docx.shared import Cm  # type: ignore

    sec = doc.sections[0]
    sec.page_height = Cm(29.7)
    sec.page_width = Cm(21.0)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.17)
    sec.right_margin = Cm(3.17)


def strip_leading_chapter_title(body: str, chapter_title: str) -> str:
    """正文若重复首行章标题，导出时去掉避免双标题。"""
    if not (body and chapter_title):
        return body
    lines = body.splitlines()
    if not lines:
        return body
    first = lines[0].strip().lstrip("#").strip()
    if first == chapter_title.strip():
        return "\n".join(lines[1:]).strip()
    return body


def _line_is_section_heading(line: str) -> bool:
    s = line.strip().lstrip("#").strip()
    if not s:
        return False
    if _RE_DOCX_SECTION_CN.match(s) or _RE_DOCX_SECTION_PAREN.match(s):
        return True
    return False


def add_chapter_title_paragraph(doc, title: str) -> None:
    """章标题：黑体 16pt 居中。"""
    from docx.enum.text import WD_ALIGN_PARAGRAPH  # type: ignore
    from docx.shared import Pt  # type: ignore

    p = doc.add_paragraph()
    run = p.add_run(title.strip())
    _set_run_font(run, "黑体", 16.0, bold=True)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.space_before = Pt(12)
    pf.space_after = Pt(12)
    pf.first_line_indent = None


def _add_section_heading_paragraph(doc, text: str) -> None:
    from docx.shared import Pt  # type: ignore

    p = doc.add_paragraph()
    run = p.add_run(text.strip())
    _set_run_font(run, "黑体", 12.0, bold=True)
    pf = p.paragraph_format
    pf.first_line_indent = None
    pf.space_before = Pt(6)
    pf.space_after = Pt(3)


def _add_body_paragraph_with_breaks(doc, text: str) -> None:
    """正文：宋体 12pt、首行缩进 2 字、行距 28 磅。"""
    from docx.enum.text import WD_BREAK, WD_LINE_SPACING  # type: ignore
    from docx.shared import Pt  # type: ignore

    text = text.replace("\r\n", "\n").strip()
    if not text:
        return
    lines = text.split("\n")
    p = doc.add_paragraph()
    for i, ln in enumerate(lines):
        part = ln.strip()
        if i > 0:
            p.add_run().add_break(WD_BREAK.LINE)
        if part:
            r = p.add_run(part)
            _set_run_font(r, "宋体", 12.0, bold=False)
    pf = p.paragraph_format
    pf.first_line_indent = Pt(24)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(28)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)


def append_chapter_body_to_doc(doc, body: str) -> None:
    """按空行分段写入章节正文，自动识别条标题层级。"""
    blocks = [b.strip() for b in body.split("\n\n") if b.strip()]
    for block in blocks:
        lines = [ln.rstrip() for ln in block.split("\n")]
        while lines and not lines[0].strip():
            lines.pop(0)
        while lines and not lines[-1].strip():
            lines.pop()
        if not lines:
            continue
        first = lines[0].strip().lstrip("#").strip()
        rest_joined = "\n".join(lines[1:]).strip()

        if _line_is_section_heading(first):
            _add_section_heading_paragraph(doc, first)
            if rest_joined:
                _add_body_paragraph_with_breaks(doc, rest_joined)
            continue

        if _RE_DOCX_CHAPTER_HEAD.match(first) and not rest_joined:
            continue

        whole = "\n".join(lines).strip()
        _add_body_paragraph_with_breaks(doc, whole)
