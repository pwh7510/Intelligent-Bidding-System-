# -*- coding: utf-8 -*-
"""
多格式招标文件文本提取。

支持：txt/md/json/csv、docx、pdf；Windows 下可选通过 Word COM 读取 .doc。
"""

from __future__ import annotations

import os
import re
import sys
import tempfile
import zipfile
from pathlib import Path


def read_text_from_file(path: str, max_chars: int = 120000) -> str:
    """按扩展名路由到对应解析器，并截断过长文本。"""
    p = Path(path)
    if not p.exists():
        return "文件不存在。"
    ext = p.suffix.lower()

    if ext in {".txt", ".md", ".json", ".csv", ".log"}:
        return p.read_text(encoding="utf-8", errors="ignore")[:max_chars]

    if ext == ".docx":
        return read_docx_text(p)[:max_chars]

    if ext == ".doc":
        return read_doc_text(p)[:max_chars]

    if ext == ".pdf":
        return read_pdf_text(p)[:max_chars]

    return f"暂不支持直接读取该格式：{ext}"


def read_docx_text(path: Path) -> str:
    """读取 .docx：优先 python-docx，失败则解压 document.xml 兜底。"""
    try:
        from docx import Document  # type: ignore

        doc = Document(str(path))
        lines = [p.text for p in doc.paragraphs if (p.text or "").strip()]
        for table in doc.tables:
            for row in table.rows:
                cells = [c.text.strip() for c in row.cells if c.text.strip()]
                if cells:
                    lines.append(" | ".join(cells))
        out = "\n".join(lines).strip()
        if out:
            return out
    except Exception:
        pass

    try:
        with zipfile.ZipFile(path, "r") as zf:
            xml = zf.read("word/document.xml").decode("utf-8", errors="ignore")
        xml = re.sub(r"</w:p>", "\n", xml)
        xml = re.sub(r"<[^>]+>", "", xml)
        xml = (
            xml.replace("&amp;", "&")
            .replace("&lt;", "<")
            .replace("&gt;", ">")
        )
        return xml.strip()
    except Exception:
        return "读取 Word 失败。"


def read_pdf_text(path: Path) -> str:
    """使用 pypdf 提取 PDF 文本。"""
    try:
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(str(path))
        parts = [(pg.extract_text() or "") for pg in reader.pages]
        return "\n".join(parts).strip() or "PDF 可读取但未提取到文本。"
    except Exception:
        return "读取 PDF 失败。请安装 pypdf：pip install pypdf"


def read_doc_text(path: Path) -> str:
    """
    读取 .doc（老版 Word）：
    Windows + 已安装 Word 时通过 COM 临时转 docx 再读取。
    """
    if not sys.platform.startswith("win"):
        return "当前系统不支持直接读取 .doc，请先转换为 .docx 或 .pdf。"
    try:
        import win32com.client  # type: ignore
    except Exception:
        return "读取 .doc 需要安装 pywin32：pip install pywin32（并确保本机安装了 Word）。"

    temp_docx = None
    word = None
    doc = None
    try:
        fd, temp_name = tempfile.mkstemp(suffix=".docx")
        os.close(fd)
        temp_docx = Path(temp_name)

        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(path.resolve()))
        doc.SaveAs(str(temp_docx), 12)  # wdFormatXMLDocument
        doc.Close(False)
        doc = None
        text = read_docx_text(temp_docx).strip()
        return text or "已读取 .doc，但未提取到文本内容。"
    except Exception as e:
        return f"读取 .doc 失败：{e}"
    finally:
        try:
            if doc is not None:
                doc.Close(False)
        except Exception:
            pass
        try:
            if word is not None:
                word.Quit()
        except Exception:
            pass
        try:
            if temp_docx and temp_docx.exists():
                temp_docx.unlink()
        except Exception:
            pass
