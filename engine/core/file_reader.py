# -*- coding: utf-8 -*-
"""
文件读取模块
- PDF: PyMuPDF 提取文本
- Word: python-docx 提取文本
- 图片: 返回文件路径，上层调 AI 识图
"""


def read_file(filepath: str) -> str:
    """
    根据文件后缀自动选择读取方式，返回文本内容。
    - .pdf → 提取每页文本，合并返回
    - .docx → 提取段落文本，合并返回
    - .png/.jpg/.jpeg/.bmp/.webp → 返回空字符串（识图在外层调用 AI）
    - 其他 → 返回原始文本（如果是纯文本文件）
    """
    ext = filepath.rsplit(".", 1)[-1].lower()

    if ext == "pdf":
        return read_pdf(filepath)
    elif ext == "docx":
        return read_docx(filepath)
    elif ext in ("png", "jpg", "jpeg", "bmp", "webp", "gif"):
        return ""  # 图片由上层调 AI 处理
    else:
        # 尝试当纯文本读
        try:
            with open(filepath, "r", encoding="utf-8") as f:
                return f.read()
        except (UnicodeDecodeError, Exception):
            return f"[无法读取文件: {filepath}]"


def read_pdf(filepath: str) -> str:
    """读取 PDF 全文，每页用 --- 分隔"""
    try:
        import fitz  # PyMuPDF
    except ImportError:
        return "[PDF 读取失败: 请安装 PyMuPDF 库]"

    try:
        doc = fitz.open(filepath)
    except Exception as e:
        return f"[PDF 打开失败: {e}]"

    pages = []
    for page in doc:
        text = page.get_text()
        if text.strip():
            pages.append(text.strip())
    doc.close()

    if not pages:
        return "[PDF 内容为空或无法提取文本]"

    return "\n\n--- 分页 ---\n\n".join(pages)


def read_docx(filepath: str) -> str:
    """读取 Word 文档全文，提取所有段落和表格文本"""
    try:
        from docx import Document
    except ImportError:
        return "[Word 读取失败: 请安装 python-docx 库]"

    try:
        doc = Document(filepath)
    except Exception as e:
        return f"[Word 打开失败: {e}]"

    parts = []

    for para in doc.paragraphs:
        if para.text.strip():
            parts.append(para.text.strip())

    for table in doc.tables:
        for row in table.rows:
            row_text = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
            if row_text:
                parts.append(row_text)

    if not parts:
        return "[Word 文档内容为空]"

    return "\n".join(parts)


def get_file_info(filepath: str) -> dict:
    """返回文件基本信息: 文件名、扩展名、大小"""
    import os
    name = os.path.basename(filepath)
    ext = name.rsplit(".", 1)[-1].lower()
    size = os.path.getsize(filepath)

    info = {
        "name": name,
        "ext": ext,
        "size_bytes": size,
        "size_kb": round(size / 1024, 1),
    }

    # 如果是图片，尝试获取尺寸
    if ext in ("png", "jpg", "jpeg", "bmp", "webp"):
        try:
            from PIL import Image
            with Image.open(filepath) as im:
                info["width"] = im.width
                info["height"] = im.height
        except Exception:
            pass

    return info