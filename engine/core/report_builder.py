# -*- coding: utf-8 -*-
"""
报告流水线 —— 一次调用产出完整交付物

    content(文本)  ──►  docx（含封面/表格/图表/页码）
                       └─►  手写体 PDF

外部只需调用 build_report()。GUI 与命令行共用同一条链路，保证行为一致。
"""

import os
import re
from datetime import datetime

from core.word_generator import (
    generate_docx, save_docx, RenderOptions, render_content, pop_warnings,
)
from core.config_manager import load_config

# ---------------------------------------------------------------------------
# 手写体 PDF 后端
#
# 必须用**静态 import**：原来写的是 __import__("core.handwrite_reportlab")，
# PyInstaller 静态分析看不到字符串里的模块名，打包后整个模块不会进 exe，
# 运行时报 `No module named 'core.handwrite_reportlab'`，手写 PDF 直接失效。
# 这里改成顶部静态导入，同时把导入失败的原因记下来，便于界面上说人话。
# ---------------------------------------------------------------------------
_HW_BACKENDS = []          # [(名字, 调用函数)]
_HW_IMPORT_ERRORS = []     # 导入失败原因

try:
    from core.handwrite_reportlab import (
        convert_docx_to_handwrite_pdf as _hw_reportlab,
    )
    _HW_BACKENDS.append(("reportlab", _hw_reportlab))
except Exception as _e:                                    # pragma: no cover
    _HW_IMPORT_ERRORS.append(f"reportlab 后端不可用（{_e}）")

try:
    from core.handwrite_pdf_converter import (
        convert_docx_to_handwrite_pdf as _hw_pymupdf,
    )
    _HW_BACKENDS.append(("pymupdf", _hw_pymupdf))
except Exception as _e:                                    # pragma: no cover
    _HW_IMPORT_ERRORS.append(f"pymupdf 后端不可用（{_e}）")


def cover_from_config(config: dict, title=None, subject=None) -> dict | None:
    """从 config.json 里的学生信息构造封面数据；没填任何信息则返回 None。"""
    if not config:
        config = {}
    info = {
        "name": config.get("student_name", ""),
        "sid": config.get("student_id", ""),
        "cls": config.get("student_class", ""),
        "school": config.get("school_name", ""),
        "course": config.get("course_name", ""),
        "teacher": config.get("teacher_name", ""),
        "date": config.get("report_date", ""),
    }
    if not any(str(v).strip() for v in info.values()):
        return None
    info["title"] = title or config.get("report_type", "实验报告")
    if subject:
        info["subject"] = subject
    return info


def _safe_name(text: str, default="报告") -> str:
    text = re.sub(r'[\\/:*?"<>|\r\n\t]', "", str(text or "")).strip()
    text = text.replace("　", "").strip()
    return text[:40] or default


def _alt_path(path: str) -> str:
    """给同一个文件名加时间戳，返回一个大概率没被占用的新路径。"""
    base, ext = os.path.splitext(path)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    for i in range(1, 30):
        alt = f"{base}_{stamp}{ext}" if i == 1 else f"{base}_{stamp}_{i}{ext}"
        if not os.path.exists(alt):
            return alt
    return f"{base}_{stamp}_x{ext}"


def _writable_target(path: str, label: str, warnings: list) -> str:
    """
    目标文件被别的程序占着时（最常见：上一次导出的 PDF 还开在阅读器里），
    直接写会抛 PermissionError [Errno 13]，整份导出就失败了。
    这里先探一次能不能写，不行就自动换成带时间戳的新文件名，并把原因记下来。
    """
    if not os.path.exists(path):
        return path

    try:
        with open(path, "r+b"):
            pass
        return path
    except OSError:
        alt = _alt_path(path)
        warnings.append(
            f"{label}原文件被占用（可能还开在 PDF/Word 里），已另存为「{os.path.basename(alt)}」"
        )
        return alt


def build_report(
    content: str,
    out_dir: str,
    base_name: str = "实验报告",
    title: str = "实验报告",
    cover: dict | None = None,
    auto_chart: bool = True,
    make_docx: bool = True,
    make_handwrite_pdf: bool = False,
    page_numbers: bool = True,
    figure_width_cm: float = 14.5,
    asset_dir: str | None = None,
) -> dict:
    """
    生成报告文件。

    返回 {'docx': path|None, 'pdf': path|None, 'figures': [...],
          'errors': [...], 'warnings': [...]}
    """
    result = {"docx": None, "pdf": None, "figures": [], "errors": [], "warnings": []}

    if not content or not content.strip():
        result["errors"].append("内容为空，未生成任何文件")
        return result

    os.makedirs(out_dir, exist_ok=True)
    # 中间产物（图表 png）默认放在成品的 交付/ 里，会把交付目录弄脏。
    # 传 asset_dir 就能挪到 _work/ 下；图片已经嵌进 docx/pdf，挪走不影响成品。
    fig_root = asset_dir or out_dir
    os.makedirs(fig_root, exist_ok=True)
    fig_dir = os.path.join(fig_root, f"{_safe_name(base_name, '报告')}_图表")
    os.makedirs(fig_dir, exist_ok=True)

    options = RenderOptions(
        cover=cover,
        auto_chart=auto_chart,
        chart_dir=fig_dir,
        figure_width_cm=figure_width_cm,
        page_numbers=page_numbers,
        report_title=title,
    )

    # ── 1) 正文 → docx ──
    docx_path = _writable_target(
        os.path.join(out_dir, f"{_safe_name(base_name, '报告')}.docx"),
        "Word 文档", result["warnings"],
    )
    try:
        pop_warnings()          # 清掉上一次残留
        doc = generate_docx(
            [{"role": "assistant", "content": content}], title=title, options=options
        )
        result["warnings"].extend(pop_warnings())
        try:
            save_docx(doc, docx_path)
        except PermissionError:
            docx_path = _alt_path(docx_path)
            save_docx(doc, docx_path)
            result["warnings"].append(
                f"Word 保存时文件被占用，已另存为「{os.path.basename(docx_path)}」"
            )
        result["docx"] = docx_path
    except Exception as e:
        result["errors"].append(f"Word 生成失败：{e}")
        return result

    try:
        result["figures"] = sorted(
            os.path.join(fig_dir, f) for f in os.listdir(fig_dir) if f.lower().endswith(".png")
        )
    except OSError:
        pass

    # ── 2) docx → 手写体 PDF ──
    if make_handwrite_pdf:
        pdf_path = _writable_target(
            os.path.join(out_dir, f"{_safe_name(base_name, '报告')}_手写体.pdf"),
            "手写体 PDF ", result["warnings"],
        )
        if not _HW_BACKENDS:
            result["errors"].append(
                "手写体 PDF 不可用：" + "；".join(_HW_IMPORT_ERRORS or ["未找到任何后端"])
            )
            return result

        def _render_pdf(target):
            """依次试每个后端，返回 (成功, 错误列表, 实际使用的后端)。"""
            errs = []
            for name, fn in _HW_BACKENDS:
                try:
                    fn(docx_path, output_path=target, title=title)
                    if os.path.exists(target) and os.path.getsize(target) > 1024:
                        return True, errs, name
                    errs.append(f"{name}: 输出文件为空")
                except Exception as e:
                    errs.append(f"{name}: {e}")
                    if isinstance(e, PermissionError):
                        break        # 文件被占用，换后端也没用，直接改名重试
            return False, errs, None

        ok, errs, backend = _render_pdf(pdf_path)
        if not ok and any("Permission denied" in e or "Errno 13" in e for e in errs):
            # 探活之后、真正写入之前又被占用（例如阅读器刚锁上），
            # 换一个带时间戳的文件名再试一次，不让整份导出白跑
            alt = _alt_path(pdf_path)
            ok2, errs2, backend = _render_pdf(alt)
            if ok2:
                ok, pdf_path = True, alt
                result["warnings"].append(
                    f"手写体 PDF 原文件被占用，已另存为「{os.path.basename(alt)}」"
                )
            else:
                errs += errs2

        if ok:
            result["pdf"] = pdf_path
            if backend == "pymupdf":
                result["warnings"].append(
                    "手写体 PDF 走的是简易后备后端：只还原文字，表格和图表不会出现，"
                    "建议检查主后端（reportlab）是否可用"
                )
        else:
            result["errors"].append("手写体 PDF 生成失败（" + "；".join(errs) + "）")

    return result


def build_from_conversation(
    conversation: list,
    out_dir: str,
    base_name: str = "实验报告",
    title: str = "实验报告",
    use_cover: bool = True,
    subject: str = "",
    auto_chart: bool = True,
    make_handwrite_pdf: bool = False,
) -> dict:
    """从对话历史取最后一条 AI 回复生成报告。"""
    content = ""
    for msg in reversed(conversation or []):
        if msg.get("role") == "assistant":
            content = msg.get("content", "")
            break

    cover = None
    if use_cover:
        cover = cover_from_config(load_config(), title=title, subject=subject)

    return build_report(
        content=content,
        out_dir=out_dir,
        base_name=base_name,
        title=title,
        cover=cover,
        auto_chart=auto_chart,
        make_handwrite_pdf=make_handwrite_pdf,
    )
