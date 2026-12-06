# -*- coding: utf-8 -*-
"""
Word → PDF 打印稿导出（带目录域更新）

工具原来的 PDF 出口只有「手写体」一条路，正式打印稿（宋体/黑体、规范页边距、
Word 自动目录）没有出口。这里补上：用 Word COM 打开 docx，先把目录域和页码域
刷新一遍，再 ExportAsFixedFormat 导出 PDF。

目录页码只有 Word 自己能算，python-docx 写进去的只是域占位符，
所以「更新域 → 导出」必须连在一起做，中间不能让用户手工补页码。
"""

import os
import sys
from datetime import datetime


def _alt_path(path: str) -> str:
    """目标 PDF 被阅读器占用时，换一个带时间戳的文件名。"""
    base, ext = os.path.splitext(path)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    for i in range(1, 30):
        alt = f"{base}_{stamp}{ext}" if i == 1 else f"{base}_{stamp}_{i}{ext}"
        if not os.path.exists(alt):
            return alt
    return f"{base}_{stamp}_x{ext}"


def word_available() -> bool:
    """本机有没有装 Word（COM 能不能起）。"""
    if os.name != "nt":
        return False
    try:
        import win32com.client  # noqa: F401
        return True
    except Exception:
        return False


def update_toc_and_export(
    docx_path: str,
    pdf_path: str | None = None,
    update_toc: bool = True,
    save_docx: bool = True,
    keep_open: bool = False,
) -> dict:
    """
    打开 docx → 更新目录/页码域 → 导出 PDF。

    返回 {'pdf': 实际路径, 'toc_entries': 目录条目数, 'docx': docx 路径,
          'warnings': [...]}
    """
    if not os.path.exists(docx_path):
        raise FileNotFoundError(docx_path)

    import pythoncom
    import win32com.client

    src = os.path.abspath(docx_path)
    if pdf_path is None:
        pdf_path = os.path.splitext(src)[0] + ".pdf"
    out = os.path.abspath(pdf_path)
    if os.path.exists(out):
        try:
            with open(out, "r+b"):
                pass
        except OSError:
            out = _alt_path(out)

    warnings = []
    toc_entries = 0

    pythoncom.CoInitialize()
    app = None
    doc = None
    try:
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = bool(keep_open)
        try:
            app.DisplayAlerts = 0
        except Exception:
            pass
        doc = app.Documents.Open(src, ReadOnly=False, AddToRecentFiles=False)

        doc.Repaginate()
        if update_toc:
            try:
                n = int(doc.TablesOfContents.Count)
            except Exception:
                n = 0
            # 两遍：第一遍把条目填出来并压紧行距，重新分页后第二遍页码才是最终值
            for _pass in range(2):
                for i in range(1, n + 1):
                    try:
                        doc.TablesOfContents(i).Update()
                    except Exception as e:
                        if _pass == 0:
                            warnings.append(f"第 {i} 个目录更新失败：{e}")
                for i in range(1, n + 1):
                    try:
                        pf = doc.TablesOfContents(i).Range.ParagraphFormat
                        pf.LineSpacingRule = 0      # wdLineSpaceSingle
                        pf.SpaceBefore = 0
                        pf.SpaceAfter = 0
                        pf.FirstLineIndent = 0
                    except Exception:
                        pass
                doc.Repaginate()
            if n == 0:
                warnings.append("文档里没有识别到目录域，目录页可能是空的")
                # 没有目录时只刷一次全文档域；有目录时不能调，否则会把
                # 上面刚压好的行距连同目录条目一起重建
                try:
                    doc.Fields.Update()
                except Exception as e:
                    warnings.append(f"域更新不完整：{e}")
            try:
                if n:
                    toc_entries = int(doc.TablesOfContents(1).Range.Paragraphs.Count)
            except Exception:
                pass

        doc.Repaginate()
        if save_docx and update_toc:
            try:
                doc.Save()
            except Exception as e:
                warnings.append(f"docx 回写失败（PDF 仍然会导出）：{e}")

        # wdExportFormatPDF = 17
        doc.ExportAsFixedFormat(
            OutputFileName=out,
            ExportFormat=17,
            OpenAfterExport=False,
            OptimizeFor=0,
            Range=0,
            Item=0,
            IncludeDocProps=True,
            KeepIRM=True,
            CreateBookmarks=1,
            DocStructureTags=True,
            BitmapMissingFonts=True,
            UseISO19005_1=False,
        )
        if not os.path.exists(out) or os.path.getsize(out) < 1024:
            raise RuntimeError("Word 导出的 PDF 为空")
    finally:
        try:
            if doc is not None:
                doc.Close(SaveChanges=0)
                doc = None
        except Exception:
            pass
        try:
            if app is not None:
                app.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

    return {"pdf": out, "docx": src, "toc_entries": toc_entries, "warnings": warnings}


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python -m core.word_pdf_export <docx> [pdf]")
        raise SystemExit(2)
    r = update_toc_and_export(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)
    print("PDF:", r["pdf"])
    print("目录条目:", r["toc_entries"])
    for w in r["warnings"]:
        print("WARN:", w)
