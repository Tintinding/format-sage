"""PDF：workbuddy-pdf 抽取文本 → 模型重排 Markdown → 文档引擎重建并导出 PDF（同格式进出）。"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

from . import common, edsdk, md


def _pdf_cli() -> str:
    exe = shutil.which("workbuddy-pdf") or shutil.which("workbuddy-pdf.exe")
    if not exe:
        raise RuntimeError("未找到 workbuddy-pdf")
    return exe


def extract_text(path: Path) -> str:
    """用客户端 workbuddy-pdf 抽取纯文本（先复制成 ASCII 临时名：该 CLI 在含中文的路径上会报 cannot read）。"""
    with tempfile.TemporaryDirectory(prefix="formatsage-pdf-") as tmp:
        src = Path(tmp) / "in.pdf"
        shutil.copyfile(path, src)
        out = Path(tmp) / "extract.txt"
        subprocess.run([_pdf_cli(), str(src), str(out), "-f", "txt"], capture_output=True, text=True, timeout=300, encoding="utf-8", errors="replace")
        if not out.is_file():
            raise RuntimeError("workbuddy-pdf 抽取文本失败")
        return out.read_text(encoding="utf-8", errors="replace").replace("\r\n", "\n").replace("\r", "\n")


def extract_data(path: Path) -> tuple[dict, str]:
    text = extract_text(path)
    blocks, info = md.parse_blocks(text)
    structure = {
        "format": "pdf",
        "source_name": path.name,
        "stats": info["stats"],
        "headings": info["headings"],
        "preview": text[:1200],
    }
    return structure, text


def render_pdf(pages_dir: Path, pdf_path: Path) -> dict:
    exe = _pdf_cli()
    pages_dir.mkdir(parents=True, exist_ok=True)
    for stale in pages_dir.glob("*.png"):
        stale.unlink()
    with tempfile.TemporaryDirectory(prefix="formatsage-pdfpng-") as tmp:
        src = Path(tmp) / "in.pdf"
        shutil.copyfile(pdf_path, src)
        out = Path(tmp) / "pages"
        proc = subprocess.run([exe, str(src), str(out), "-f", "png"], capture_output=True, text=True, timeout=300, encoding="utf-8", errors="replace")
        pngs = []
        if out.is_dir():
            for png in sorted(out.glob("*.png")):
                dst = pages_dir / png.name
                shutil.copyfile(png, dst)
                pngs.append(str(dst))
    return {"ok": proc.returncode == 0 and bool(pngs), "pages": len(pngs), "png_pages": pngs, "png_dir": str(pages_dir)}


DEFAULT_STYLES = [
    {"named_style": "HEADING_1", "paragraph_style": {"spacing_before": 18, "spacing_after": 8, "keep_with_next": True, "line_spacing": 1.25, "line_spacing_rule": 1, "jc": "left"},
     "text_style": {"font_size": 18, "bold": True, "font_east_asia": "微软雅黑"}},
    {"named_style": "HEADING_2", "paragraph_style": {"spacing_before": 12, "spacing_after": 6, "keep_with_next": True, "line_spacing": 1.25, "line_spacing_rule": 1},
     "text_style": {"font_size": 14, "bold": True, "font_east_asia": "微软雅黑"}},
    {"named_style": "HEADING_3", "paragraph_style": {"spacing_before": 9, "spacing_after": 4, "keep_with_next": True, "line_spacing": 1.25, "line_spacing_rule": 1},
     "text_style": {"font_size": 12, "bold": True, "font_east_asia": "微软雅黑"}},
]


def build_pdf(markdown_text: str, output_path: Path) -> None:
    """用文档引擎从重排后的 Markdown 重建文档并导出 PDF（零安装）。"""
    with tempfile.TemporaryDirectory(prefix="formatsage-pdfbuild-") as tmp:
        blank = Path(tmp) / "blank.docx"
        fid = edsdk.call_raw("create_doc", {}).get("text", "")
        fid = fid.split("file_id=")[1].split(",")[0].strip() if "file_id=" in fid else ""
        if not fid:
            raise RuntimeError("create_doc 未返回 file_id")
        try:
            for _ in range(30):
                try:
                    edsdk.call("doc_get_outline", {"file_id": fid}, timeout=15)
                    break
                except edsdk.EditorSdkError:
                    import time
                    time.sleep(0.4)
            edsdk.call("save_file", {"file_id": fid, "file_path": str(blank)}, timeout=120)
        finally:
            edsdk.close_quietly(fid)
        work = str(blank)
        edsdk.call("open_file", {"file_path": work, "file_type": "doc", "wait": True}, timeout=300)
        try:
            edsdk.call("doc_insert_markdown", {"file_id": work, "idx": 0, "markdown": markdown_text}, timeout=300)
            edsdk.call("doc_set_document_style", {"file_id": work, "default_text_style": {"font_east_asia": "宋体", "font_ascii": "Times New Roman", "font_size": 10.5},
                                                  "default_paragraph_style": {"line_spacing": 1.5, "line_spacing_rule": 1, "spacing_after": 6}}, timeout=120)
            for item in DEFAULT_STYLES:
                args = {"file_id": work, "named_style_type": item["named_style"], "paragraph_style": item["paragraph_style"], "text_style": item["text_style"]}
                edsdk.call("doc_update_named_style", args, timeout=120)
            edsdk.call("doc_modify_section", {"file_id": work, "section_index": 0, "top_margin": 72, "bottom_margin": 72, "left_margin": 90, "right_margin": 90}, timeout=120)
            tmp_pdf = Path(tmp) / "out.pdf"
            edsdk.call("save_file", {"file_id": work, "file_path": str(tmp_pdf), "output_format": "pdf"}, timeout=300)
            if not tmp_pdf.is_file():
                raise RuntimeError("导出 PDF 失败")
            shutil.copyfile(tmp_pdf, output_path)
        finally:
            edsdk.close_quietly(work)
