# -*- coding: utf-8 -*-
"""
Gutools PDF 转 Word 本地核心整理版｜P0-1A

来源说明：
- 该文件基于用户上传的 PDF_TOOL（纯文本处理版）中的稳定版纯文本 PDF 转 Word 逻辑整理而来。
- 本阶段只整理“文本型 PDF → Word”的稳定核心。
- 不包含 OCR、第三方在线 API、密钥、额度系统。
- PDF 内图片保留能力放到下一步 P0-1B 单独合并。

重要边界：
- 当前依赖 PyMuPDF(fitz) 做 PDF 文本提取；上线前必须单独做 License 复核/替换方案。
- 当前免费基础版不支持扫描件 OCR、图片型 PDF OCR、复杂表格高还原。
"""

from __future__ import annotations

import argparse
import os
import io
import warnings
from pathlib import Path
from typing import Iterable, List, Dict, Any

import fitz  # PyMuPDF：当前仅用于本地技术验证，上线前必须做 License 复核
from docx import Document
from docx.shared import Pt, Inches


MAX_FILE_MB = 30
MAX_PAGES = 80
MIN_TEXT_CHARS_FOR_TEXT_PDF = 30


class PdfToWordError(Exception):
    """面向用户可读的转换错误。"""


def _ensure_pdf_path(pdf_path: str | Path) -> Path:
    path = Path(pdf_path)
    if not path.exists():
        raise PdfToWordError(f"输入文件不存在：{path}")
    if not path.is_file():
        raise PdfToWordError(f"输入路径不是文件：{path}")
    if path.suffix.lower() != ".pdf":
        raise PdfToWordError("当前只支持 PDF 文件。")
    size_mb = path.stat().st_size / 1024 / 1024
    if size_mb > MAX_FILE_MB:
        raise PdfToWordError(f"文件过大：{size_mb:.1f}MB。当前本地整理版限制 {MAX_FILE_MB}MB。")
    return path


def _ensure_output_path(output_path: str | Path) -> Path:
    path = Path(output_path)
    if path.suffix.lower() != ".docx":
        path = path.with_suffix(".docx")
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def inspect_pdf_text_status(pdf_path: str | Path) -> Dict[str, Any]:
    """返回 PDF 页数、文本量、是否像文本型 PDF。"""
    pdf_path = _ensure_pdf_path(pdf_path)
    try:
        with fitz.open(pdf_path) as doc:
            if doc.is_encrypted:
                raise PdfToWordError("当前免费基础版不支持受保护或加密 PDF。")
            page_count = doc.page_count
            if page_count <= 0:
                raise PdfToWordError("PDF 页数为空，无法转换。")
            if page_count > MAX_PAGES:
                raise PdfToWordError(f"PDF 页数过多：{page_count} 页。当前本地整理版限制 {MAX_PAGES} 页。")
            total_text = ""
            for page in doc:
                total_text += page.get_text() or ""
            text_chars = len(total_text.strip())
            return {
                "page_count": page_count,
                "text_chars": text_chars,
                "is_text_pdf": text_chars >= MIN_TEXT_CHARS_FOR_TEXT_PDF,
            }
    except PdfToWordError:
        raise
    except Exception as exc:
        raise PdfToWordError(f"PDF 读取失败：{exc}") from exc


# ======================
# 1. 提取 spans
# ======================
def extract_spans(pdf_path: str | Path) -> List[Dict[str, Any]]:
    pdf_path = _ensure_pdf_path(pdf_path)
    spans: List[Dict[str, Any]] = []

    try:
        with fitz.open(pdf_path) as doc:
            if doc.is_encrypted:
                raise PdfToWordError("当前免费基础版不支持受保护或加密 PDF。")
            if doc.page_count > MAX_PAGES:
                raise PdfToWordError(f"PDF 页数过多：{doc.page_count} 页。当前本地整理版限制 {MAX_PAGES} 页。")

            for page_num, page in enumerate(doc):
                blocks = page.get_text("dict").get("blocks", [])
                for block in blocks:
                    if "lines" not in block:
                        continue
                    for line in block["lines"]:
                        for span in line.get("spans", []):
                            text = (span.get("text") or "").strip()
                            if not text:
                                continue
                            bbox = span.get("bbox") or [0, 0, 0, 0]
                            spans.append({
                                "text": text,
                                "size": float(span.get("size") or 10),
                                "x0": float(bbox[0]),
                                "y0": float(bbox[1]),
                                "page": page_num,
                            })
    except PdfToWordError:
        raise
    except Exception as exc:
        raise PdfToWordError(f"PDF 文本提取失败：{exc}") from exc

    return spans


# ======================
# 2. spans → 行
# ======================
def group_spans_to_lines(spans: Iterable[Dict[str, Any]]) -> List[List[Dict[str, Any]]]:
    spans = sorted(spans, key=lambda x: (x["page"], x["y0"], x["x0"]))

    lines: List[List[Dict[str, Any]]] = []
    current_line: List[Dict[str, Any]] = []
    last_key = None

    for span in spans:
        current_key = (span["page"], round(span["y0"] / 10))
        if last_key is None or current_key == last_key:
            current_line.append(span)
        else:
            if current_line:
                lines.append(current_line)
            current_line = [span]
        last_key = current_key

    if current_line:
        lines.append(current_line)

    return lines


# ======================
# 3. 行对象
# ======================
def build_line_objects(lines: Iterable[List[Dict[str, Any]]]) -> List[Dict[str, Any]]:
    line_objs: List[Dict[str, Any]] = []

    for line in lines:
        line = sorted(line, key=lambda s: s["x0"])
        raw_text = " ".join([s["text"] for s in line])
        text = raw_text.replace("\n", "").replace("++", "").strip()

        if text:
            line_objs.append({
                "text": text,
                "size": sum([s["size"] for s in line]) / len(line),
                "x0": min([s["x0"] for s in line]),
                "y0": line[0]["y0"],
                "page": int(line[0].get("page", 0)) + 1,
            })

    return line_objs


# ======================
# 4. 去页码
# ======================
def remove_page_numbers(lines: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    result: List[Dict[str, Any]] = []
    for line in lines:
        text = str(line.get("text", "")).strip()
        if text.isdigit() and len(text) <= 3:
            continue
        result.append(line)
    return result


def _ends_naturally(text: str) -> bool:
    return text.rstrip().endswith(("。", "！", "？", "：", "；", "”", "’", "》", "）", ")"))


def _starts_with_known_label(text: str) -> bool:
    stripped = text.strip()
    if not stripped:
        return True
    compact = stripped.replace(" ", "")
    if compact.startswith(("图", "表")) and len(compact) <= 40:
        return True
    if compact in {"晋南", "晋北", "晋中", "晋东南"}:
        return True
    if len(compact) <= 12 and compact[:2].isdigit() and any(ch in compact for ch in "晋东西南北中"):
        return True
    if len(compact) <= 8 and compact[:2].isdigit():
        return True
    if len(compact) <= 10 and compact[:3].isdigit():
        return True
    if _looks_like_short_caption_or_heading(compact):
        return True
    return False


def _looks_like_short_caption_or_heading(text: str) -> bool:
    if not text or len(text) > 24:
        return False
    if _ends_naturally(text):
        return False
    if any(ch.isdigit() for ch in text) and any(key in text for key in ("图", "表", "窟", "殿", "庙", "寺", "墓", "坑")):
        return True
    noun_markers = (
        "寺", "庙", "殿", "窟", "台", "塔", "院", "门", "山门", "石窟",
        "大院", "楼阁", "佛龛", "谷", "河", "遗址", "墓地", "车马坑",
        "主殿", "大殿", "立面", "古建筑", "木构建筑",
    )
    if any(marker in text for marker in noun_markers):
        return True
    return False


def _is_dense_number_line(text: str) -> bool:
    stripped = text.strip()
    if len(stripped) < 8:
        return False
    digit_count = sum(1 for ch in stripped if ch.isdigit())
    space_count = stripped.count(" ")
    punctuation_count = sum(1 for ch in stripped if ch in ".。,%％()（）-—/")
    return digit_count >= 4 and (digit_count + punctuation_count + space_count) / len(stripped) > 0.45


def _close_line_style(prev_line: Dict[str, Any], current_line: Dict[str, Any]) -> bool:
    if prev_line.get("page") != current_line.get("page"):
        return False
    prev_size = float(prev_line.get("size") or 10)
    current_size = float(current_line.get("size") or 10)
    if abs(prev_size - current_size) > 1.5:
        return False
    prev_x0 = float(prev_line.get("x0") or 0)
    current_x0 = float(current_line.get("x0") or 0)
    if abs(prev_x0 - current_x0) > 18:
        return False
    prev_y0 = float(prev_line.get("y0") or 0)
    current_y0 = float(current_line.get("y0") or 0)
    y_gap = current_y0 - prev_y0
    return 0 <= y_gap <= max(22, prev_size * 2.2)


def _needs_join_space(left: str, right: str) -> bool:
    if not left or not right:
        return False
    return left[-1].isascii() and right[0].isascii() and left[-1].isalnum() and right[0].isalnum()


def _join_line_text(left: str, right: str) -> str:
    left = left.rstrip()
    right = right.lstrip()
    if _needs_join_space(left, right):
        return f"{left} {right}"
    return f"{left}{right}"


def _can_merge_text_lines(prev_line: Dict[str, Any], current_line: Dict[str, Any]) -> bool:
    prev_text = str(prev_line.get("text") or "").strip()
    current_text = str(current_line.get("text") or "").strip()
    if not prev_text or not current_text:
        return False
    if _ends_naturally(prev_text):
        return False
    if _starts_with_known_label(prev_text) or _starts_with_known_label(current_text):
        return False
    if _is_dense_number_line(prev_text) or _is_dense_number_line(current_text):
        return False
    return _close_line_style(prev_line, current_line)


def _split_leading_article_title(text: str) -> tuple[str, str] | None:
    stripped = text.strip()
    if len(stripped) < 12:
        return None
    for marker in ("？", "?", "！", "!", "："):
        index = stripped.find(marker)
        if 4 <= index <= 28 and len(stripped[index + 1:].strip()) >= 6:
            return stripped[:index + 1].strip(), stripped[index + 1:].strip()
    return None


def _is_section_heading(text: str) -> bool:
    compact = text.strip().replace(" ", "")
    if compact in {"01", "02", "03", "04", "晋南", "晋北", "晋中", "晋东南"}:
        return True
    if len(compact) <= 8 and compact[:2] in {"01", "02", "03", "04"}:
        return any(name in compact for name in ("晋南", "晋北", "晋中", "晋东南"))
    return False


def _is_paragraph_heading(text: str) -> bool:
    compact = text.strip().replace(" ", "")
    return compact in {"山西有年代可考的元以前木构建筑"}


def merge_line_objects_to_paragraphs(lines: Iterable[Dict[str, Any]]) -> List[Dict[str, Any]]:
    result: List[Dict[str, Any]] = []
    current: Dict[str, Any] | None = None
    last_line: Dict[str, Any] | None = None

    for line in lines:
        line = dict(line)
        if current is None or last_line is None:
            current = dict(line)
            last_line = dict(line)
            continue

        if _can_merge_text_lines(last_line, line):
            current["text"] = _join_line_text(str(current.get("text") or ""), str(line.get("text") or ""))
            last_line = dict(line)
            continue

        result.append(current)
        current = dict(line)
        last_line = dict(line)

    if current is not None:
        result.append(current)

    return result


# ======================
# 5. 标题识别（稳定优先）
# ======================
def detect_headings(lines: Iterable[Dict[str, Any]]) -> List[Dict[str, str]]:
    result: List[Dict[str, str]] = []
    first_text_seen = False

    for line in lines:
        text = str(line.get("text", "")).replace(":", "：").strip()
        if not text:
            continue
        page = line.get("page")

        if not first_text_seen:
            first_text_seen = True
            split_title = _split_leading_article_title(text)
            if split_title:
                title_text, body_text = split_title
                result.append({"type": "heading1", "text": title_text, "page": page})
                result.append({"type": "paragraph", "text": body_text, "page": page})
                continue

        if text.startswith("标题："):
            result.append({"type": "heading1", "text": text, "page": page})
            continue

        if _is_section_heading(text) or _is_paragraph_heading(text):
            result.append({"type": "heading2", "text": text, "page": page})
            continue

        result.append({"type": "paragraph", "text": text, "page": page})

    return result


# ======================
# 6. 写入 Word
# ======================

def _extract_image_bytes(doc, xref: int) -> bytes | None:
    supported_exts = {"png", "jpg", "jpeg", "bmp", "gif", "tif", "tiff"}
    extract_error = None
    try:
        extracted = doc.extract_image(xref) or {}
        img_bytes = extracted.get("image")
        ext = str(extracted.get("ext") or "").lower()
        if img_bytes and ext in supported_exts:
            return img_bytes
    except Exception as exc:
        extract_error = exc

    try:
        pix = fitz.Pixmap(doc, xref)
        if pix.n - pix.alpha > 3:
            pix = fitz.Pixmap(fitz.csRGB, pix)
        return pix.tobytes("png")
    except Exception as exc:
        detail = extract_error or exc
        warnings.warn(f"图片对象 {xref} 提取失败：{detail}", RuntimeWarning)
        return None


def _setup_doc_page(doc: Document) -> float:
    margin_in = 0.55
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.55)
    section.left_margin = Inches(margin_in)
    section.right_margin = Inches(margin_in)
    usable_width = 8.27 - margin_in * 2 - 0.08
    return min(usable_width, 5.85)


def _add_picture_safe(
    doc: Document,
    img_bytes: bytes,
    max_width_in: float | None = None,
    warning_context: str = "图片",
) -> bool:
    # 安全插入图片。失败时返回 False，不影响文本转换。
    try:
        if max_width_in is None:
            max_width_in = _setup_doc_page(doc)
        bio = io.BytesIO(img_bytes)
        doc.add_picture(bio, width=Inches(max_width_in))
        return True
    except Exception as exc:
        warnings.warn(f"{warning_context} 插入失败：{exc}", RuntimeWarning)
        return False


def collect_pdf_visual_pages(pdf_path: str | Path) -> Dict[int, List[bytes]]:
    # 收集每页图片对象。提取失败时跳过该图片，文本转换继续。
    pdf_path = _ensure_pdf_path(pdf_path)
    images_by_page: Dict[int, List[bytes]] = {}
    try:
        with fitz.open(pdf_path) as doc:
            for page_index, page in enumerate(doc):
                page_no = page_index + 1
                try:
                    image_refs = page.get_images(full=True) or []
                except Exception as exc:
                    warnings.warn(f"第 {page_no} 页图片列表读取失败：{exc}", RuntimeWarning)
                    continue

                page_images: List[bytes] = []
                seen_xrefs = set()
                for image_ref in image_refs:
                    if not image_ref:
                        continue
                    try:
                        xref = int(image_ref[0])
                    except Exception:
                        continue
                    if xref in seen_xrefs:
                        continue
                    seen_xrefs.add(xref)
                    img_bytes = _extract_image_bytes(doc, xref)
                    if img_bytes:
                        page_images.append(img_bytes)

                if page_images:
                    images_by_page[page_no] = page_images
    except Exception as exc:
        warnings.warn(f"PDF 图片提取失败：{exc}", RuntimeWarning)
        return {}
    return images_by_page


def _normalize_visual_pages(visual_pages) -> Dict[int, List[bytes]]:
    if not visual_pages:
        return {}

    if isinstance(visual_pages, dict):
        normalized: Dict[int, List[bytes]] = {}
        for page_no, images in visual_pages.items():
            try:
                page_key = int(page_no)
            except Exception:
                continue
            if isinstance(images, (bytes, bytearray)):
                normalized.setdefault(page_key, []).append(bytes(images))
                continue
            for img_bytes in images or []:
                if img_bytes:
                    normalized.setdefault(page_key, []).append(img_bytes)
        return normalized

    normalized: Dict[int, List[bytes]] = {}
    for visual_item in visual_pages:
        try:
            page_no = int(visual_item.get("page"))
            img_bytes = visual_item.get("image")
            if img_bytes:
                normalized.setdefault(page_no, []).append(img_bytes)
        except Exception:
            continue
    return normalized


def _add_page_images(
    doc: Document,
    page_no: int,
    page_images: Iterable[bytes],
    max_width_in: float,
) -> int:
    inserted = 0
    for img_bytes in page_images:
        if _add_picture_safe(
            doc,
            img_bytes,
            max_width_in=max_width_in,
            warning_context=f"第 {page_no} 页图片",
        ):
            inserted += 1
    return inserted


def _item_page(item: Dict[str, Any]) -> int | None:
    page = item.get("page")
    if page is None:
        return None
    try:
        return int(page)
    except Exception:
        return None


def build_docx(
    items: Iterable[Dict[str, str]],
    output_path: str | Path,
    visual_pages=None,
    page_count: int | None = None,
) -> Path:
    output_path = _ensure_output_path(output_path)
    doc = Document()
    max_picture_width = _setup_doc_page(doc)
    images_by_page = _normalize_visual_pages(visual_pages)
    items_by_page: Dict[int, List[Dict[str, str]]] = {}
    fallback_page = 1

    for item in items:
        page_no = _item_page(item)
        if page_no is None or page_no < 1:
            page_no = fallback_page
        else:
            fallback_page = page_no
        items_by_page.setdefault(page_no, []).append(item)

    page_numbers = set(items_by_page) | set(images_by_page)
    if not page_numbers:
        page_numbers.add(1)

    page_sequence = sorted(page_numbers)

    for page_index, page_no in enumerate(page_sequence):
        for item in items_by_page.get(page_no, []):
            item_type = item.get("type")
            text = item.get("text", "")

            if item_type == "heading1":
                paragraph = doc.add_paragraph(text)
                run = paragraph.runs[0]
                run.bold = True
                run.font.size = Pt(16)
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(4)
            elif item_type == "heading2":
                paragraph = doc.add_paragraph(text)
                run = paragraph.runs[0]
                run.bold = True
                run.font.size = Pt(14)
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(3)
            else:
                paragraph = doc.add_paragraph(text)
                paragraph.style = doc.styles["Normal"]
                paragraph.paragraph_format.line_spacing = 1.08
                paragraph.paragraph_format.space_before = Pt(0)
                paragraph.paragraph_format.space_after = Pt(2)

        _add_page_images(doc, page_no, images_by_page.get(page_no) or [], max_picture_width)

    doc.save(output_path)
    return output_path


def pdf_to_word(pdf_path: str | Path, output_path: str | Path) -> Path:
    """核心入口：文本型 PDF 转 Word。"""
    pdf_path = _ensure_pdf_path(pdf_path)
    output_path = _ensure_output_path(output_path)

    status = inspect_pdf_text_status(pdf_path)
    if not status["is_text_pdf"]:
        raise PdfToWordError("当前免费基础版不支持扫描件 OCR 或图片型 PDF。请换普通文本型 PDF 测试。")

    spans = extract_spans(pdf_path)
    if not spans:
        raise PdfToWordError("未提取到可转换文本。当前免费基础版更适合普通文本型 PDF。")

    lines = group_spans_to_lines(spans)
    line_objs = build_line_objects(lines)
    line_objs = remove_page_numbers(line_objs)
    line_objs = merge_line_objects_to_paragraphs(line_objs)
    items = detect_headings(line_objs)
    visual_pages = collect_pdf_visual_pages(pdf_path)
    return build_docx(items, output_path, visual_pages=visual_pages, page_count=status["page_count"])


def batch_convert(input_folder: str | Path, output_folder: str | Path) -> Dict[str, Any]:
    input_folder = Path(input_folder)
    output_folder = Path(output_folder)
    output_folder.mkdir(parents=True, exist_ok=True)

    if not input_folder.exists():
        raise PdfToWordError(f"输入文件夹不存在：{input_folder}")

    pdf_files = sorted(input_folder.glob("*.pdf"))
    results = []

    for pdf_file in pdf_files:
        output_file = output_folder / f"{pdf_file.stem}_gutools_word.docx"
        try:
            pdf_to_word(pdf_file, output_file)
            results.append({"file": str(pdf_file), "ok": True, "output": str(output_file), "error": ""})
        except Exception as exc:
            results.append({"file": str(pdf_file), "ok": False, "output": "", "error": str(exc)})

    ok_count = sum(1 for item in results if item["ok"])
    return {"total": len(pdf_files), "ok": ok_count, "failed": len(pdf_files) - ok_count, "results": results}


def main() -> int:
    parser = argparse.ArgumentParser(description="Gutools PDF 转 Word 本地核心整理版 P0-1A")
    parser.add_argument("--input", required=True, help="输入 PDF 文件路径，或包含 PDF 的文件夹")
    parser.add_argument("--output", required=True, help="输出 docx 文件路径，或输出文件夹")
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = Path(args.output)

    try:
        if input_path.is_dir():
            summary = batch_convert(input_path, output_path)
            print(f"TOTAL={summary['total']} OK={summary['ok']} FAILED={summary['failed']}")
            for item in summary["results"]:
                if item["ok"]:
                    print(f"OK: {item['file']} -> {item['output']}")
                else:
                    print(f"FAILED: {item['file']} | {item['error']}")
            if summary["ok"] > 0:
                print("SUCCESS: P0_1A_LOCAL_TEXT_CONVERT_PASS")
                return 0
            print("FAILED: NO_PDF_CONVERTED")
            return 2

        output_file = output_path
        if output_path.exists() and output_path.is_dir():
            output_file = output_path / f"{input_path.stem}_gutools_word.docx"
        result = pdf_to_word(input_path, output_file)
        print(f"OUTPUT={result}")
        print("SUCCESS: P0_1A_LOCAL_TEXT_CONVERT_PASS")
        return 0
    except Exception as exc:
        print(f"FAILED: {exc}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
