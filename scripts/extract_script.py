#!/usr/bin/env python3
"""从常见剧本文件中提取纯文本，不对内容进行评分或修改。"""

from __future__ import annotations

import argparse
import json
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


TEXT_SUFFIXES = {".txt", ".md", ".markdown", ".fountain"}


class ExtractionError(RuntimeError):
    """表示文件无法可靠提取。"""


def read_text_file(path: Path) -> str:
    """依次尝试常见中文文本编码。"""
    raw = path.read_bytes()
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise ExtractionError("无法识别文本编码；请转换为 UTF-8 后重试。")


def extract_docx(path: Path) -> str:
    """用标准库读取 DOCX 主文档，保留段落边界。"""
    try:
        with zipfile.ZipFile(path) as archive:
            xml_data = archive.read("word/document.xml")
    except (zipfile.BadZipFile, KeyError) as exc:
        raise ExtractionError("DOCX 文件损坏或缺少 word/document.xml。") from exc

    try:
        root = ET.fromstring(xml_data)
    except ET.ParseError as exc:
        raise ExtractionError("DOCX 主文档 XML 无法解析。") from exc

    namespace = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    paragraphs: list[str] = []
    for paragraph in root.iter(f"{namespace}p"):
        parts: list[str] = []
        for node in paragraph.iter():
            if node.tag == f"{namespace}t" and node.text:
                parts.append(node.text)
            elif node.tag == f"{namespace}tab":
                parts.append("\t")
            elif node.tag in {f"{namespace}br", f"{namespace}cr"}:
                parts.append("\n")
        text = "".join(parts).strip()
        if text:
            paragraphs.append(text)
    return "\n\n".join(paragraphs)


def extract_fdx(path: Path) -> str:
    """读取 Final Draft XML，并保留段落类型以辅助格式检查。"""
    try:
        root = ET.parse(path).getroot()
    except ET.ParseError as exc:
        raise ExtractionError("FDX XML 无法解析。") from exc

    lines: list[str] = []
    for paragraph in root.iter():
        if paragraph.tag.split("}")[-1] != "Paragraph":
            continue
        paragraph_type = paragraph.attrib.get("Type", "").strip()
        text_parts: list[str] = []
        for node in paragraph.iter():
            if node.tag.split("}")[-1] == "Text" and node.text:
                text_parts.append(node.text)
        text = "".join(text_parts).strip()
        if not text:
            continue
        prefix = f"【{paragraph_type}】" if paragraph_type else ""
        lines.append(f"{prefix}{text}")
    return "\n".join(lines)


def extract_pdf_with_pypdf(path: Path) -> tuple[str, int]:
    """优先用 pypdf 提取 PDF 文字层。"""
    try:
        from pypdf import PdfReader  # type: ignore
    except ImportError as exc:
        raise ExtractionError("当前 Python 环境没有 pypdf。") from exc

    try:
        reader = PdfReader(str(path))
        pages = [(page.extract_text() or "").strip() for page in reader.pages]
    except Exception as exc:  # pypdf 会抛出多种底层解析错误
        raise ExtractionError(f"pypdf 无法解析 PDF：{exc}") from exc

    sections = [f"--- 第 {index} 页 ---\n{text}" for index, text in enumerate(pages, 1)]
    return "\n\n".join(sections), len(pages)


def extract_pdf_with_pdftotext(path: Path) -> tuple[str, int | None]:
    """在没有 pypdf 时调用系统 pdftotext，并把结果写到标准输出。"""
    executable = shutil.which("pdftotext")
    if not executable:
        raise ExtractionError("系统中也没有 pdftotext。")
    process = subprocess.run(
        [executable, "-layout", str(path), "-"],
        check=False,
        capture_output=True,
        text=True,
    )
    if process.returncode != 0:
        message = process.stderr.strip() or "未知错误"
        raise ExtractionError(f"pdftotext 提取失败：{message}")
    return process.stdout.strip(), None


def extract_pdf(path: Path) -> tuple[str, int | None]:
    """提取 PDF，并识别很可能只有扫描图片的情况。"""
    first_error: ExtractionError | None = None
    try:
        text, pages = extract_pdf_with_pypdf(path)
    except ExtractionError as exc:
        first_error = exc
        try:
            text, pages = extract_pdf_with_pdftotext(path)
        except ExtractionError as second_error:
            raise ExtractionError(
                f"PDF 文字提取不可用。pypdf：{first_error}；pdftotext：{second_error}"
            ) from second_error

    visible_chars = sum(1 for char in text if not char.isspace())
    if visible_chars < 20 or (pages and visible_chars < pages * 8):
        raise ExtractionError("PDF 几乎没有可提取文字，可能是扫描件；请先进行 OCR。")
    return text, pages


def extract(path: Path) -> tuple[str, dict[str, object]]:
    """按扩展名分派提取器并返回文本及元数据。"""
    if not path.exists() or not path.is_file():
        raise ExtractionError(f"文件不存在或不是普通文件：{path}")

    suffix = path.suffix.lower()
    page_count: int | None = None
    if suffix in TEXT_SUFFIXES:
        text = read_text_file(path)
    elif suffix == ".docx":
        text = extract_docx(path)
    elif suffix == ".fdx":
        text = extract_fdx(path)
    elif suffix == ".pdf":
        text, page_count = extract_pdf(path)
    else:
        supported = ", ".join(sorted(TEXT_SUFFIXES | {".docx", ".fdx", ".pdf"}))
        raise ExtractionError(f"暂不支持 {suffix or '无扩展名文件'}；支持：{supported}")

    normalized = text.replace("\r\n", "\n").replace("\r", "\n").strip()
    if not normalized:
        raise ExtractionError("文件可以打开，但没有提取到正文文字。")

    metadata: dict[str, object] = {
        "source": str(path.resolve()),
        "suffix": suffix,
        "characters": len(normalized),
        "lines": normalized.count("\n") + 1,
    }
    if page_count is not None:
        metadata["pages"] = page_count
    return normalized, metadata


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="提取常见剧本文件中的纯文本。")
    parser.add_argument("source", type=Path, help="剧本文件路径")
    parser.add_argument("--output", "-o", type=Path, help="保存提取文字；默认输出到终端")
    parser.add_argument("--json", action="store_true", help="以 JSON 输出文字和元数据")
    return parser


def main() -> int:
    args = build_parser().parse_args()
    try:
        text, metadata = extract(args.source)
    except ExtractionError as exc:
        print(f"提取失败：{exc}", file=sys.stderr)
        return 2

    if args.json:
        rendered = json.dumps({**metadata, "text": text}, ensure_ascii=False, indent=2)
    else:
        rendered = text

    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(rendered + "\n", encoding="utf-8")
        print(f"已保存：{args.output.resolve()}", file=sys.stderr)
    else:
        print(rendered)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
