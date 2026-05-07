#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
Format the real-data thesis DOCX to match the provided reference thesis style.

This script intentionally creates a new DOCX and does not overwrite either the
source thesis or the reference example.
"""
from __future__ import annotations

import re
import shutil
import zipfile
from collections import OrderedDict
from pathlib import Path
from typing import Dict, Iterable, List, Tuple
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.text.paragraph import Paragraph


ROOT = Path(__file__).resolve().parents[1]
SOURCE_DOCX = ROOT / "基于深度学习的行人车辆检测与计数系统_真实数据版.docx"
OUTPUT_DOCX = ROOT / "基于深度学习的行人车辆检测与计数系统_真实数据_参考格式版.docx"
SAMPLE_NAME_PREFIX = "2022"

BODY_EAST_ASIA = "宋体"
BODY_ASCII = "Times New Roman"
HEADING_EAST_ASIA = "黑体"
TABLE_SIZE = Pt(10.5)
BODY_SIZE = Pt(12)
HEADING1_SIZE = Pt(15)
HEADING2_SIZE = Pt(14)
HEADING3_SIZE = Pt(12)
MATH_FONT = "Cambria Math"
OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

FIGURE_REF_MAP = {
    "3.1": "1",
    "3.2": "2",
    **{f"4.{idx}": str(idx + 2) for idx in range(1, 13)},
}
TABLE_REF_MAP = {
    "3.1": "1",
    "3.2": "2",
    "3.3": "3",
    **{f"4.{idx}": str(idx + 3) for idx in range(1, 8)},
}


CITATION_ENTRY_HINTS: Dict[str, Tuple[str, ...]] = {
    "Krizhevsky et al. 2012": ("Krizhevsky",),
    "Girshick et al. 2014": ("Rich Feature Hierarchies",),
    "Girshick 2015": ("Fast R-CNN",),
    "Ren et al. 2017": ("Faster R-CNN",),
    "Redmon et al. 2016": ("You Only Look Once",),
    "Redmon and Farhadi 2018": ("YOLOv3",),
    "Bochkovskiy et al. 2020": ("YOLOv4",),
    "Liu et al. 2016": ("SSD: Single Shot",),
    "Lin, Goyal, et al. 2017": ("Focal Loss",),
    "Lin et al. 2014": ("Microsoft COCO",),
    "Bewley et al. 2016": ("Simple Online and Realtime Tracking.",),
    "Wojke et al. 2017": ("Deep Association Metric",),
    "Zhang et al. 2022": ("ByteTrack",),
    "Kalman 1960": ("New Approach to Linear Filtering",),
    "Stauffer and Grimson 1999": ("Adaptive Background Mixture Models",),
    "Dalal and Triggs 2005": ("Histograms of Oriented Gradients",),
    "Felzenszwalb et al. 2010": ("Discriminatively Trained Part-Based Models",),
    "Zhang et al. 2016": ("Multi-Column Convolutional Neural Network",),
    "Li et al. 2018": ("CSRNet",),
    "Song et al. 2019": ("Vision-Based Vehicle Detection",),
    "Vu et al. 2025": ("YOLOv9 and DeepSORT",),
    "Vikram et al. 2024": ("Deep Learning Based Vehicle Detection",),
    "余鹰 et al. 2021": ("基于深度学习的人群计数研究综述",),
    "Chen et al. 2023": ("Occlusion and Multi-Scale Pedestrian Detection",),
    "Paszke et al. 2019": ("PyTorch",),
    "Bradski 2000": ("The OpenCV Library",),
    "He et al. 2016": ("Deep Residual Learning",),
    "Ioffe and Szegedy 2015": ("Batch Normalization",),
    "Lin, Dollár, et al. 2017": ("Feature Pyramid Networks",),
    "Liu et al. 2018": ("Path Aggregation Network",),
    "Tan et al. 2020": ("EfficientDet",),
    "Geiger et al. 2012": ("KITTI Vision Benchmark",),
    "Carion et al. 2020": ("End-to-End Object Detection with Transformers",),
    "Zhang et al. 2023": ("DINO",),
}

FIGURE_CAPTIONS = {
    "双向特征金字塔（BiFPN 风格）改进结构示意图",
    "真实 KITTI 数据集上的 YOLOv8n 训练曲线（120 epoch）",
    "真实 KITTI 验证样本检测可视化",
    "真实 KITTI 验证集 Precision-Recall 曲线",
    "真实 KITTI 验证集检测指标柱状图",
    "五段评估视频上的逐帧累计计数曲线（实线为真值，虚线为预测）",
    "多目标跟踪误差分解（FP+FN+IDs）与 MOTA 对比",
    "真实验证过程中的单图平均耗时",
    "消融实验：检测 AP 与计数误差变化",
    "NMS IoU 阈值对检测精度的影响（KITTI 测试集）",
    "真实 KITTI 验证集 F1-Confidence 曲线",
    "虚拟计数线位置对计数误差的影响",
    "输入分辨率对精度（蓝）与帧率（红）的影响",
    "行人与车辆漏计原因构成（5 段视频累计）",
}


def find_reference_docx() -> Path:
    desktop = Path.home() / "Desktop"
    candidates = [
        p
        for p in desktop.iterdir()
        if p.suffix.lower() == ".docx"
        and p.name.startswith(SAMPLE_NAME_PREFIX)
        and not p.name.startswith("~$")
    ]
    if not candidates:
        raise FileNotFoundError("Could not find the reference example DOCX on Desktop.")
    return max(candidates, key=lambda p: p.stat().st_size)


def set_run_font(
    run,
    *,
    east_asia: str = BODY_EAST_ASIA,
    ascii_font: str = BODY_ASCII,
    size=None,
    bold=None,
) -> None:
    run.font.name = ascii_font
    if size is not None:
        run.font.size = size
    if bold is not None:
        run.font.bold = bold
    r_pr = run._element.get_or_add_rPr()
    r_fonts = r_pr.rFonts
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.append(r_fonts)
    r_fonts.set(qn("w:eastAsia"), east_asia)
    r_fonts.set(qn("w:ascii"), ascii_font)
    r_fonts.set(qn("w:hAnsi"), ascii_font)


def set_paragraph_text(paragraph: Paragraph, text: str) -> None:
    if paragraph.runs:
        paragraph.runs[0].text = text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(text)


def iter_body_paragraphs(doc: Document) -> Iterable[Paragraph]:
    for paragraph in doc.paragraphs:
        yield paragraph


def normalize_key(text: str) -> str:
    return re.sub(r"\s+", " ", text.strip())


def extract_existing_bibliography(doc: Document) -> Tuple[int, List[str]]:
    bib_start = -1
    items: List[str] = []
    for i, paragraph in enumerate(doc.paragraphs):
        if paragraph.style.name == "Bibliography":
            if bib_start < 0:
                bib_start = i
            if paragraph.text.strip():
                items.append(paragraph.text.strip())
    if bib_start < 0:
        raise RuntimeError("Could not locate existing Bibliography paragraphs.")
    return bib_start, items


def entry_lookup(existing_entries: List[str]) -> Dict[str, str]:
    out: Dict[str, str] = {}
    for key, hints in CITATION_ENTRY_HINTS.items():
        for entry in existing_entries:
            if all(h in entry for h in hints):
                out[key] = entry
                break
        if key not in out:
            raise RuntimeError(f"Could not match bibliography entry for citation: {key}")
    return out


def convert_citations(doc: Document, bib_start: int) -> Tuple[OrderedDict, Dict[str, str]]:
    existing_entries = [p.text.strip() for p in doc.paragraphs if p.style.name == "Bibliography" and p.text.strip()]
    key_to_entry = entry_lookup(existing_entries)
    assigned: OrderedDict[str, int] = OrderedDict()

    def number_for(key: str) -> int:
        key = normalize_key(key)
        if key not in key_to_entry:
            raise KeyError(key)
        if key not in assigned:
            assigned[key] = len(assigned) + 1
        return assigned[key]

    def repl(match: re.Match) -> str:
        content = normalize_key(match.group(1))
        parts = [normalize_key(p) for p in content.split(";")]
        if not parts or any(p not in key_to_entry for p in parts):
            return match.group(0)
        nums = [number_for(p) for p in parts]
        return "[" + ",".join(str(n) for n in nums) + "]"

    citation_pattern = re.compile(r"\(([^()]*?\d{4}[^()]*)\)")
    for i, paragraph in enumerate(doc.paragraphs[:bib_start]):
        text = paragraph.text
        if not text or not any(str(year) in text for year in range(1999, 2027)):
            continue
        new_text = citation_pattern.sub(repl, text)
        if new_text != text:
            set_paragraph_text(paragraph, new_text)

    # The body may not cite every retained reference; append unused entries later.
    return assigned, key_to_entry


def delete_paragraph(paragraph: Paragraph) -> None:
    element = paragraph._element
    element.getparent().remove(element)
    paragraph._p = paragraph._element = None


def insert_paragraph_after(paragraph: Paragraph, text: str = "") -> Paragraph:
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        new_para.add_run(text)
    return new_para


def rebuild_references(doc: Document, assigned: OrderedDict, key_to_entry: Dict[str, str]) -> None:
    bib_paragraphs = [p for p in doc.paragraphs if p.style.name == "Bibliography"]
    if not bib_paragraphs:
        raise RuntimeError("No bibliography paragraphs found for rebuild.")
    heading = bib_paragraphs[0]
    original_entries = [p.text.strip() for p in bib_paragraphs if p.text.strip()]
    for paragraph in bib_paragraphs[1:]:
        delete_paragraph(paragraph)

    set_paragraph_text(heading, "参考文献")
    heading.style = doc.styles["Heading 1"]

    ordered_entries: List[str] = []
    used_texts = set()
    for key in assigned.keys():
        entry = key_to_entry[key]
        ordered_entries.append(entry)
        used_texts.add(entry)
    for entry in original_entries:
        if entry not in used_texts:
            ordered_entries.append(entry)
            used_texts.add(entry)

    cursor = heading
    for idx, entry in enumerate(ordered_entries, start=1):
        cursor = insert_paragraph_after(cursor, f"[{idx}] {entry}")
        cursor.style = doc.styles["Normal"]


def apply_page_setup(doc: Document, sample_doc: Document) -> None:
    sample_section = sample_doc.sections[-1]
    for section in doc.sections:
        section.start_type = WD_SECTION_START.NEW_PAGE
        section.page_width = sample_section.page_width
        section.page_height = sample_section.page_height
        section.top_margin = Cm(3.5)
        section.bottom_margin = Cm(3.5)
        section.left_margin = Cm(3.0)
        section.right_margin = Cm(3.0)
        section.header_distance = Cm(2.75)
        section.footer_distance = Cm(2.75)
        section.different_first_page_header_footer = True
        for p in section.header.paragraphs:
            set_paragraph_text(p, "")
        header_p = section.header.paragraphs[0]
        set_paragraph_text(header_p, "泰山学院本科毕业论文（设计）")
        header_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in header_p.runs:
            set_run_font(run, east_asia=BODY_EAST_ASIA, size=Pt(10.5))


def normalize_spacing(paragraph: Paragraph, *, first_line=True, line_spacing=1.5) -> None:
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing = line_spacing
    fmt.first_line_indent = Pt(24) if first_line else Pt(0)
    fmt.left_indent = Pt(0)
    fmt.right_indent = Pt(0)


def style_paragraph_runs(paragraph: Paragraph, *, east_asia=BODY_EAST_ASIA, size=BODY_SIZE, bold=None) -> None:
    for run in paragraph.runs:
        set_run_font(run, east_asia=east_asia, size=size, bold=bold)


def apply_heading_style(paragraph: Paragraph, level: int) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT
    normalize_spacing(paragraph, first_line=False, line_spacing=1.5)
    if level == 1:
        paragraph.paragraph_format.space_before = Pt(12)
        paragraph.paragraph_format.space_after = Pt(12)
        style_paragraph_runs(paragraph, east_asia=HEADING_EAST_ASIA, size=HEADING1_SIZE, bold=True)
    elif level == 2:
        paragraph.paragraph_format.space_before = Pt(6)
        paragraph.paragraph_format.space_after = Pt(3)
        style_paragraph_runs(paragraph, east_asia=HEADING_EAST_ASIA, size=HEADING2_SIZE, bold=True)
    else:
        paragraph.paragraph_format.space_before = Pt(3)
        paragraph.paragraph_format.space_after = Pt(3)
        style_paragraph_runs(paragraph, east_asia=HEADING_EAST_ASIA, size=HEADING3_SIZE, bold=True)


def style_cover(doc: Document) -> None:
    if len(doc.paragraphs) < 2:
        return
    doc.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
    normalize_spacing(doc.paragraphs[0], first_line=False, line_spacing=1.5)
    style_paragraph_runs(doc.paragraphs[0], east_asia=BODY_EAST_ASIA, size=Pt(10.5))

    cover = doc.paragraphs[1]
    cover.alignment = WD_ALIGN_PARAGRAPH.CENTER
    normalize_spacing(cover, first_line=False, line_spacing=1.4)
    lines = [x.strip() for x in cover.text.splitlines() if x.strip()]
    if lines:
        for run in cover.runs:
            run.text = ""
        for idx, line in enumerate(lines):
            run = cover.add_run(line)
            if idx in (0, 1):
                set_run_font(run, east_asia=BODY_EAST_ASIA, size=Pt(26), bold=True)
            elif idx == 2:
                set_run_font(run, east_asia=HEADING_EAST_ASIA, size=Pt(18), bold=True)
            else:
                set_run_font(run, east_asia=HEADING_EAST_ASIA, size=Pt(15), bold=True)
            if idx != len(lines) - 1:
                run.add_break()

    if doc.tables:
        for row in doc.tables[0].rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    normalize_spacing(p, first_line=False, line_spacing=2.0)
                    style_paragraph_runs(p, east_asia=HEADING_EAST_ASIA, size=Pt(15))


def caption_text(paragraph: Paragraph) -> str:
    text = paragraph.text.strip()
    return re.sub(r"^[图表]\s*\d+\s*", "", text).strip()


def paragraph_has_math(paragraph: Paragraph) -> bool:
    return "m:oMath" in paragraph._p.xml or "m:oMathPara" in paragraph._p.xml


def is_display_equation(paragraph: Paragraph) -> bool:
    text = paragraph.text.strip()
    return paragraph_has_math(paragraph) and (
        not text or re.fullmatch(r"[\s\d().（）\-—]+", text) is not None
    )


def cross_reference_replacements(text: str) -> List[Tuple[int, int, str]]:
    replacements: List[Tuple[int, int, str]] = []

    def collect(label: str, mapping: Dict[str, str]) -> None:
        for old, new in mapping.items():
            chapter, number = old.split(".")
            pattern = rf"{label}[\s\u00a0]*{chapter}[\s\u00a0]*\.[\s\u00a0]*{number}(?!\d)"
            for match in re.finditer(pattern, text):
                replacements.append((match.start(), match.end(), f"{label}{new}"))

    collect("图", FIGURE_REF_MAP)
    collect("表", TABLE_REF_MAP)
    replacements.sort(key=lambda item: item[0], reverse=True)
    return replacements


def replace_cross_reference_text(text: str) -> str:
    for start, end, replacement in cross_reference_replacements(text):
        text = text[:start] + replacement + text[end:]
    return text


def replace_cross_references_in_paragraph(paragraph: Paragraph) -> int:
    text_nodes = list(paragraph._p.iter(qn("w:t")))
    if not text_nodes:
        return 0

    node_texts = [node.text or "" for node in text_nodes]
    ranges: List[Tuple[int, int]] = []
    cursor = 0
    for text in node_texts:
        ranges.append((cursor, cursor + len(text)))
        cursor += len(text)

    combined_text = "".join(node_texts)
    replacements = cross_reference_replacements(combined_text)
    if not replacements:
        return 0

    def node_index_for_position(position: int) -> int:
        for idx, (start, end) in enumerate(ranges):
            if start <= position < end or (position == end and start != end):
                return idx
        return len(ranges) - 1

    for start, end, replacement in replacements:
        start_idx = node_index_for_position(start)
        end_idx = node_index_for_position(end - 1)
        start_offset = start - ranges[start_idx][0]
        end_offset = end - ranges[end_idx][0]
        if start_idx == end_idx:
            node_texts[start_idx] = (
                node_texts[start_idx][:start_offset]
                + replacement
                + node_texts[start_idx][end_offset:]
            )
        else:
            node_texts[start_idx] = (
                node_texts[start_idx][:start_offset]
                + replacement
                + node_texts[end_idx][end_offset:]
            )
            for idx in range(start_idx + 1, end_idx + 1):
                node_texts[idx] = ""

    for node, text in zip(text_nodes, node_texts):
        node.text = text
    return len(replacements)


def normalize_cross_references(doc: Document) -> int:
    changed = 0
    ref_started = False
    for paragraph in doc.paragraphs:
        if paragraph.text.strip() == "参考文献":
            ref_started = True
            continue
        if ref_started:
            continue

        changed += replace_cross_references_in_paragraph(paragraph)

    return changed


def style_all_paragraphs(doc: Document) -> None:
    table_no = 0
    figure_no = 0
    for idx, paragraph in enumerate(iter_body_paragraphs(doc)):
        text = paragraph.text.strip()
        if is_display_equation(paragraph):
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            normalize_spacing(paragraph, first_line=False, line_spacing=1.0)
            style_paragraph_runs(paragraph, east_asia=BODY_EAST_ASIA, size=BODY_SIZE, bold=False)
            continue
        if not text:
            continue

        if paragraph.style.name == "Heading 1":
            apply_heading_style(paragraph, 1)
            continue
        if paragraph.style.name == "Heading 2":
            apply_heading_style(paragraph, 2)
            continue
        if paragraph.style.name == "Heading 3":
            apply_heading_style(paragraph, 3)
            continue

        if text in {"摘要", "摘 要"}:
            set_paragraph_text(paragraph, "摘 要")
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            normalize_spacing(paragraph, first_line=False, line_spacing=1.5)
            style_paragraph_runs(paragraph, east_asia=HEADING_EAST_ASIA, size=Pt(15), bold=True)
            continue
        if text.lower() == "abstract":
            set_paragraph_text(paragraph, "ABSTRACT")
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            normalize_spacing(paragraph, first_line=False, line_spacing=1.5)
            style_paragraph_runs(paragraph, east_asia=BODY_ASCII, size=Pt(15), bold=True)
            continue
        if text == "缩略词与术语注释表":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            normalize_spacing(paragraph, first_line=False, line_spacing=1.5)
            style_paragraph_runs(paragraph, east_asia=HEADING_EAST_ASIA, size=Pt(15), bold=True)
            continue

        raw_caption = caption_text(paragraph)
        if paragraph.style.name == "Table Caption" or raw_caption in {
            "本文采用的数据增强策略",
            "目标检测模型训练超参数设置",
            "DeepSORT 模块主要超参数",
            "真实 KITTI 验证集上的检测性能指标",
            "五段评估视频上的计数性能详情",
            "多目标跟踪性能对比（KITTI 跟踪子集，600 帧）",
            "系统各模块的推理时延（RTX 3050 Ti Laptop GPU，验证集 batch=8）",
            "消融实验结果（KITTI 测试集 + 5 段评估视频）",
            "不同输入分辨率下的精度-速度权衡（GTX 1080 Ti）",
            "与近期相关工作的综合对比",
        }:
            table_no += 1
            set_paragraph_text(paragraph, f"表{table_no} {raw_caption}")
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            normalize_spacing(paragraph, first_line=False, line_spacing=1.5)
            style_paragraph_runs(paragraph, east_asia=BODY_EAST_ASIA, size=Pt(10.5), bold=False)
            continue
        if raw_caption in FIGURE_CAPTIONS:
            figure_no += 1
            set_paragraph_text(paragraph, f"图{figure_no} {raw_caption}")
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            normalize_spacing(paragraph, first_line=False, line_spacing=1.5)
            style_paragraph_runs(paragraph, east_asia=BODY_EAST_ASIA, size=Pt(10.5), bold=False)
            continue

        if "graphicData" in paragraph._p.xml or "blip" in paragraph._p.xml:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            normalize_spacing(paragraph, first_line=False, line_spacing=1.0)
            continue

        if text.startswith("关键词"):
            if not text.startswith("关键词："):
                set_paragraph_text(paragraph, "关键词：" + text)
            normalize_spacing(paragraph, first_line=False, line_spacing=1.5)
            style_paragraph_runs(paragraph, east_asia=BODY_EAST_ASIA, size=BODY_SIZE, bold=False)
            if paragraph.runs:
                paragraph.runs[0].font.bold = True
            continue
        if text.startswith("深度学习；"):
            set_paragraph_text(paragraph, "关键词：" + text)
            normalize_spacing(paragraph, first_line=False, line_spacing=1.5)
            style_paragraph_runs(paragraph, east_asia=BODY_EAST_ASIA, size=BODY_SIZE, bold=False)
            if paragraph.runs:
                paragraph.runs[0].font.bold = True
            continue
        if text.startswith("Keywords:"):
            normalize_spacing(paragraph, first_line=False, line_spacing=1.5)
            style_paragraph_runs(paragraph, east_asia=BODY_ASCII, size=BODY_SIZE, bold=False)
            if paragraph.runs:
                paragraph.runs[0].font.bold = True
            continue

        if idx < 18:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if len(text) < 40 else WD_ALIGN_PARAGRAPH.LEFT
            normalize_spacing(paragraph, first_line=False, line_spacing=1.5)
            style_paragraph_runs(paragraph, east_asia=BODY_EAST_ASIA, size=BODY_SIZE, bold=False)
            continue

        if text.startswith("[") and re.match(r"^\[\d+\]", text):
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            normalize_spacing(paragraph, first_line=False, line_spacing=1.15)
            paragraph.paragraph_format.left_indent = Pt(0)
            paragraph.paragraph_format.first_line_indent = Pt(0)
            style_paragraph_runs(paragraph, east_asia=BODY_EAST_ASIA, size=Pt(10.5), bold=False)
            continue

        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        normalize_spacing(paragraph, first_line=True, line_spacing=1.5)
        style_paragraph_runs(paragraph, east_asia=BODY_EAST_ASIA, size=BODY_SIZE, bold=False)


def style_tables(doc: Document) -> None:
    for table in doc.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for row in table.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                for paragraph in cell.paragraphs:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    normalize_spacing(paragraph, first_line=False, line_spacing=1.15)
                    style_paragraph_runs(paragraph, east_asia=BODY_EAST_ASIA, size=TABLE_SIZE, bold=False)


def residual_author_year(doc: Document) -> List[Tuple[int, str]]:
    hits = []
    ref_started = False
    pattern = re.compile(r"\([A-Z\u4e00-\u9fff][^()]{0,80}?(?:et al\.|and|与|等)[^()]{0,40}?\d{4}[^()]*\)")
    for i, paragraph in enumerate(doc.paragraphs):
        text = paragraph.text.strip()
        if text == "参考文献":
            ref_started = True
            continue
        if ref_started:
            continue
        if pattern.search(text):
            hits.append((i, text))
    return hits


def register_namespaces_from_xml(xml_bytes: bytes) -> None:
    for prefix, uri in re.findall(rb'xmlns:([A-Za-z0-9_]+)="([^"]+)"', xml_bytes[:8000]):
        prefix_text = prefix.decode("utf-8")
        if prefix_text == "xml":
            continue
        try:
            ET.register_namespace(prefix_text, uri.decode("utf-8"))
        except ValueError:
            continue
    ET.register_namespace("w", WORD_NS)
    ET.register_namespace("m", OMML_NS)


def qname(namespace: str, tag: str) -> str:
    return f"{{{namespace}}}{tag}"


def ensure_rfonts(w_rpr: ET.Element, font_name: str) -> None:
    rfonts_tag = qname(WORD_NS, "rFonts")
    rfonts = w_rpr.find(rfonts_tag)
    if rfonts is None:
        rfonts = ET.Element(rfonts_tag)
        w_rpr.insert(0, rfonts)
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qname(WORD_NS, attr), font_name)


def ensure_math_run_font(math_run: ET.Element, font_name: str) -> None:
    m_rpr_tag = qname(OMML_NS, "rPr")
    m_ctrl_pr_tag = qname(OMML_NS, "ctrlPr")
    w_rpr_tag = qname(WORD_NS, "rPr")

    m_rpr = math_run.find(m_rpr_tag)
    if m_rpr is None:
        m_rpr = ET.Element(m_rpr_tag)
        math_run.insert(0, m_rpr)

    direct_w_rpr = math_run.find(w_rpr_tag)
    if direct_w_rpr is None:
        direct_w_rpr = ET.Element(w_rpr_tag)
        insert_at = 1 if len(math_run) and math_run[0].tag == m_rpr_tag else 0
        math_run.insert(insert_at, direct_w_rpr)
    ensure_rfonts(direct_w_rpr, font_name)

    ctrl_pr = m_rpr.find(m_ctrl_pr_tag)
    if ctrl_pr is None:
        ctrl_pr = ET.SubElement(m_rpr, m_ctrl_pr_tag)
    ctrl_w_rpr = ctrl_pr.find(w_rpr_tag)
    if ctrl_w_rpr is None:
        ctrl_w_rpr = ET.SubElement(ctrl_pr, w_rpr_tag)
    ensure_rfonts(ctrl_w_rpr, font_name)


def patch_document_math_xml(xml_bytes: bytes) -> Tuple[bytes, int]:
    register_namespaces_from_xml(xml_bytes)
    root = ET.fromstring(xml_bytes)
    math_runs = root.findall(f".//{qname(OMML_NS, 'r')}")
    for math_run in math_runs:
        ensure_math_run_font(math_run, MATH_FONT)
    patched = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    return patched, len(math_runs)


def patch_omml_math_font(docx_path: Path) -> int:
    tmp_path = docx_path.with_name(docx_path.stem + ".__tmp__.docx")
    if tmp_path.exists():
        tmp_path.unlink()

    patched_runs = 0
    with zipfile.ZipFile(docx_path, "r") as zin, zipfile.ZipFile(
        tmp_path, "w", compression=zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data, patched_runs = patch_document_math_xml(data)
            zout.writestr(item, data)

    tmp_path.replace(docx_path)
    return patched_runs


def main() -> None:
    if not SOURCE_DOCX.exists():
        raise FileNotFoundError(SOURCE_DOCX)
    sample_path = find_reference_docx()
    if OUTPUT_DOCX.exists():
        OUTPUT_DOCX.unlink()
    shutil.copy2(SOURCE_DOCX, OUTPUT_DOCX)

    sample_doc = Document(str(sample_path))
    doc = Document(str(OUTPUT_DOCX))

    bib_start, _ = extract_existing_bibliography(doc)
    assigned, key_to_entry = convert_citations(doc, bib_start)
    rebuild_references(doc, assigned, key_to_entry)
    apply_page_setup(doc, sample_doc)
    style_all_paragraphs(doc)
    cross_reference_changes = normalize_cross_references(doc)
    style_tables(doc)
    style_cover(doc)

    leftovers = residual_author_year(doc)
    if leftovers:
        details = "\n".join(f"P{i}: {text[:160]}" for i, text in leftovers)
        raise RuntimeError("Author-year citations remain in body:\n" + details)

    doc.save(str(OUTPUT_DOCX))
    patched_math_runs = patch_omml_math_font(OUTPUT_DOCX)
    print(f"Reference sample: {sample_path}")
    print(f"Saved formatted thesis: {OUTPUT_DOCX}")
    print(f"Cross-reference text replacements: {cross_reference_changes}")
    print(f"OMML math runs patched with {MATH_FONT}: {patched_math_runs}")


if __name__ == "__main__":
    main()
