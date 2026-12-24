#!/usr/bin/env python3
"""DuckieLearn guide builder: JSON -> roadmap PNG -> styled DOCX -> PDF."""

from __future__ import annotations

import argparse
import json
import os
import platform
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont

# Visual palette (calm slate/indigo + emerald/amber accents)
PALETTE = {
    "primary": (30, 58, 138),       # #1E3A8A Deep Indigo
    "primary_hex": "1E3A8A",
    "accent": (14, 116, 144),       # #0E7490 Deep Teal
    "accent_hex": "0E7490",
    "ink": (15, 23, 42),            # #0F172A Slate 900
    "ink_hex": "0F172A",
    "muted": (71, 85, 105),         # #475569 Slate 600
    "muted_hex": "475569",
    "border": (203, 213, 225),      # #CBD5E1 Slate 300
    "border_hex": "CBD5E1",
    "bg_soft": (241, 245, 249),     # #F1F5F9 Slate 100
    "bg_soft_hex": "F1F5F9",
    "example_bg_hex": "ECFEFF",     # Cyan 50
    "example_border_hex": "0891B2", # Cyan 600
    "exercise_bg_hex": "ECFDF5",    # Emerald 50
    "exercise_border_hex": "059669",# Emerald 600
    "capstone_bg_hex": "FEF3C7",    # Amber 100
    "capstone_border_hex": "D97706",# Amber 600
    "warn_bg_hex": "FFF1F2",        # Rose 50
    "warn_border_hex": "E11D48",    # Rose 600
    "deep_bg_hex": "EEF2FF",        # Indigo 50
    "deep_border_hex": "4F46E5",    # Indigo 600
    "broaden_bg_hex": "F5F3FF",     # Violet 50
    "broaden_border_hex": "7C3AED", # Violet 600
    "white": (255, 255, 255),
}

PHASE_COLORS = [
    (30, 58, 138),   # Indigo
    (14, 116, 144),  # Teal
    (5, 150, 105),   # Emerald
    (180, 83, 9),    # Amber
    (124, 58, 237),  # Violet
    (190, 24, 93),   # Rose
]

LABELS = {
    "vi": {
        "niche": "Ngách mục tiêu",
        "duration": "Thời lượng",
        "level": "Nền tảng",
        "outcome": "Đầu ra mục tiêu",
        "overview": "1. Tổng quan & Bức tranh toàn cảnh",
        "roadmap_caption": "Hình 1: Sơ đồ khung kiến thức & lộ trình thực hành",
        "roadmap_title": "KHUNG KIẾN THỨC & LỘ TRÌNH HỌC",
        "study_plan": "2. Lịch trình học gợi ý",
        "day": "Giai đoạn / Ngày",
        "focus": "Trọng tâm",
        "deliverable": "Sản phẩm / Mốc hoàn thành",
        "modules_heading": "3. Khung kiến thức chi tiết theo từng phần",
        "goal": "Mục tiêu phần này",
        "time_est": "Thời lượng dự kiến",
        "concept_col": "Kiến thức cốt lõi",
        "howto_col": "Cách học hiệu quả",
        "explain_col": "Giải thích kiến thức",
        "sources_col": "Nguồn học chọn lọc",
        "exp_terms": "Thuật ngữ",
        "exp_why": "Vì sao học vậy",
        "exp_analogy": "Ví dụ đời sống",
        "examples": "Ví dụ minh họa thực tế",
        "exercises": "Bài tập nhỏ thực hành",
        "done_criteria": "Tiêu chí hoàn thành",
        "capstone_heading": "4. Bài tập lớn cuối khóa (Final Capstone Project)",
        "capstone_brief": "Bối cảnh & Mục tiêu",
        "capstone_reqs": "Yêu cầu chức năng & kỹ thuật",
        "capstone_milestones": "Lộ trình làm song hành theo từng phần",
        "capstone_checklist": "Checklist nghiệm thu",
        "capstone_stretch": "Mở rộng (nếu còn thời gian)",
        "out_of_scope": "5. Những thứ nên tạm bỏ qua (Tránh sa đà)",
        "out_of_scope_box": "Giữ đúng trọng tâm 1–2 tuần đầu",
        "next_steps_heading": "6. Hướng đi tiếp theo (Lộ trình lên Master)",
        "next_steps_deep": "Đi chuyên sâu (Đào sâu ngách hiện tại)",
        "next_steps_broaden": "Mở rộng (Khám phá thêm trong ngành rộng)",
        "next_steps_topics": "Trọng tâm nên học",
        "next_steps_sources": "Gợi ý tìm hiểu",
        "next_steps_advice": "Lời khuyên để đạt trình độ Master",
        "capstone_badge": "BÀI TẬP LỚN FINAL",
        "module_prefix": "PHẦN",
        "page": "Trang",
    },
    "en": {
        "niche": "Target Niche",
        "duration": "Duration",
        "level": "Background",
        "outcome": "Target Outcome",
        "overview": "1. Overview & Big Picture",
        "roadmap_caption": "Figure 1: Knowledge Framework & Practice Roadmap",
        "roadmap_title": "KNOWLEDGE FRAMEWORK & LEARNING ROADMAP",
        "study_plan": "2. Suggested Study Schedule",
        "day": "Phase / Day",
        "focus": "Focus",
        "deliverable": "Milestone / Deliverable",
        "modules_heading": "3. Modular Knowledge Framework",
        "goal": "Section Goal",
        "time_est": "Estimated Time",
        "concept_col": "Core Concept",
        "howto_col": "How to Learn",
        "explain_col": "Plain-Language Explanation",
        "sources_col": "Curated Resources",
        "exp_terms": "Key terms",
        "exp_why": "Why this way",
        "exp_analogy": "Everyday analogy",
        "examples": "Practical Examples",
        "exercises": "Hands-On Mini-Exercises",
        "done_criteria": "Done Criteria",
        "capstone_heading": "4. Final Capstone Project",
        "capstone_brief": "Context & Goal",
        "capstone_reqs": "Functional & Technical Requirements",
        "capstone_milestones": "Parallel Build Milestones",
        "capstone_checklist": "Acceptance Checklist",
        "capstone_stretch": "Stretch Goals (Optional)",
        "out_of_scope": "5. What to Skip For Now (Avoid Rabbit Holes)",
        "out_of_scope_box": "Stay Focused During Your First 1–2 Weeks",
        "next_steps_heading": "6. Next Steps (Path to Mastery)",
        "next_steps_deep": "Go Deeper (Master This Niche)",
        "next_steps_broaden": "Go Broader (Expand Across the Field)",
        "next_steps_topics": "Key focus areas",
        "next_steps_sources": "Recommended starting points",
        "next_steps_advice": "Path-to-Mastery Advice",
        "capstone_badge": "FINAL CAPSTONE PROJECT",
        "module_prefix": "MODULE",
        "page": "Page",
    },
}


def slugify(text: str) -> str:
    text = text.strip().lower()
    # Map common Vietnamese characters to ASCII for clean cross-OS filenames
    trans = str.maketrans(
        "àáạảãâầấậẩẫăằắặẳẵèéẹẻẽêềếệểễìíịỉĩòóọỏõôồốộổỗơờớợởỡùúụủũưừứựửữỳýỵỷỹđ",
        "aaaaaaaaaaaaaaaaaeeeeeeeeeeeiiiiiooooooooooooooooouuuuuuuuuuuyyyyyd",
    )
    text = text.translate(trans)
    text = re.sub(r"[^a-z0-9]+", "-", text).strip("-")
    return text or "learning-guide"


DURATION_SUFFIX_RE = re.compile(
    r"^(.*?)(-\d+(?:-\d+)?-(?:ngay|tuan|gio|buoi|days?|weeks?|hours?))$",
    re.IGNORECASE,
)


def format_folder_slug(text: str) -> str:
    """Uppercase the knowledge-topic segment while keeping duration suffix lowercase."""
    base = slugify(text)
    m = DURATION_SUFFIX_RE.match(base)
    if m and m.group(1):
        return f"{m.group(1).upper()}{m.group(2).lower()}"
    return base.upper()


def find_unicode_fonts() -> tuple[str, str]:
    """Locate regular and bold TrueType fonts with full Latin + Vietnamese coverage."""
    system = platform.system()
    candidates: list[tuple[str, str]] = []
    if system == "Windows":
        fonts_dir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        candidates = [
            (str(fonts_dir / "segoeui.ttf"), str(fonts_dir / "segoeuib.ttf")),
            (str(fonts_dir / "arial.ttf"), str(fonts_dir / "arialbd.ttf")),
            (str(fonts_dir / "tahoma.ttf"), str(fonts_dir / "tahomabd.ttf")),
            (str(fonts_dir / "calibri.ttf"), str(fonts_dir / "calibrib.ttf")),
        ]
    elif system == "Darwin":
        candidates = [
            ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
            ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
            ("/System/Library/Fonts/Supplemental/Tahoma.ttf", "/System/Library/Fonts/Supplemental/Tahoma Bold.ttf"),
            ("/System/Library/Fonts/Helvetica.ttc", "/System/Library/Fonts/Helvetica.ttc"),
        ]
    else:
        candidates = [
            ("/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf", "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf"),
            ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
            ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf", "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
            ("/usr/share/fonts/TTF/DejaVuSans.ttf", "/usr/share/fonts/TTF/DejaVuSans-Bold.ttf"),
        ]

    for reg, bold in candidates:
        if Path(reg).exists():
            bold_path = bold if Path(bold).exists() else reg
            # Verify Pillow can load it and render Vietnamese diacritics
            try:
                f = ImageFont.truetype(reg, 24)
                bbox = f.getbbox("Tiếng Việt ăâđêôơư ệữ")
                if bbox and (bbox[2] - bbox[0]) > 50:
                    return reg, bold_path
            except OSError:
                continue

    raise RuntimeError(
        "No Unicode TrueType font found for diagram rendering. "
        "Install Noto Sans or DejaVu Sans (Linux) or verify system fonts."
    )


def pick_docx_font_name() -> str:
    """Choose a clean cross-platform sans-serif font with full Vietnamese diacritics."""
    system = platform.system()
    if system == "Windows":
        return "Segoe UI"
    if system == "Darwin":
        return "Arial"
    return "DejaVu Sans"


def wrap_text_px(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.FreeTypeFont, max_width: int) -> list[str]:
    words = text.split()
    if not words:
        return []
    lines: list[str] = []
    current = words[0]
    for word in words[1:]:
        trial = f"{current} {word}"
        bbox = draw.textbbox((0, 0), trial, font=font)
        if bbox[2] - bbox[0] <= max_width:
            current = trial
        else:
            lines.append(current)
            current = word
    lines.append(current)
    return lines


def render_roadmap_png(data: dict[str, Any], out_path: Path, labels: dict[str, str]) -> str:
    """Render a clean, high-DPI overview roadmap diagram as PNG."""
    reg_font_path, bold_font_path = find_unicode_fonts()

    width = 2000
    margin_x = 80
    gap_x = 44
    gap_y = 56
    cols = 2 if len(data["modules"]) >= 2 else 1
    card_w = (width - 2 * margin_x - (cols - 1) * gap_x) // cols

    f_eyebrow = ImageFont.truetype(bold_font_path, 24)
    f_title = ImageFont.truetype(bold_font_path, 48)
    f_subtitle = ImageFont.truetype(reg_font_path, 26)
    f_badge = ImageFont.truetype(bold_font_path, 22)
    f_card_title = ImageFont.truetype(bold_font_path, 30)
    f_card_time = ImageFont.truetype(reg_font_path, 22)
    f_item = ImageFont.truetype(reg_font_path, 24)
    f_cap_title = ImageFont.truetype(bold_font_path, 32)
    f_cap_body = ImageFont.truetype(reg_font_path, 24)

    # Scratch draw context for accurate text measurement
    scratch = ImageDraw.Draw(Image.new("RGB", (10, 10)))

    header_title_lines = wrap_text_px(scratch, data["title"], f_title, width - 2 * margin_x - 40)
    subtitle_text = f"{data.get('niche', '')}  |  {data.get('duration', '')}".strip(" |")
    subtitle_lines = wrap_text_px(scratch, subtitle_text, f_subtitle, width - 2 * margin_x - 40) if subtitle_text else []
    header_h = 84 + len(header_title_lines) * 60 + len(subtitle_lines) * 36 + 34

    # Measure each module card height
    card_layouts = []
    for idx, mod in enumerate(data["modules"]):
        title_lines = wrap_text_px(scratch, mod["title"], f_card_title, card_w - 56)
        concept_lines_all: list[list[str]] = []
        for c in mod.get("concepts", [])[:6]:
            c_lines = wrap_text_px(scratch, f"• {c['name']}", f_item, card_w - 64)
            concept_lines_all.append(c_lines)
        total_item_lines = sum(len(x) for x in concept_lines_all)
        h = (
            62  # top stripe + badge row
            + len(title_lines) * 38
            + 18
            + total_item_lines * 32
            + max(0, len(concept_lines_all) - 1) * 6
            + 34
        )
        card_layouts.append(
            {
                "idx": idx,
                "mod": mod,
                "title_lines": title_lines,
                "concept_lines": concept_lines_all,
                "height": max(h, 220),
            }
        )

    # Group into rows so cards in the same row align nicely
    rows = [card_layouts[i : i + cols] for i in range(0, len(card_layouts), cols)]
    row_heights = [max(c["height"] for c in row) for row in rows]

    capstone = data.get("capstone", {})
    cap_title_lines = wrap_text_px(scratch, capstone.get("title", ""), f_cap_title, width - 2 * margin_x - 72)
    cap_summary_lines = wrap_text_px(scratch, capstone.get("summary", ""), f_cap_body, width - 2 * margin_x - 72)
    capstone_h = 70 + len(cap_title_lines) * 42 + len(cap_summary_lines) * 34 + 36

    total_h = header_h + 44 + sum(row_heights) + max(0, len(rows) - 1) * gap_y + 64 + capstone_h + 60

    img = Image.new("RGB", (width, total_h), (248, 250, 252))
    draw = ImageDraw.Draw(img)

    # Top header banner
    draw.rectangle([(0, 0), (width, header_h)], fill=PALETTE["primary"])
    y = 32
    draw.text((margin_x, y), labels["roadmap_title"], font=f_eyebrow, fill=(147, 197, 253))
    y += 38
    for line in header_title_lines:
        draw.text((margin_x, y), line, font=f_title, fill=PALETTE["white"])
        y += 60
    y += 6
    for line in subtitle_lines:
        draw.text((margin_x, y), line, font=f_subtitle, fill=(226, 232, 240))
        y += 36

    # Draw module cards
    cur_y = header_h + 44
    for r_idx, row in enumerate(rows):
        row_h = row_heights[r_idx]
        row_start_x = (width - card_w) // 2 if len(row) == 1 and cols == 2 else margin_x
        for c_idx, card in enumerate(row):
            x0 = row_start_x + c_idx * (card_w + gap_x)
            y0 = cur_y
            x1 = x0 + card_w
            y1 = y0 + row_h
            color = PHASE_COLORS[card["idx"] % len(PHASE_COLORS)]

            # Subtle shadow
            draw.rounded_rectangle([(x0 + 4, y0 + 6), (x1 + 4, y1 + 6)], radius=18, fill=(226, 232, 240))
            # Card body
            draw.rounded_rectangle([(x0, y0), (x1, y1)], radius=18, fill=PALETTE["white"], outline=PALETTE["border"], width=2)
            # Top color accent bar
            draw.rounded_rectangle([(x0, y0), (x1, y0 + 16)], radius=10, fill=color)
            draw.rectangle([(x0, y0 + 8), (x1, y0 + 16)], fill=color)

            # Badge + time estimate
            badge_text = f"{labels['module_prefix']} {card['idx'] + 1}"
            b_box = draw.textbbox((0, 0), badge_text, font=f_badge)
            bw = (b_box[2] - b_box[0]) + 28
            draw.rounded_rectangle([(x0 + 24, y0 + 28), (x0 + 24 + bw, y0 + 62)], radius=10, fill=color)
            draw.text((x0 + 38, y0 + 32), badge_text, font=f_badge, fill=PALETTE["white"])

            time_est = card["mod"].get("duration", "")
            if time_est:
                t_box = draw.textbbox((0, 0), time_est, font=f_card_time)
                tw = t_box[2] - t_box[0]
                draw.text((x1 - 26 - tw, y0 + 34), time_est, font=f_card_time, fill=PALETTE["muted"])

            ty = y0 + 76
            for line in card["title_lines"]:
                draw.text((x0 + 26, ty), line, font=f_card_title, fill=PALETTE["ink"])
                ty += 38
            ty += 12

            for c_lines in card["concept_lines"]:
                for line in c_lines:
                    draw.text((x0 + 30, ty), line, font=f_item, fill=PALETTE["muted"])
                    ty += 32
                ty += 6

            # Horizontal connector arrow between cards in the same row
            if c_idx < len(row) - 1:
                ax0 = x1 + 6
                ax1 = x1 + gap_x - 8
                ay = y0 + row_h // 2
                draw.line([(ax0, ay), (ax1 - 10, ay)], fill=PALETTE["accent"], width=5)
                draw.polygon([(ax1, ay), (ax1 - 14, ay - 9), (ax1 - 14, ay + 9)], fill=PALETTE["accent"])

        # Downward arrow to next row or capstone
        mid_x = width // 2
        ay0 = cur_y + row_h + 8
        ay1 = cur_y + row_h + (gap_y if r_idx < len(rows) - 1 else 64) - 8
        draw.line([(mid_x, ay0), (mid_x, ay1 - 10)], fill=PALETTE["accent"], width=5)
        draw.polygon([(mid_x, ay1), (mid_x - 10, ay1 - 14), (mid_x + 10, ay1 - 14)], fill=PALETTE["accent"])

        cur_y += row_h + (gap_y if r_idx < len(rows) - 1 else 64)

    # Capstone banner card
    cx0, cy0, cx1, cy1 = margin_x, cur_y, width - margin_x, cur_y + capstone_h
    draw.rounded_rectangle([(cx0 + 4, cy0 + 6), (cx1 + 4, cy1 + 6)], radius=18, fill=(226, 232, 240))
    draw.rounded_rectangle([(cx0, cy0), (cx1, cy1)], radius=18, fill=(255, 251, 235), outline=(217, 119, 6), width=3)

    cb_text = labels["capstone_badge"]
    cb_box = draw.textbbox((0, 0), cb_text, font=f_badge)
    cb_w = (cb_box[2] - cb_box[0]) + 30
    draw.rounded_rectangle([(cx0 + 28, cy0 + 22), (cx0 + 28 + cb_w, cy0 + 56)], radius=10, fill=(217, 119, 6))
    draw.text((cx0 + 43, cy0 + 26), cb_text, font=f_badge, fill=PALETTE["white"])

    ty = cy0 + 70
    for line in cap_title_lines:
        draw.text((cx0 + 28, ty), line, font=f_cap_title, fill=(120, 53, 15))
        ty += 42
    for line in cap_summary_lines:
        draw.text((cx0 + 28, ty), line, font=f_cap_body, fill=PALETTE["ink"])
        ty += 34

    out_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(out_path, format="PNG", optimize=True)
    return reg_font_path


# --- DOCX OOXML helpers ---

def cm_to_dxa(val_cm: float) -> int:
    return int(round(val_cm * 1440.0 / 2.54))


def set_fixed_table_width(table: Any, col_widths_cm: list[float]) -> None:
    """Lock exact table, grid, and cell widths so tables align identically in Word and PDF."""
    total_dxa = sum(cm_to_dxa(w) for w in col_widths_cm)
    tbl = table._tbl
    tbl_pr = tbl.tblPr

    for tag in ("w:tblW", "w:tblLayout", "w:tblInd"):
        existing = tbl_pr.find(qn(tag))
        if existing is not None:
            tbl_pr.remove(existing)

    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(total_dxa))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_w)

    tbl_ind = OxmlElement("w:tblInd")
    tbl_ind.set(qn("w:w"), "0")
    tbl_ind.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_ind)

    tbl_layout = OxmlElement("w:tblLayout")
    tbl_layout.set(qn("w:type"), "fixed")
    tbl_pr.append(tbl_layout)

    old_grid = tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        tbl.remove(old_grid)
    new_grid = OxmlElement("w:tblGrid")
    for w_cm in col_widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(cm_to_dxa(w_cm)))
        new_grid.append(gc)
    tbl_pr.addnext(new_grid)

    for row in table.rows:
        # Handle merged cells (e.g., gridSpan=2 hero row) without distorting column widths
        col_idx = 0
        seen_tcs: set[int] = set()
        for cell in row.cells:
            tc_id = id(cell._tc)
            if tc_id in seen_tcs:
                col_idx += 1
                continue
            seen_tcs.add(tc_id)
            tc_pr = cell._tc.get_or_add_tcPr()
            span_el = tc_pr.find(qn("w:gridSpan"))
            span = int(span_el.get(qn("w:val"))) if span_el is not None else 1
            span_dxa = sum(cm_to_dxa(w) for w in col_widths_cm[col_idx : col_idx + span])
            old_tc_w = tc_pr.find(qn("w:tcW"))
            if old_tc_w is not None:
                tc_pr.remove(old_tc_w)
            tc_w = OxmlElement("w:tcW")
            tc_w.set(qn("w:w"), str(span_dxa))
            tc_w.set(qn("w:type"), "dxa")
            tc_pr.append(tc_w)
            col_idx += 1


def set_cell_borders(cell: Any, **sides: tuple[str, str, str]) -> None:
    """Override individual cell borders: side=('single'|'none', sz, color_hex)."""
    tc_pr = cell._tc.get_or_add_tcPr()
    existing = tc_pr.find(qn("w:tcBorders"))
    if existing is not None:
        tc_pr.remove(existing)
    tc_bdr = OxmlElement("w:tcBorders")
    for side, (val, sz, color) in sides.items():
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        if val != "none":
            el.set(qn("w:sz"), sz)
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)
        tc_bdr.append(el)
    tc_pr.append(tc_bdr)


def set_cell_shading(cell: Any, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tc_pr.append(shd)


def set_cell_margins(cell: Any, top: int = 100, bottom: int = 100, left: int = 140, right: int = 140) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tc_mar.append(node)
    tc_pr.append(tc_mar)


def set_table_borders(table: Any, color_hex: str = "CBD5E1", sz: str = "4") -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f'  <w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color_hex}"/>'
        f"</w:tblBorders>"
    )
    tbl_pr.append(borders)


def set_callout_borders(table: Any, accent_hex: str) -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="none"/>'
        f'  <w:bottom w:val="none"/>'
        f'  <w:right w:val="none"/>'
        f'  <w:insideH w:val="none"/>'
        f'  <w:insideV w:val="none"/>'
        f'  <w:left w:val="single" w:sz="24" w:space="0" w:color="{accent_hex}"/>'
        f"</w:tblBorders>"
    )
    tbl_pr.append(borders)


def prevent_row_split(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def set_repeat_header(row: Any) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:tblHeader"))


def add_hyperlink(paragraph: Any, text: str, url: str, font_name: str, font_size: float = 9.5) -> None:
    """Insert a clickable OOXML hyperlink run into a paragraph."""
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")

    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), font_name)
    r_fonts.set(qn("w:hAnsi"), font_name)
    r_fonts.set(qn("w:cs"), font_name)
    r_pr.append(r_fonts)

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "1D4ED8")
    r_pr.append(color)

    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    r_pr.append(u)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(font_size * 2)))
    r_pr.append(sz)

    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_page_number_fields(paragraph: Any, prefix: str, font_name: str) -> None:
    def _add_field(field_name: str) -> None:
        r_begin = paragraph.add_run()
        r_begin.font.name = font_name
        r_begin.font.size = Pt(8.5)
        r_begin.font.color.rgb = RGBColor(*PALETTE["muted"])
        fld1 = OxmlElement("w:fldChar")
        fld1.set(qn("w:fldCharType"), "begin")
        r_begin._r.append(fld1)

        r_instr = paragraph.add_run()
        r_instr.font.name = font_name
        r_instr.font.size = Pt(8.5)
        instr = OxmlElement("w:instrText")
        instr.set(qn("xml:space"), "preserve")
        instr.text = f" {field_name} "
        r_instr._r.append(instr)

        r_end = paragraph.add_run()
        r_end.font.name = font_name
        r_end.font.size = Pt(8.5)
        fld2 = OxmlElement("w:fldChar")
        fld2.set(qn("w:fldCharType"), "end")
        r_end._r.append(fld2)

    r0 = paragraph.add_run(f"{prefix} ")
    r0.font.name = font_name
    r0.font.size = Pt(8.5)
    r0.font.color.rgb = RGBColor(*PALETTE["muted"])
    _add_field("PAGE")
    r1 = paragraph.add_run(" / ")
    r1.font.name = font_name
    r1.font.size = Pt(8.5)
    r1.font.color.rgb = RGBColor(*PALETTE["muted"])
    _add_field("NUMPAGES")


def style_run(run: Any, font_name: str, size: float, bold: bool = False, italic: bool = False, color: tuple[int, int, int] = PALETTE["ink"]) -> None:
    run.font.name = font_name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = RGBColor(*color)


def pick_mono_font_name() -> str:
    system = platform.system()
    if system == "Windows":
        return "Consolas"
    if system == "Darwin":
        return "Menlo"
    return "DejaVu Sans Mono"


def add_rich_text(
    paragraph: Any,
    text: str,
    font_name: str,
    size: float,
    bold: bool = False,
    italic: bool = False,
    color: tuple[int, int, int] = PALETTE["ink"],
) -> None:
    """Render plain text with inline `code` spans styled in monospace."""
    mono_font = pick_mono_font_name()
    parts = re.split(r"(`[^`]+`)", str(text))
    for part in parts:
        if not part:
            continue
        if part.startswith("`") and part.endswith("`") and len(part) >= 2:
            r = paragraph.add_run(part[1:-1])
            style_run(r, mono_font, max(8.0, size - 0.4), bold=bold, italic=False, color=PALETTE["primary"])
        else:
            r = paragraph.add_run(part)
            style_run(r, font_name, size, bold=bold, italic=italic, color=color)


def add_section_heading(doc: Document, text: str, font_name: str) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    # Subtle bottom rule under major section headings
    p_pr = p._p.get_or_add_pPr()
    p_bdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'  <w:bottom w:val="single" w:sz="10" w:space="4" w:color="{PALETTE["primary_hex"]}"/>'
        f"</w:pBdr>"
    )
    p_pr.append(p_bdr)
    r = p.add_run(text)
    style_run(r, font_name, 14.5, bold=True, color=PALETTE["primary"])


def add_callout_box(doc: Document, title: str, bg_hex: str, accent_hex: str, font_name: str, width_cm: float = 18.0) -> Any:
    """Create a 1x1 callout table and return its cell for populating content."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_fixed_table_width(tbl, [width_cm])
    set_callout_borders(tbl, accent_hex)
    prevent_row_split(tbl.rows[0])

    cell = tbl.cell(0, 0)
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top=115, bottom=115, left=170, right=150)

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(title)
    accent_rgb = tuple(int(accent_hex[i : i + 2], 16) for i in (0, 2, 4))
    style_run(r, font_name, 10.5, bold=True, color=accent_rgb)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)
    return cell


def build_docx(data: dict[str, Any], roadmap_png: Path, out_docx: Path, labels: dict[str, str]) -> None:
    doc = Document()
    font_name = pick_docx_font_name()
    content_w = 18.0

    # Configure A4 page with balanced 1.5cm side margins (printable width = 18.0cm for crisp 4-col tables)
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(1.7)
    section.bottom_margin = Cm(1.7)
    section.left_margin = Cm(1.5)
    section.right_margin = Cm(1.5)
    section.different_first_page_header_footer = True

    # Base Normal style (explicit rFonts ensures clean Vietnamese diacritics across Word & LibreOffice)
    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(10)
    normal.font.color.rgb = RGBColor(*PALETTE["ink"])
    r_pr = normal.element.get_or_add_rPr()
    r_fonts = OxmlElement("w:rFonts")
    for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
        r_fonts.set(qn(f"w:{attr}"), font_name)
    r_pr.append(r_fonts)
    normal.paragraph_format.line_spacing = 1.18
    normal.paragraph_format.space_after = Pt(4)

    # Running Header & Footer (pages 2+)
    hdr_p = section.header.paragraphs[0]
    hdr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_hdr = hdr_p.add_run(f"DuckieLearn  |  {data['title']}")
    style_run(r_hdr, font_name, 8.5, italic=True, color=PALETTE["muted"])

    ftr_p = section.footer.paragraphs[0]
    ftr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_page_number_fields(ftr_p, labels["page"], font_name)

    # --- Unified Hero Header + Metadata Card (single table eliminates Word border/margin overhang) ---
    header_tbl = doc.add_table(rows=3, cols=2)
    header_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    header_tbl.autofit = False
    set_table_borders(header_tbl, PALETTE["border_hex"], sz="4")

    hero_cell = header_tbl.cell(0, 0).merge(header_tbl.cell(0, 1))
    prevent_row_split(header_tbl.rows[0])
    set_cell_shading(hero_cell, PALETTE["primary_hex"])
    set_cell_borders(
        hero_cell,
        top=("single", "6", PALETTE["primary_hex"]),
        left=("single", "6", PALETTE["primary_hex"]),
        right=("single", "6", PALETTE["primary_hex"]),
        bottom=("single", "6", PALETTE["primary_hex"]),
    )
    set_cell_margins(hero_cell, top=210, bottom=210, left=220, right=220)

    hp0 = hero_cell.paragraphs[0]
    hp0.paragraph_format.space_after = Pt(4)
    style_run(hp0.add_run("DUCKIELEARN  •  KNOWLEDGE FRAMEWORK"), font_name, 8.5, bold=True, color=(147, 197, 253))

    hp1 = hero_cell.add_paragraph()
    hp1.paragraph_format.space_after = Pt(6)
    style_run(hp1.add_run(data["title"]), font_name, 19.5, bold=True, color=PALETTE["white"])

    if data.get("subtitle"):
        hp2 = hero_cell.add_paragraph()
        hp2.paragraph_format.space_after = Pt(0)
        style_run(hp2.add_run(data["subtitle"]), font_name, 10.5, color=(226, 232, 240))

    meta_rows = [
        (labels["niche"], data.get("niche", "-"), labels["duration"], data.get("duration", "-")),
        (labels["level"], data.get("learner_background", "-"), labels["outcome"], data.get("target_outcome", "-")),
    ]
    for r_idx, (k1, v1, k2, v2) in enumerate(meta_rows, start=1):
        row = header_tbl.rows[r_idx]
        prevent_row_split(row)
        for c_idx, (k, v) in enumerate(((k1, v1), (k2, v2))):
            cell = row.cells[c_idx]
            set_cell_shading(cell, PALETTE["bg_soft_hex"])
            set_cell_margins(cell, top=90, bottom=90, left=140, right=140)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            style_run(p.add_run(f"{k}: "), font_name, 9.5, bold=True, color=PALETTE["primary"])
            style_run(p.add_run(str(v)), font_name, 9.5, color=PALETTE["ink"])

    set_fixed_table_width(header_tbl, [content_w / 2, content_w / 2])

    # --- 1. Overview & Roadmap Image ---
    add_section_heading(doc, labels["overview"], font_name)
    for para_text in data.get("overview", []):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(5)
        style_run(p.add_run(para_text), font_name, 10, color=PALETTE["ink"])

    if roadmap_png.exists():
        img_p = doc.add_paragraph()
        img_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        img_p.paragraph_format.space_before = Pt(6)
        img_p.paragraph_format.space_after = Pt(2)
        img_p.paragraph_format.keep_with_next = True
        with Image.open(roadmap_png) as im:
            aspect = im.height / max(1, im.width)
        target_w = 17.8
        if target_w * aspect > 19.5:
            img_p.add_run().add_picture(str(roadmap_png), height=Cm(19.5))
        else:
            img_p.add_run().add_picture(str(roadmap_png), width=Cm(target_w))

        cap_p = doc.add_paragraph()
        cap_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cap_p.paragraph_format.space_after = Pt(10)
        style_run(cap_p.add_run(labels["roadmap_caption"]), font_name, 8.8, italic=True, color=PALETTE["muted"])

    # --- 2. Suggested Study Plan ---
    study_plan = data.get("study_plan", [])
    if study_plan:
        add_section_heading(doc, labels["study_plan"], font_name)
        sp_tbl = doc.add_table(rows=1 + len(study_plan), cols=3)
        sp_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        sp_tbl.autofit = False
        set_table_borders(sp_tbl, PALETTE["border_hex"])
        col_widths_cm = [3.4, 7.6, 7.0]
        headers = [labels["day"], labels["focus"], labels["deliverable"]]

        hdr_row = sp_tbl.rows[0]
        set_repeat_header(hdr_row)
        prevent_row_split(hdr_row)
        for i, h_text in enumerate(headers):
            c = hdr_row.cells[i]
            set_cell_shading(c, PALETTE["primary_hex"])
            set_cell_margins(c, top=90, bottom=90, left=110, right=110)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.keep_with_next = True
            style_run(p.add_run(h_text), font_name, 9.5, bold=True, color=PALETTE["white"])

        for idx, item in enumerate(study_plan):
            row = sp_tbl.rows[idx + 1]
            prevent_row_split(row)
            bg = PALETTE["bg_soft_hex"] if idx % 2 == 1 else "FFFFFF"
            vals = [item.get("day", ""), item.get("focus", ""), item.get("deliverable", "")]
            for i, val in enumerate(vals):
                c = row.cells[i]
                set_cell_shading(c, bg)
                set_cell_margins(c, top=80, bottom=80, left=110, right=110)
                p = c.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                style_run(p.add_run(str(val)), font_name, 9.3, bold=(i == 0), color=PALETTE["ink"])

        set_fixed_table_width(sp_tbl, col_widths_cm)

    # --- 3. Modular Knowledge Framework ---
    add_section_heading(doc, labels["modules_heading"], font_name)
    for m_idx, mod in enumerate(data.get("modules", []), start=1):
        # Module banner bar
        mod_color = PHASE_COLORS[(m_idx - 1) % len(PHASE_COLORS)]
        mod_hex = "{:02X}{:02X}{:02X}".format(*mod_color)

        banner = doc.add_table(rows=1, cols=1)
        banner.alignment = WD_TABLE_ALIGNMENT.CENTER
        banner.autofit = False
        set_table_borders(banner, mod_hex, sz="4")
        prevent_row_split(banner.rows[0])
        b_cell = banner.cell(0, 0)
        set_cell_shading(b_cell, mod_hex)
        set_cell_margins(b_cell, top=100, bottom=100, left=160, right=160)
        set_fixed_table_width(banner, [content_w])

        bp = b_cell.paragraphs[0]
        bp.paragraph_format.space_after = Pt(0)
        bp.paragraph_format.keep_with_next = True
        style_run(bp.add_run(f"{labels['module_prefix']} {m_idx}: {mod['title']}"), font_name, 11.5, bold=True, color=PALETTE["white"])
        if mod.get("duration"):
            style_run(bp.add_run(f"   ({mod['duration']})"), font_name, 9.5, color=(226, 232, 240))

        # Goal line
        if mod.get("goal"):
            gp = doc.add_paragraph()
            gp.paragraph_format.space_before = Pt(5)
            gp.paragraph_format.space_after = Pt(6)
            gp.paragraph_format.keep_with_next = True
            style_run(gp.add_run(f"{labels['goal']}: "), font_name, 9.8, bold=True, color=mod_color)
            style_run(gp.add_run(mod["goal"]), font_name, 9.8, color=PALETTE["ink"])

        # Concepts table (4 cols: Concept | How to learn | Plain-language explanation | Curated resources)
        concepts = mod.get("concepts", [])
        if concepts:
            c_tbl = doc.add_table(rows=1 + len(concepts), cols=4)
            c_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            c_tbl.autofit = False
            set_table_borders(c_tbl, PALETTE["border_hex"])
            c_widths_cm = [3.5, 4.3, 6.0, 4.2]
            c_headers = [
                labels["concept_col"],
                labels["howto_col"],
                labels["explain_col"],
                labels["sources_col"],
            ]

            h_row = c_tbl.rows[0]
            set_repeat_header(h_row)
            prevent_row_split(h_row)
            for i, h_text in enumerate(c_headers):
                cell = h_row.cells[i]
                set_cell_shading(cell, PALETTE["bg_soft_hex"])
                set_cell_margins(cell, top=80, bottom=80, left=85, right=85)
                p = cell.paragraphs[0]
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.keep_with_next = True
                style_run(p.add_run(h_text), font_name, 9.0, bold=True, color=PALETTE["primary"])

            for idx, concept in enumerate(concepts):
                row = c_tbl.rows[idx + 1]
                prevent_row_split(row)

                # Col 0: Concept name + short role
                c0 = row.cells[0]
                c0.vertical_alignment = WD_ALIGN_VERTICAL.TOP
                set_cell_margins(c0, top=75, bottom=75, left=85, right=85)
                p0 = c0.paragraphs[0]
                p0.paragraph_format.space_after = Pt(2)
                style_run(p0.add_run(concept["name"]), font_name, 9.0, bold=True, color=PALETTE["ink"])
                if concept.get("why"):
                    p0b = c0.add_paragraph()
                    p0b.paragraph_format.space_after = Pt(0)
                    style_run(p0b.add_run(concept["why"]), font_name, 8.4, color=PALETTE["muted"])

                # Col 1: How to learn
                c1 = row.cells[1]
                c1.vertical_alignment = WD_ALIGN_VERTICAL.TOP
                set_cell_margins(c1, top=75, bottom=75, left=85, right=85)
                p1 = c1.paragraphs[0]
                p1.paragraph_format.space_after = Pt(0)
                add_rich_text(p1, concept.get("how_to_learn", ""), font_name, 8.7, color=PALETTE["ink"])

                # Col 2: Plain-language explanation (jargon + rationale + everyday analogy)
                c2 = row.cells[2]
                c2.vertical_alignment = WD_ALIGN_VERTICAL.TOP
                set_cell_margins(c2, top=75, bottom=75, left=85, right=85)
                exp = concept.get("explanation")
                if isinstance(exp, dict):
                    exp_parts = [
                        (labels["exp_terms"], exp.get("terms", "")),
                        (labels["exp_why"], exp.get("why_this_way", "")),
                        (labels["exp_analogy"], exp.get("analogy", "")),
                    ]
                    exp_parts = [(k, v) for k, v in exp_parts if v]
                    for e_i, (e_label, e_text) in enumerate(exp_parts):
                        pe = c2.paragraphs[0] if e_i == 0 else c2.add_paragraph()
                        pe.paragraph_format.space_after = Pt(3 if e_i < len(exp_parts) - 1 else 0)
                        style_run(pe.add_run(f"{e_label}: "), font_name, 8.5, bold=True, color=PALETTE["accent"])
                        add_rich_text(pe, e_text, font_name, 8.5, color=PALETTE["ink"])
                elif isinstance(exp, str) and exp.strip():
                    pe = c2.paragraphs[0]
                    pe.paragraph_format.space_after = Pt(0)
                    add_rich_text(pe, exp.strip(), font_name, 8.5, color=PALETTE["ink"])
                else:
                    pe = c2.paragraphs[0]
                    pe.paragraph_format.space_after = Pt(0)
                    style_run(pe.add_run("-"), font_name, 8.5, color=PALETTE["muted"])

                # Col 3: Curated resources (clickable links)
                c3 = row.cells[3]
                c3.vertical_alignment = WD_ALIGN_VERTICAL.TOP
                set_cell_margins(c3, top=75, bottom=75, left=85, right=85)
                resources = concept.get("resources", [])
                for r_i, res in enumerate(resources):
                    pr = c3.paragraphs[0] if r_i == 0 else c3.add_paragraph()
                    pr.paragraph_format.space_after = Pt(3 if r_i < len(resources) - 1 else 0)
                    style_run(pr.add_run("• "), font_name, 8.5, color=PALETTE["accent"])
                    url = res.get("url", "").strip()
                    r_title = res.get("title", url or "Resource")
                    if url.startswith(("http://", "https://")):
                        add_hyperlink(pr, r_title, url, font_name, font_size=8.5)
                    else:
                        style_run(pr.add_run(r_title), font_name, 8.5, color=PALETTE["ink"])
                    if res.get("note"):
                        style_run(pr.add_run(f" — {res['note']}"), font_name, 8.2, color=PALETTE["muted"])

            set_fixed_table_width(c_tbl, c_widths_cm)

            sp = doc.add_paragraph()
            sp.paragraph_format.space_before = Pt(0)
            sp.paragraph_format.space_after = Pt(4)

        # Examples box
        examples = mod.get("examples", [])
        if examples:
            ex_cell = add_callout_box(doc, labels["examples"], PALETTE["example_bg_hex"], PALETTE["example_border_hex"], font_name)
            for ex in examples:
                ep = ex_cell.add_paragraph()
                ep.paragraph_format.space_after = Pt(3)
                if isinstance(ex, dict):
                    style_run(ep.add_run(f"▸ {ex.get('title', '')}: "), font_name, 9.5, bold=True, color=PALETTE["ink"])
                    add_rich_text(ep, ex.get("detail", ""), font_name, 9.4, color=PALETTE["ink"])
                else:
                    add_rich_text(ep, f"▸ {ex}", font_name, 9.4, color=PALETTE["ink"])

        # Mini-exercises box
        exercises = mod.get("mini_exercises", [])
        if exercises:
            mc_cell = add_callout_box(doc, labels["exercises"], PALETTE["exercise_bg_hex"], PALETTE["exercise_border_hex"], font_name)
            for idx_e, ex in enumerate(exercises, start=1):
                ep = mc_cell.add_paragraph()
                ep.paragraph_format.space_after = Pt(3)
                if isinstance(ex, dict):
                    style_run(ep.add_run(f"☐ {idx_e}. {ex.get('title', '')}: "), font_name, 9.5, bold=True, color=PALETTE["ink"])
                    add_rich_text(ep, ex.get("task", ""), font_name, 9.4, color=PALETTE["ink"])
                    if ex.get("done_criteria"):
                        dp = mc_cell.add_paragraph()
                        dp.paragraph_format.left_indent = Cm(0.5)
                        dp.paragraph_format.space_after = Pt(4)
                        style_run(dp.add_run(f"→ {labels['done_criteria']}: "), font_name, 8.8, bold=True, color=(5, 122, 85))
                        add_rich_text(dp, ex["done_criteria"], font_name, 8.8, italic=True, color=PALETTE["muted"])
                else:
                    add_rich_text(ep, f"☐ {idx_e}. {ex}", font_name, 9.4, color=PALETTE["ink"])

    # --- 4. Final Capstone Project ---
    capstone = data.get("capstone", {})
    if capstone:
        add_section_heading(doc, labels["capstone_heading"], font_name)
        cap_cell = add_callout_box(
            doc,
            capstone.get("title", labels["capstone_badge"]),
            PALETTE["capstone_bg_hex"],
            PALETTE["capstone_border_hex"],
            font_name,
        )
        if capstone.get("summary"):
            p = cap_cell.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            style_run(p.add_run(f"{labels['capstone_brief']}: "), font_name, 9.6, bold=True, color=PALETTE["ink"])
            style_run(p.add_run(capstone["summary"]), font_name, 9.6, color=PALETTE["ink"])

        for field_key, heading_key, bullet in (
            ("requirements", "capstone_reqs", "•"),
            ("milestones", "capstone_milestones", "▸"),
            ("checklist", "capstone_checklist", "☐"),
            ("stretch_goals", "capstone_stretch", "+"),
        ):
            items = capstone.get(field_key, [])
            if not items:
                continue
            hp = cap_cell.add_paragraph()
            hp.paragraph_format.space_before = Pt(5)
            hp.paragraph_format.space_after = Pt(2)
            style_run(hp.add_run(labels[heading_key]), font_name, 9.6, bold=True, color=(146, 64, 14))
            for it in items:
                ip = cap_cell.add_paragraph()
                ip.paragraph_format.left_indent = Cm(0.4)
                ip.paragraph_format.space_after = Pt(2)
                add_rich_text(ip, f"{bullet} {it}", font_name, 9.3, color=PALETTE["ink"])

    # --- 5. Out of Scope / Anti-Rabbit-Hole ---
    skip_items = data.get("out_of_scope", [])
    if skip_items:
        add_section_heading(doc, labels["out_of_scope"], font_name)
        w_cell = add_callout_box(doc, labels["out_of_scope_box"], PALETTE["warn_bg_hex"], PALETTE["warn_border_hex"], font_name)
        for it in skip_items:
            wp = w_cell.add_paragraph()
            wp.paragraph_format.space_after = Pt(2)
            style_run(wp.add_run(f"• {it}"), font_name, 9.4, color=PALETTE["ink"])

    # --- 6. Next Steps (Go Deeper or Go Broader toward Mastery) ---
    next_steps = data.get("next_steps")
    if isinstance(next_steps, dict) and any(
        next_steps.get(k) for k in ("context", "deep_dive", "broaden", "mastery_advice")
    ):
        add_section_heading(doc, labels["next_steps_heading"], font_name)
        if next_steps.get("context"):
            cp = doc.add_paragraph()
            cp.paragraph_format.space_after = Pt(6)
            add_rich_text(cp, str(next_steps["context"]), font_name, 9.8, color=PALETTE["ink"])

        for track_key, label_key, bg_hex, border_hex in (
            ("deep_dive", "next_steps_deep", PALETTE["deep_bg_hex"], PALETTE["deep_border_hex"]),
            ("broaden", "next_steps_broaden", PALETTE["broaden_bg_hex"], PALETTE["broaden_border_hex"]),
        ):
            tracks = next_steps.get(track_key, [])
            if not tracks:
                continue
            t_cell = add_callout_box(doc, labels[label_key], bg_hex, border_hex, font_name)
            for idx_t, item in enumerate(tracks):
                tp = t_cell.add_paragraph()
                tp.paragraph_format.space_before = Pt(3 if idx_t > 0 else 0)
                tp.paragraph_format.space_after = Pt(2)
                if isinstance(item, dict):
                    title = str(item.get("title", "")).strip()
                    why = str(item.get("why", "")).strip()
                    style_run(tp.add_run(f"▸ {title}"), font_name, 9.5, bold=True, color=PALETTE["ink"])
                    if why:
                        style_run(tp.add_run(": "), font_name, 9.4, bold=True, color=PALETTE["ink"])
                        add_rich_text(tp, why, font_name, 9.3, color=PALETTE["ink"])

                    topics = item.get("topics")
                    if topics:
                        top_str = " · ".join(str(x) for x in topics) if isinstance(topics, list) else str(topics)
                        ptop = t_cell.add_paragraph()
                        ptop.paragraph_format.left_indent = Cm(0.45)
                        ptop.paragraph_format.space_after = Pt(2)
                        style_run(ptop.add_run(f"{labels['next_steps_topics']}: "), font_name, 8.8, bold=True, color=PALETTE["primary"])
                        add_rich_text(ptop, top_str, font_name, 8.8, color=PALETTE["muted"])

                    resources = item.get("resources", [])
                    if resources:
                        pres = t_cell.add_paragraph()
                        pres.paragraph_format.left_indent = Cm(0.45)
                        pres.paragraph_format.space_after = Pt(2)
                        style_run(pres.add_run(f"{labels['next_steps_sources']}: "), font_name, 8.8, bold=True, color=PALETTE["accent"])
                        for r_i, res in enumerate(resources):
                            if r_i > 0:
                                style_run(pres.add_run("  |  "), font_name, 8.5, color=PALETTE["muted"])
                            if isinstance(res, dict):
                                url = res.get("url", "").strip()
                                r_title = res.get("title", url or "Resource")
                                if url.startswith(("http://", "https://")):
                                    add_hyperlink(pres, r_title, url, font_name, font_size=8.6)
                                else:
                                    style_run(pres.add_run(r_title), font_name, 8.6, color=PALETTE["ink"])
                                if res.get("note"):
                                    style_run(pres.add_run(f" ({res['note']})"), font_name, 8.3, color=PALETTE["muted"])
                            else:
                                style_run(pres.add_run(str(res)), font_name, 8.6, color=PALETTE["ink"])
                else:
                    add_rich_text(tp, f"▸ {item}", font_name, 9.4, color=PALETTE["ink"])

        advice = next_steps.get("mastery_advice")
        if advice:
            ap = doc.add_paragraph()
            ap.paragraph_format.space_before = Pt(2)
            ap.paragraph_format.space_after = Pt(6)
            style_run(ap.add_run(f"★ {labels['next_steps_advice']}: "), font_name, 9.5, bold=True, color=PALETTE["primary"])
            advice_text = " ".join(str(x) for x in advice) if isinstance(advice, list) else str(advice)
            add_rich_text(ap, advice_text, font_name, 9.5, color=PALETTE["ink"])

    out_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_docx)


# --- Cross-platform DOCX -> PDF conversion ---

def find_soffice() -> str | None:
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    for candidate in (
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if Path(candidate).exists():
            return candidate
    return None


def convert_docx_to_pdf(docx_path: Path, pdf_path: Path) -> str:
    """Convert DOCX to PDF using Microsoft Word (Win/macOS) or LibreOffice."""
    docx_abs = str(docx_path.resolve())
    pdf_abs = str(pdf_path.resolve())
    system = platform.system()

    # Strategy 1: Windows Microsoft Word COM (zero extra pip packages)
    if system == "Windows":
        ps_script = (
            "$ErrorActionPreference = 'Stop'; "
            "$word = New-Object -ComObject Word.Application; "
            "$word.Visible = $false; "
            "$word.DisplayAlerts = 0; "
            "try { "
            "  $doc = $word.Documents.Open($env:DUCKIE_DOCX, $false, $true); "
            "  try { $doc.ExportAsFixedFormat($env:DUCKIE_PDF, 17) } "
            "  finally { $doc.Close([ref]$false) } "
            "} finally { $word.Quit() }"
        )
        env = os.environ.copy()
        env["DUCKIE_DOCX"] = docx_abs
        env["DUCKIE_PDF"] = pdf_abs
        res = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
            capture_output=True,
            text=True,
            env=env,
            timeout=120,
        )
        if res.returncode == 0 and pdf_path.exists() and pdf_path.stat().st_size > 1000:
            return "microsoft-word-com"

    # Strategy 2: LibreOffice headless (Linux, macOS, Windows fallback)
    soffice = find_soffice()
    if soffice:
        res = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(pdf_path.parent.resolve()), docx_abs],
            capture_output=True,
            text=True,
            timeout=120,
        )
        expected = pdf_path.parent / f"{docx_path.stem}.pdf"
        if res.returncode == 0 and expected.exists():
            if expected.resolve() != pdf_path.resolve():
                shutil.move(str(expected), str(pdf_path))
            return "libreoffice"

    # Strategy 3: macOS Microsoft Word via AppleScript
    if system == "Darwin" and Path("/Applications/Microsoft Word.app").exists():
        # shortcut: AppleScript fallback for macOS Word without docx2pdf, upgrade if Word sandbox prompts appear
        applescript = (
            f'tell application "Microsoft Word"\n'
            f'  open POSIX file "{docx_abs}"\n'
            f'  save as active document file name POSIX file "{pdf_abs}" file format format PDF\n'
            f'  close active document saving no\n'
            f'end tell'
        )
        res = subprocess.run(["osascript", "-e", applescript], capture_output=True, text=True, timeout=120)
        if res.returncode == 0 and pdf_path.exists() and pdf_path.stat().st_size > 1000:
            return "microsoft-word-applescript"

    raise RuntimeError(
        "Could not convert DOCX to PDF: neither Microsoft Word nor LibreOffice was available. "
        "The DOCX file was saved cleanly. Install LibreOffice (`soffice`) or Microsoft Word and retry."
    )


def verify_outputs(roadmap_png: Path, docx_path: Path, pdf_path: Path | None) -> dict[str, Any]:
    """Run integrity checks on generated PNG, DOCX, and PDF."""
    report: dict[str, Any] = {}

    # 1. Verify PNG
    with Image.open(roadmap_png) as im:
        im.verify()
    with Image.open(roadmap_png) as im:
        report["png"] = {"path": str(roadmap_png), "width": im.width, "height": im.height, "bytes": roadmap_png.stat().st_size}
        assert im.width >= 1000 and im.height >= 400, "Roadmap PNG dimensions unexpectedly small"

    # 2. Verify DOCX
    d = Document(docx_path)
    report["docx"] = {
        "path": str(docx_path),
        "bytes": docx_path.stat().st_size,
        "paragraphs": len(d.paragraphs),
        "tables": len(d.tables),
        "inline_images": len(d.inline_shapes),
    }
    assert len(d.inline_shapes) >= 1, "DOCX is missing the embedded roadmap image"
    assert len(d.tables) >= 2, "DOCX is missing structured tables"

    # 3. Verify PDF (if generated)
    if pdf_path is not None:
        raw = pdf_path.read_bytes()
        assert raw.startswith(b"%PDF-"), "PDF missing %PDF- header"
        assert len(raw) > 2000, "PDF file unexpectedly small"
        # Count page objects cleanly without requiring pypdf
        page_count = len(re.findall(rb"/Type\s*/Page\b", raw))
        report["pdf"] = {"path": str(pdf_path), "bytes": len(raw), "estimated_pages": max(1, page_count)}

    return report


def validate_data(data: dict[str, Any]) -> None:
    for key in ("title", "overview", "modules", "capstone"):
        if key not in data or not data[key]:
            raise ValueError(f"Missing required field in guide JSON: '{key}'")
    if not isinstance(data["modules"], list) or len(data["modules"]) == 0:
        raise ValueError("'modules' must be a non-empty list")
    for idx, mod in enumerate(data["modules"], start=1):
        if not mod.get("title") or not mod.get("concepts"):
            raise ValueError(f"Module {idx} must include 'title' and non-empty 'concepts'")


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate DuckieLearn roadmap PNG, DOCX, and PDF from JSON.")
    parser.add_argument("--input", required=True, help="Path to guide_data.json")
    parser.add_argument("--out-dir", required=True, help="Output folder for PNG, DOCX, and PDF")
    parser.add_argument("--slug", default="", help="Optional output base filename (defaults to slugified title)")
    parser.add_argument("--docx-only", action="store_true", help="Skip PDF conversion")
    args = parser.parse_args()

    input_path = Path(args.input)
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    data = json.loads(input_path.read_text(encoding="utf-8"))
    validate_data(data)

    lang = data.get("language", "vi").lower()
    labels = LABELS["en"] if lang.startswith("en") else LABELS["vi"]
    base_name = slugify(args.slug or data.get("slug") or data["title"])

    roadmap_png = out_dir / "roadmap.png"
    docx_path = out_dir / f"{base_name}.docx"
    pdf_path = out_dir / f"{base_name}.pdf"

    font_used = render_roadmap_png(data, roadmap_png, labels)
    build_docx(data, roadmap_png, docx_path, labels)

    converter = None
    if not args.docx_only:
        converter = convert_docx_to_pdf(docx_path, pdf_path)

    report = verify_outputs(roadmap_png, docx_path, None if args.docx_only else pdf_path)
    report["diagram_font"] = font_used
    report["pdf_converter"] = converter
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        sys.exit(1)
