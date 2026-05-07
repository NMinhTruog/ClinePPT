from __future__ import annotations

import argparse
import re
import shutil
import subprocess
import tempfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.util import Inches, Pt


EMU_PER_INCH = 914400


@dataclass(frozen=True)
class MarkdownBlock:
    kind: str
    content: Any
    level: int | None = None
    language: str | None = None
    alt: str | None = None


@dataclass
class Section:
    title: str
    blocks: list[MarkdownBlock]


@dataclass
class DeckSlide:
    title: str
    sections: list[Section]


@dataclass(frozen=True)
class Theme:
    name: str = "technical"
    bg: RGBColor = RGBColor(248, 250, 252)
    navy: RGBColor = RGBColor(14, 31, 53)
    blue: RGBColor = RGBColor(38, 99, 235)
    cyan: RGBColor = RGBColor(8, 145, 178)
    green: RGBColor = RGBColor(22, 163, 74)
    orange: RGBColor = RGBColor(234, 88, 12)
    purple: RGBColor = RGBColor(124, 58, 237)
    red: RGBColor = RGBColor(220, 38, 38)
    line: RGBColor = RGBColor(217, 226, 236)
    text: RGBColor = RGBColor(30, 41, 59)
    muted: RGBColor = RGBColor(100, 116, 139)
    white: RGBColor = RGBColor(255, 255, 255)
    code_bg: RGBColor = RGBColor(15, 23, 42)
    soft_blue: RGBColor = RGBColor(219, 234, 254)
    soft_cyan: RGBColor = RGBColor(207, 250, 254)
    soft_green: RGBColor = RGBColor(220, 252, 231)
    soft_orange: RGBColor = RGBColor(255, 237, 213)
    soft_purple: RGBColor = RGBColor(237, 233, 254)
    cover_visual: str = "technical"
    airy: bool = False


def theme_for_name(name: str) -> Theme:
    if name == "technical":
        return Theme()
    if name == "ai-pastel":
        return Theme(
            name="ai-pastel",
            bg=RGBColor(246, 250, 255),
            navy=RGBColor(50, 57, 83),
            blue=RGBColor(83, 103, 202),
            cyan=RGBColor(54, 194, 205),
            green=RGBColor(67, 180, 145),
            orange=RGBColor(245, 158, 93),
            purple=RGBColor(111, 99, 214),
            red=RGBColor(226, 92, 125),
            line=RGBColor(226, 234, 246),
            text=RGBColor(61, 68, 93),
            muted=RGBColor(126, 136, 160),
            code_bg=RGBColor(250, 252, 255),
            soft_blue=RGBColor(232, 240, 255),
            soft_cyan=RGBColor(223, 250, 252),
            soft_green=RGBColor(229, 250, 243),
            soft_orange=RGBColor(255, 241, 230),
            soft_purple=RGBColor(239, 237, 255),
            cover_visual="ai",
            airy=True,
        )
    raise ValueError(f"Unsupported theme: {name}")


def parse_markdown(markdown: str, base_dir: Path) -> list[MarkdownBlock]:
    lines = markdown.splitlines()
    blocks: list[MarkdownBlock] = []
    paragraph: list[str] = []
    bullets: list[str] = []
    i = 0

    def flush_paragraph() -> None:
        nonlocal paragraph
        if paragraph:
            blocks.append(MarkdownBlock("paragraph", " ".join(line.strip() for line in paragraph)))
            paragraph = []

    def flush_bullets() -> None:
        nonlocal bullets
        if bullets:
            blocks.append(MarkdownBlock("bullets", bullets))
            bullets = []

    while i < len(lines):
        raw = lines[i]
        line = raw.rstrip()
        stripped = line.strip()

        if not stripped:
            flush_paragraph()
            flush_bullets()
            i += 1
            continue

        if stripped.startswith("```"):
            flush_paragraph()
            flush_bullets()
            language = stripped[3:].strip() or None
            code_lines: list[str] = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i].rstrip())
                i += 1
            content = "\n".join(code_lines).strip("\n")
            kind = "mermaid" if language == "mermaid" else "code"
            blocks.append(MarkdownBlock(kind, content, language=language))
            i += 1
            continue

        heading = re.match(r"^(#{1,6})\s+(.+)$", stripped)
        if heading:
            flush_paragraph()
            flush_bullets()
            blocks.append(MarkdownBlock("heading", heading.group(2).strip(), level=len(heading.group(1))))
            i += 1
            continue

        image = re.match(r"!\[([^\]]*)\]\(([^)]+)\)", stripped)
        if image:
            flush_paragraph()
            flush_bullets()
            target = image.group(2).strip()
            path = Path(target)
            if not path.is_absolute():
                path = base_dir / path
            blocks.append(MarkdownBlock("image", str(path), alt=image.group(1).strip()))
            i += 1
            continue

        if _is_table_start(lines, i):
            flush_paragraph()
            flush_bullets()
            table_lines: list[str] = [lines[i], lines[i + 1]]
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                table_lines.append(lines[i])
                i += 1
            blocks.append(MarkdownBlock("table", _parse_table(table_lines)))
            continue

        bullet = re.match(r"^\s*[-*]\s+(.+)$", line)
        numbered = re.match(r"^\s*\d+\.\s+(.+)$", line)
        if bullet or numbered:
            flush_paragraph()
            marker = bullet or numbered
            bullets.append(marker.group(1).strip())
            i += 1
            continue

        paragraph.append(stripped)
        i += 1

    flush_paragraph()
    flush_bullets()
    return blocks


def _is_table_start(lines: list[str], index: int) -> bool:
    if index + 1 >= len(lines):
        return False
    return lines[index].strip().startswith("|") and re.match(r"^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)+\|?\s*$", lines[index + 1]) is not None


def _parse_table(lines: list[str]) -> list[list[str]]:
    rows: list[list[str]] = []
    for index, line in enumerate(lines):
        if index == 1:
            continue
        cells = [cell.strip() for cell in line.strip().strip("|").split("|")]
        rows.append(cells)
    return rows


def plan_sections(blocks: list[MarkdownBlock]) -> list[Section]:
    sections: list[Section] = []
    current: Section | None = None
    intro: list[MarkdownBlock] = []

    for block in blocks:
        if block.kind == "heading" and block.level == 1:
            continue
        if block.kind == "heading" and block.level == 2:
            if current is not None:
                sections.append(current)
            elif intro:
                sections.append(Section("Overview", intro))
                intro = []
            current = Section(str(block.content), [])
            continue
        if block.kind == "heading" and block.level and block.level > 2:
            target = current.blocks if current is not None else intro
            target.append(MarkdownBlock("subheading", block.content, level=block.level))
            continue
        if current is not None:
            current.blocks.append(block)
        else:
            intro.append(block)

    if current is not None:
        sections.append(current)
    elif intro:
        sections.append(Section("Overview", intro))
    return sections


def plan_deck_slides(sections: list[Section]) -> list[DeckSlide]:
    sections = split_subsections(sections)
    sections = split_code_sections(sections)
    sections = split_long_bullet_sections(sections)
    sections = [transform_visual_blocks(section) for section in sections]
    buckets = [
        DeckSlide("Technical Overview", []),
        DeckSlide("Failure Procedure", []),
        DeckSlide("Reference Tables", []),
        DeckSlide("Implementation Visuals", []),
        DeckSlide("Implementation Details", []),
        DeckSlide("Summary", []),
    ]

    for section in sections:
        key = section.title.lower()
        if "summary" in key:
            buckets[5].sections.append(section)
        elif any(block.kind in {"architecture", "image", "mermaid"} for block in section.blocks):
            buckets[3].sections.append(section)
        elif any(token in key for token in ["implementation", "function", "code", "log", "layer"]):
            buckets[4].sections.append(section)
        elif any(token in key for token in ["type", "message", "timer", "parameter", "table"]):
            buckets[2].sections.append(section)
        elif any(token in key for token in ["procedure", "sequence", "state", "success", "failure condition", "behavior", "expiry"]):
            buckets[1].sections.append(section)
        else:
            buckets[0].sections.append(section)

    return [bucket for bucket in buckets if bucket.sections]


def split_subsections(sections: list[Section]) -> list[Section]:
    result: list[Section] = []
    for section in sections:
        has_subheadings = any(block.kind == "subheading" for block in section.blocks)
        if not has_subheadings:
            result.append(section)
            continue

        preface: list[MarkdownBlock] = []
        current_title: str | None = None
        current_blocks: list[MarkdownBlock] = []
        for block in section.blocks:
            if block.kind == "subheading":
                if current_title is not None:
                    result.append(Section(current_title, current_blocks))
                elif preface:
                    result.append(Section(section.title, preface))
                current_title = str(block.content)
                current_blocks = []
                continue
            if current_title is None:
                preface.append(block)
            else:
                current_blocks.append(block)
        if current_title is not None:
            result.append(Section(current_title, current_blocks))
        elif preface:
            result.append(Section(section.title, preface))
    return result


def split_code_sections(sections: list[Section]) -> list[Section]:
    result: list[Section] = []
    for section in sections:
        code_count = sum(1 for block in section.blocks if block.kind == "code")
        if code_count <= 1:
            result.append(section)
            continue

        current_title = section.title
        current_blocks: list[MarkdownBlock] = []
        part = 1
        for block in section.blocks:
            if block.kind == "paragraph" and block.content.strip().startswith("**") and current_blocks:
                result.append(Section(f"{current_title} {part}", current_blocks))
                part += 1
                current_blocks = [block]
                continue
            current_blocks.append(block)
            if block.kind == "code":
                result.append(Section(f"{current_title} {part}", current_blocks))
                part += 1
                current_blocks = []
        if current_blocks:
            result.append(Section(f"{current_title} {part}", current_blocks))
    return result


def split_long_bullet_sections(sections: list[Section], chunk_size: int = 5) -> list[Section]:
    result: list[Section] = []
    for section in sections:
        bullet_blocks = [block for block in section.blocks if block.kind == "bullets"]
        if len(bullet_blocks) > 2:
            total = len(bullet_blocks)
            prefix = [block for block in section.blocks if block.kind != "bullets"]
            for index, bullet_block in enumerate(bullet_blocks, start=1):
                blocks = prefix[:] if index == 1 else []
                blocks.append(bullet_block)
                result.append(Section(f"{section.title} {index}/{total}", blocks))
            continue
        if len(section.blocks) != 2 or section.blocks[0].kind != "paragraph" or section.blocks[1].kind != "bullets":
            result.append(section)
            continue
        bullets = section.blocks[1].content
        if len(bullets) <= chunk_size:
            result.append(section)
            continue
        chunks = [bullets[i : i + chunk_size] for i in range(0, len(bullets), chunk_size)]
        for index, chunk in enumerate(chunks, start=1):
            blocks = [section.blocks[0]] if index == 1 else []
            blocks.append(MarkdownBlock("bullets", chunk))
            result.append(Section(f"{section.title} {index}/{len(chunks)}", blocks))
    return result


def format_bullet_item(item: str) -> tuple[str | None, str]:
    text = re.sub(r"\*\*(.*?)\*\*", r"\1", item).strip()
    text = re.sub(r"`([^`]*)`", r"\1", text).strip()
    match = re.match(r"^(Step\s+\d+):\s*(.+)$", text, flags=re.IGNORECASE)
    if match:
        return match.group(1), match.group(2).strip()
    match = re.match(r"^([A-Za-z][A-Za-z ]{1,18}):\s*(.+)$", text)
    if match:
        return match.group(1).strip(), match.group(2).strip()
    return None, text


def transform_visual_blocks(section: Section) -> Section:
    blocks: list[MarkdownBlock] = []
    architecture_context = section.title.lower() == "layer architecture overview"
    for block in section.blocks:
        if block.kind == "subheading":
            architecture_context = str(block.content).lower() == "layer architecture overview"
            continue
        if architecture_context and block.kind == "code":
            layers = extract_architecture_layers(str(block.content))
            if layers:
                blocks.append(MarkdownBlock("architecture", layers))
                architecture_context = False
                continue
        blocks.append(block)
    return Section(section.title, blocks)


def extract_architecture_layers(code: str) -> list[dict[str, Any]]:
    layers: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None

    for raw_line in code.splitlines():
        line = _clean_architecture_line(raw_line)
        if not line:
            continue

        title_match = re.search(r"([A-Z]{2,4}\s+Layer\s+\([A-Z]+\))", line)
        if title_match:
            if current:
                layers.append(current)
            current = {"title": title_match.group(1), "function": None, "items": [], "transition": None}
            continue

        if current is None:
            continue

        function_match = re.search(r"\b([A-Za-z_][A-Za-z0-9_]*\(\))", line)
        if function_match and current.get("function") is None:
            current["function"] = function_match.group(1)
            continue

        bullet_match = re.search(r"-\s*(.+)$", line)
        if bullet_match:
            current["items"].append(bullet_match.group(1).strip())
            continue

        if any(token in line for token in ["SCGFailureInformation", "Random Access", "PRACH"]):
            current["transition"] = line.strip(" |")

    if current:
        layers.append(current)
    return layers


def _clean_architecture_line(line: str) -> str:
    replacements = {
        "â”‚": " ",
        "â”Œ": " ",
        "â”": " ",
        "â””": " ",
        "â”˜": " ",
        "â”€": " ",
        "â”¬": " ",
        "â–¼": " ",
        "│": " ",
        "┌": " ",
        "┐": " ",
        "└": " ",
        "┘": " ",
        "─": " ",
        "┬": " ",
        "▼": " ",
    }
    for old, new in replacements.items():
        line = line.replace(old, new)
    return re.sub(r"\s+", " ", line).strip()


def build_presentation(markdown_path: Path, output_path: Path, diagram_dir: Path | None = None, mode: str = "deck", theme_name: str = "technical") -> None:
    base_dir = markdown_path.parent
    markdown = markdown_path.read_text(encoding="utf-8")
    blocks = parse_markdown(markdown, base_dir)
    title = _first_title(blocks) or markdown_path.stem
    sections = plan_sections(blocks)

    prs = Presentation()
    if mode == "poster":
        prs.slide_width = Inches(16)
        prs.slide_height = Inches(28)
    else:
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
    theme = theme_for_name(theme_name)

    if mode == "poster":
        _build_poster(prs, title, sections, theme, diagram_dir)
    else:
        _build_deck(prs, title, sections, theme, diagram_dir)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(output_path)


def _build_poster(prs: Presentation, title: str, sections: list[Section], theme: Theme, diagram_dir: Path | None) -> None:
    slide = _new_slide(prs, theme)
    _draw_header(slide, title, theme)

    cols = [Inches(0.55), Inches(8.25)]
    col_width = Inches(7.2)
    y = [Inches(2.15), Inches(2.15)]
    bottom = prs.slide_height - Inches(0.65)

    for section_index, section in enumerate(sections):
        card_height = _estimate_section_height(section)
        col = 0 if y[0] <= y[1] else 1
        if y[col] + card_height > bottom:
            other = 1 - col
            if y[other] + card_height <= bottom:
                col = other
            else:
                slide = _new_slide(prs, theme)
                _draw_header(slide, f"{title} (continued)", theme)
                y = [Inches(2.15), Inches(2.15)]
                col = 0
        _draw_section(slide, section, cols[col], y[col], col_width, card_height, section_index, theme, diagram_dir)
        y[col] += card_height + Inches(0.22)

    _draw_footer(slide, theme)


def _build_deck(prs: Presentation, title: str, sections: list[Section], theme: Theme, diagram_dir: Path | None) -> None:
    _draw_title_slide(prs, title, sections, theme)
    slide_number = 2
    for deck_index, deck_slide in enumerate(plan_deck_slides(sections), start=1):
        pages = _paginate_deck_slide(deck_slide)
        for page_index, page_sections in enumerate(pages, start=1):
            slide = _new_slide(prs, theme)
            page_title = deck_slide.title if len(pages) == 1 else f"{deck_slide.title} {page_index}/{len(pages)}"
            _draw_wide_header(slide, page_title, title, theme)
            _draw_deck_sections(slide, page_sections, deck_index + page_index, theme, diagram_dir)
            _draw_deck_footer(slide, slide_number, theme)
            slide_number += 1


def _paginate_deck_slide(deck_slide: DeckSlide) -> list[list[Section]]:
    pages: list[list[Section]] = []
    current: list[Section] = []
    current_weight = 0

    for section in deck_slide.sections:
        weight = _section_weight(section)
        if current and (weight >= 2 or current_weight + weight > 4):
            pages.append(current)
            current = []
            current_weight = 0
        current.append(section)
        current_weight += weight
    if current:
        pages.append(current)
    return pages


def _section_weight(section: Section) -> int:
    if any(block.kind == "architecture" for block in section.blocks):
        return 2
    if any(block.kind in {"code", "image", "mermaid"} for block in section.blocks):
        return 2
    if any(block.kind == "table" and len(block.content) > 4 for block in section.blocks):
        return 2
    if any(block.kind == "bullets" and len(block.content) > 5 for block in section.blocks):
        return 2
    if any(block.kind == "bullets" for block in section.blocks) and re.search(r"\s\d+/\d+$", section.title):
        return 1
    return 1


def _first_title(blocks: list[MarkdownBlock]) -> str | None:
    for block in blocks:
        if block.kind == "heading" and block.level == 1:
            return str(block.content)
    return None


def _new_slide(prs: Presentation, theme: Theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.background.fill
    bg.solid()
    bg.fore_color.rgb = theme.bg
    if theme.name == "ai-pastel":
        _draw_ai_background(slide, prs.slide_width, prs.slide_height, theme)
    else:
        rail = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(0.1), prs.slide_height)
        rail.fill.solid()
        rail.fill.fore_color.rgb = theme.purple
        rail.line.fill.background()
    return slide


def _draw_ai_background(slide, width: int, height: int, theme: Theme) -> None:
    glow = slide.shapes.add_shape(MSO_SHAPE.OVAL, width - Inches(5.2), Inches(0.6), Inches(4.8), Inches(4.8))
    glow.fill.solid()
    glow.fill.fore_color.rgb = RGBColor(238, 244, 255)
    glow.line.fill.background()

    glow2 = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.8), height - Inches(3.4), Inches(3.1), Inches(3.1))
    glow2.fill.solid()
    glow2.fill.fore_color.rgb = RGBColor(229, 249, 252)
    glow2.line.fill.background()

    for row in range(0, 7):
        for col in range(0, 14):
            if (row + col) % 3 == 0:
                dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.55 + col * 0.9), Inches(0.95 + row * 0.55), Inches(0.025), Inches(0.025))
                dot.fill.solid()
                dot.fill.fore_color.rgb = RGBColor(210, 222, 242)
                dot.line.fill.background()

    for idx in range(7):
        x = width - Inches(4.5) + Inches(idx * 0.45)
        y = Inches(1.35 + (idx % 3) * 0.42)
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Inches(0.38), Inches(0.018))
        line.fill.solid()
        line.fill.fore_color.rgb = RGBColor(212, 224, 244)
        line.line.fill.background()


def _draw_header(slide, title: str, theme: Theme) -> None:
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(16), Inches(1.72))
    band.fill.solid()
    band.fill.fore_color.rgb = theme.navy
    band.line.fill.background()

    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(1.72), Inches(16), Inches(0.08))
    accent.fill.solid()
    accent.fill.fore_color.rgb = theme.cyan
    accent.line.fill.background()

    box = slide.shapes.add_textbox(Inches(0.55), Inches(0.28), Inches(12.6), Inches(0.85))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(25)
    p.font.bold = True
    p.font.color.rgb = theme.white

    subtitle = slide.shapes.add_textbox(Inches(0.58), Inches(1.08), Inches(7.4), Inches(0.3))
    p = subtitle.text_frame.paragraphs[0]
    p.text = "Markdown generated technical overview"
    p.font.size = Pt(9)
    p.font.color.rgb = RGBColor(191, 219, 254)


def _draw_footer(slide, theme: Theme) -> None:
    box = slide.shapes.add_textbox(Inches(12.1), Inches(27.52), Inches(3.4), Inches(0.25))
    p = box.text_frame.paragraphs[0]
    p.text = "Generated by md_to_ppt.py"
    p.font.size = Pt(7)
    p.font.color.rgb = theme.muted
    p.alignment = PP_ALIGN.RIGHT


def _draw_title_slide(prs: Presentation, title: str, sections: list[Section], theme: Theme) -> None:
    slide = _new_slide(prs, theme)
    if theme.name == "ai-pastel":
        _draw_ai_title_slide(slide, prs, title, sections, theme)
        return
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    band.fill.solid()
    band.fill.fore_color.rgb = theme.navy
    band.line.fill.background()

    for idx, color in enumerate([theme.cyan, theme.green, theme.orange, theme.purple]):
        accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.72 + idx * 2.45), Inches(5.95), Inches(2.05), Inches(0.08))
        accent.fill.solid()
        accent.fill.fore_color.rgb = color
        accent.line.fill.background()

    box = slide.shapes.add_textbox(Inches(0.72), Inches(1.25), Inches(11.6), Inches(1.3))
    p = box.text_frame.paragraphs[0]
    p.text = title
    p.font.size = Pt(34)
    p.font.bold = True
    p.font.color.rgb = theme.white

    summary = slide.shapes.add_textbox(Inches(0.78), Inches(2.85), Inches(8.8), Inches(0.6))
    p = summary.text_frame.paragraphs[0]
    p.text = f"{len(sections)} structured sections converted from Markdown"
    p.font.size = Pt(14)
    p.font.color.rgb = RGBColor(191, 219, 254)

    chips = ["Overview", "Procedure", "Reference", "Implementation", "Summary"]
    for idx, chip in enumerate(chips):
        x = Inches(0.78 + idx * 2.15)
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(4.45), Inches(1.75), Inches(0.42))
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(35, 63, 108)
        shape.line.color.rgb = RGBColor(70, 105, 160)
        p = shape.text_frame.paragraphs[0]
        p.text = chip
        p.font.size = Pt(9)
        p.font.bold = True
        p.font.color.rgb = theme.white
        p.alignment = PP_ALIGN.CENTER


def _draw_ai_title_slide(slide, prs: Presentation, title: str, sections: list[Section], theme: Theme) -> None:
    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.35), Inches(0.22), Inches(1.9), Inches(0.34))
    badge.fill.solid()
    badge.fill.fore_color.rgb = theme.soft_purple
    badge.line.color.rgb = RGBColor(214, 210, 250)
    p = badge.text_frame.paragraphs[0]
    p.text = "Premium AI Deck"
    p.font.size = Pt(8)
    p.font.bold = True
    p.font.color.rgb = theme.purple
    p.alignment = PP_ALIGN.CENTER

    top = slide.shapes.add_textbox(Inches(10.35), Inches(0.28), Inches(2.5), Inches(0.18))
    p = top.text_frame.paragraphs[0]
    p.text = "PRESENTATION DESIGN TEMPLATE"
    p.font.size = Pt(6.5)
    p.font.bold = True
    p.font.color.rgb = theme.muted
    p.alignment = PP_ALIGN.RIGHT

    main, _, tail = title.partition(" with ")
    box = slide.shapes.add_textbox(Inches(0.85), Inches(1.9), Inches(7.2), Inches(1.55))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = main.replace(" with Cause", "")
    p.font.size = Pt(31)
    p.font.bold = True
    p.font.color.rgb = theme.navy
    p2 = tf.add_paragraph()
    p2.text = tail or "Generated Technical Intelligence"
    p2.font.size = Pt(26)
    p2.font.color.rgb = theme.text

    summary = slide.shapes.add_textbox(Inches(0.92), Inches(3.65), Inches(5.4), Inches(0.5))
    p = summary.text_frame.paragraphs[0]
    p.text = f"{len(sections)} structured sections • Mermaid visuals • technical procedure flow"
    p.font.size = Pt(10)
    p.font.color.rgb = theme.muted

    _draw_ai_hand_visual(slide, Inches(7.45), Inches(1.4), Inches(4.8), Inches(3.6), theme)

    logo = slide.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(6.24), Inches(6.28), Inches(0.22), Inches(0.22))
    logo.fill.solid()
    logo.fill.fore_color.rgb = theme.cyan
    logo.line.fill.background()
    p = slide.shapes.add_textbox(Inches(6.48), Inches(6.25), Inches(1.3), Inches(0.22)).text_frame.paragraphs[0]
    p.text = "ClinePPT"
    p.font.size = Pt(7.5)
    p.font.bold = True
    p.font.color.rgb = theme.muted


def _draw_ai_hand_visual(slide, x: int, y: int, width: int, height: int, theme: Theme) -> None:
    orbit = slide.shapes.add_shape(MSO_SHAPE.ARC, x + Inches(0.4), y + Inches(0.2), width - Inches(0.5), height - Inches(0.6))
    orbit.line.color.rgb = RGBColor(216, 226, 244)
    orbit.line.width = Pt(1.2)

    palm = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x + Inches(1.8), y + Inches(2.05), Inches(1.95), Inches(0.6))
    palm.fill.solid()
    palm.fill.fore_color.rgb = RGBColor(235, 241, 249)
    palm.line.color.rgb = RGBColor(190, 204, 224)

    for idx in range(5):
        finger = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x + Inches(1.25 + idx * 0.48), y + Inches(1.15 + (idx % 2) * 0.22), Inches(0.34), Inches(1.12))
        finger.fill.solid()
        finger.fill.fore_color.rgb = RGBColor(244, 248, 252)
        finger.line.color.rgb = RGBColor(191, 205, 226)
        joint = slide.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(1.31 + idx * 0.48), y + Inches(1.82 + (idx % 2) * 0.22), Inches(0.19), Inches(0.19))
        joint.fill.solid()
        joint.fill.fore_color.rgb = theme.soft_cyan
        joint.line.color.rgb = theme.cyan

    wrist = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x + Inches(3.2), y + Inches(2.18), Inches(2.05), Inches(0.42))
    wrist.fill.solid()
    wrist.fill.fore_color.rgb = RGBColor(228, 236, 247)
    wrist.line.color.rgb = RGBColor(188, 203, 225)

    for row in range(4):
        for col in range(6):
            cx = x + Inches(1.2 + col * 0.42)
            cy = y + Inches(0.15 + row * 0.28)
            node = slide.shapes.add_shape(MSO_SHAPE.OVAL, cx, cy, Inches(0.045), Inches(0.045))
            node.fill.solid()
            node.fill.fore_color.rgb = RGBColor(255, 255, 255)
            node.line.color.rgb = RGBColor(190, 204, 224)


def _draw_wide_header(slide, slide_title: str, deck_title: str, theme: Theme) -> None:
    if theme.name == "ai-pastel":
        _draw_ai_header(slide, slide_title, deck_title, theme)
        return
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.82))
    band.fill.solid()
    band.fill.fore_color.rgb = theme.white
    band.line.fill.background()

    p = slide.shapes.add_textbox(Inches(0.42), Inches(0.17), Inches(6.4), Inches(0.36)).text_frame.paragraphs[0]
    p.text = slide_title
    p.font.size = Pt(17)
    p.font.bold = True
    p.font.color.rgb = theme.navy

    p = slide.shapes.add_textbox(Inches(7.1), Inches(0.26), Inches(5.75), Inches(0.25)).text_frame.paragraphs[0]
    p.text = deck_title
    p.font.size = Pt(7.5)
    p.font.color.rgb = theme.muted
    p.alignment = PP_ALIGN.RIGHT

    colors = [theme.blue, theme.cyan, theme.green, theme.orange, theme.purple]
    for idx, color in enumerate(colors):
        accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.42 + idx * 0.55), Inches(0.78), Inches(0.42), Inches(0.05))
        accent.fill.solid()
        accent.fill.fore_color.rgb = color
        accent.line.fill.background()


def _draw_ai_header(slide, slide_title: str, deck_title: str, theme: Theme) -> None:
    p = slide.shapes.add_textbox(Inches(0.42), Inches(0.22), Inches(6.4), Inches(0.36)).text_frame.paragraphs[0]
    p.text = slide_title
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = theme.navy

    p = slide.shapes.add_textbox(Inches(9.3), Inches(0.26), Inches(3.55), Inches(0.22)).text_frame.paragraphs[0]
    p.text = "PRESENTATION DESIGN TEMPLATE"
    p.font.size = Pt(5.8)
    p.font.bold = True
    p.font.color.rgb = theme.muted
    p.alignment = PP_ALIGN.RIGHT

    underline = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.42), Inches(0.72), Inches(1.25), Inches(0.045))
    underline.fill.solid()
    underline.fill.fore_color.rgb = theme.cyan
    underline.line.fill.background()


def _draw_deck_footer(slide, number: int, theme: Theme) -> None:
    p = slide.shapes.add_textbox(Inches(11.2), Inches(7.1), Inches(1.7), Inches(0.2)).text_frame.paragraphs[0]
    p.text = f"{number}"
    p.font.size = Pt(7)
    p.font.color.rgb = theme.muted
    p.alignment = PP_ALIGN.RIGHT


def _draw_deck_sections(slide, sections: list[Section], slide_index: int, theme: Theme, diagram_dir: Path | None) -> None:
    if theme.name == "ai-pastel" and _all_step_sections(sections):
        positions = _ai_step_grid_positions(len(sections))
        for idx, (section, pos) in enumerate(zip(sections, positions)):
            x, y, w, h = pos
            _draw_section(slide, section, x, y, w, h, idx + slide_index, theme, diagram_dir)
        return
    if len(sections) <= 2:
        cols = 1
    else:
        cols = 2
    positions = _deck_grid_positions(len(sections), cols)
    for idx, (section, pos) in enumerate(zip(sections, positions)):
        x, y, w, h = pos
        _draw_section(slide, section, x, y, w, h, idx + slide_index, theme, diagram_dir)


def _all_step_sections(sections: list[Section]) -> bool:
    return bool(sections) and all(re.search(r"\s\d+/\d+$", section.title) for section in sections)


def _ai_step_grid_positions(count: int) -> list[tuple[int, int, int, int]]:
    left = Inches(0.74)
    top = Inches(1.18)
    gap_x = Inches(0.34)
    gap_y = Inches(0.26)
    col_w = Inches(5.82)
    row_h = Inches(1.64 if count > 4 else 1.9)
    positions = []
    for i in range(count):
        row = i // 2
        col = i % 2
        positions.append((left + col * (col_w + gap_x), top + row * (row_h + gap_y), col_w, row_h))
    return positions


def _deck_grid_positions(count: int, cols: int) -> list[tuple[int, int, int, int]]:
    left = Inches(0.42)
    top = Inches(1.05)
    gap = Inches(0.22)
    full_w = Inches(12.48)
    full_h = Inches(5.85)
    if cols == 1:
        row_h = int((full_h - gap * (count - 1)) / max(count, 1))
        return [(left, top + i * (row_h + gap), full_w, row_h) for i in range(count)]

    col_w = int((full_w - gap) / 2)
    rows = (count + 1) // 2
    row_h = int((full_h - gap * (rows - 1)) / max(rows, 1))
    positions = []
    for i in range(count):
        row = i // 2
        col = i % 2
        positions.append((left + col * (col_w + gap), top + row * (row_h + gap), col_w, row_h))
    return positions


def _estimate_section_height(section: Section) -> int:
    height = Inches(0.72)
    for block in section.blocks:
        if block.kind == "paragraph":
            height += Inches(0.38 + max(0, len(block.content) // 95) * 0.18)
        elif block.kind == "bullets":
            height += Inches(0.24 + min(len(block.content), 8) * 0.2)
        elif block.kind == "table":
            height += Inches(0.34 + min(len(block.content), 8) * 0.25)
        elif block.kind in {"code", "mermaid"}:
            height += Inches(0.55 + min(len(str(block.content).splitlines()), 10) * 0.16)
        elif block.kind == "image":
            height += Inches(1.7)
        elif block.kind == "subheading":
            height += Inches(0.28)
    return min(height + Inches(0.2), Inches(6.4))


def _draw_section(slide, section: Section, x: int, y: int, width: int, height: int, index: int, theme: Theme, diagram_dir: Path | None) -> None:
    accent_colors = [theme.blue, theme.cyan, theme.green, theme.orange, theme.purple, theme.red]
    accent = theme.blue if theme.name == "ai-pastel" else accent_colors[index % len(accent_colors)]
    is_step = theme.name == "ai-pastel" and re.search(r"\s\d+/\d+$", section.title)

    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, width, height)
    card.fill.solid()
    card.fill.fore_color.rgb = theme.white
    card.line.color.rgb = theme.line
    card.line.width = Pt(0.6)
    card.shadow.inherit = False

    if theme.name == "ai-pastel":
        if is_step:
            step_no = _section_step_number(section.title)
            badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(0.2), y + Inches(0.17), Inches(0.44), Inches(0.44))
            badge.fill.solid()
            badge.fill.fore_color.rgb = theme.soft_blue
            badge.line.color.rgb = RGBColor(198, 211, 245)
            badge_text = slide.shapes.add_textbox(x + Inches(0.2), y + Inches(0.26), Inches(0.44), Inches(0.16))
            p = badge_text.text_frame.paragraphs[0]
            p.text = step_no
            p.font.size = Pt(8.2)
            p.font.bold = True
            p.font.color.rgb = theme.blue
            p.alignment = PP_ALIGN.CENTER
        else:
            pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x + Inches(0.24), y + Inches(0.16), Inches(0.36), Inches(0.09))
            pill.fill.solid()
            pill.fill.fore_color.rgb = accent
            pill.line.fill.background()
    else:
        stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, Inches(0.09), height)
        stripe.fill.solid()
        stripe.fill.fore_color.rgb = accent
        stripe.line.fill.background()

    title_x = x + (Inches(0.68) if is_step else Inches(0.28))
    title_box = slide.shapes.add_textbox(title_x, y + Inches(0.16), width - (title_x - x) - Inches(0.3), Inches(0.32))
    p = title_box.text_frame.paragraphs[0]
    p.text = _clean_section_title(section.title) if is_step else section.title
    p.font.size = Pt(10.2 if is_step else 13.5 if theme.name == "ai-pastel" else 14 if width > Inches(8) else 12.5)
    p.font.bold = True
    p.font.color.rgb = theme.navy

    cursor = y + (Inches(0.58) if is_step else Inches(0.58))
    max_y = y + height - Inches(0.14)
    for block in section.blocks:
        if is_step and block.kind == "paragraph":
            continue
        if cursor >= max_y:
            _draw_text(slide, "Continued on next generated slide", x + Inches(0.28), max_y - Inches(0.2), width - Inches(0.55), Inches(0.18), theme.muted, 6.5)
            break
        cursor = _draw_block(slide, block, x + Inches(0.28), cursor, width - Inches(0.55), max_y - cursor, theme, accent, diagram_dir)
        cursor += Inches(0.08)


def _section_step_number(title: str) -> str:
    match = re.search(r"\s(\d+)/\d+$", title)
    if not match:
        return "01"
    return f"{int(match.group(1)):02d}"


def _clean_section_title(title: str) -> str:
    return re.sub(r"\s+\d+/\d+$", "", title).replace("UE Behavior on ", "")


def _draw_block(slide, block: MarkdownBlock, x: int, y: int, width: int, available: int, theme: Theme, accent: RGBColor, diagram_dir: Path | None) -> int:
    if block.kind == "paragraph":
        return _draw_text(slide, str(block.content), x, y, width, min(available, Inches(0.9)), theme.text, 8.5)
    if block.kind == "subheading":
        return _draw_text(slide, str(block.content), x, y, width, Inches(0.24), accent, 8.5, bold=True)
    if block.kind == "bullets":
        if theme.name == "ai-pastel":
            return _draw_clean_bullets(slide, block.content[:6], x, y, width, min(available, Inches(1.35)), theme)
        text = "\n".join(_format_legacy_bullet(item) for item in block.content[:8])
        return _draw_text(slide, text, x, y, width, min(available, Inches(1.8)), theme.text, 8)
    if block.kind == "table":
        return _draw_table(slide, block.content, x, y, width, min(available, Inches(3.2)), theme, accent)
    if block.kind == "architecture":
        return _draw_architecture(slide, block.content, x, y, width, min(available, Inches(5.0)), theme)
    if block.kind == "code":
        return _draw_code(slide, str(block.content), x, y, width, min(available, Inches(3.6)), theme)
    if block.kind == "mermaid":
        image = _render_mermaid(str(block.content), diagram_dir)
        if image:
            return _draw_image(slide, image, x, y, width, min(available, Inches(2.2)))
        return _draw_code(slide, str(block.content), x, y, width, min(available, Inches(2.0)), theme)
    if block.kind == "image":
        image = _prepare_image(Path(str(block.content)), diagram_dir)
        if image:
            return _draw_image(slide, image, x, y, width, min(available, Inches(1.9)))
        return _draw_text(slide, f"Image not found: {Path(str(block.content)).name}", x, y, width, Inches(0.3), theme.muted, 8)
    return y


def _format_legacy_bullet(item: str) -> str:
    label, value = format_bullet_item(item)
    return f"- {label}: {value}" if label else f"- {value}"


def _draw_clean_bullets(slide, items: list[str], x: int, y: int, width: int, height: int, theme: Theme) -> int:
    if not items:
        return y
    line_h = min(Inches(0.29), max(Inches(0.19), int(height / max(len(items), 1))))
    cursor = y
    for raw in items:
        label, value = format_bullet_item(raw)
        if label and label.lower().startswith("step"):
            label = "Step"
        label_w = Inches(0.72) if label else Inches(0.12)
        if label:
            chip = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, cursor + Inches(0.02), label_w, Inches(0.2))
            chip.fill.solid()
            chip.fill.fore_color.rgb = theme.soft_blue
            chip.line.fill.background()
            p = chip.text_frame.paragraphs[0]
            p.text = label
            p.font.size = Pt(5.8)
            p.font.bold = True
            p.font.color.rgb = theme.blue
            p.alignment = PP_ALIGN.CENTER
        else:
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, x + Inches(0.04), cursor + Inches(0.08), Inches(0.045), Inches(0.045))
            dot.fill.solid()
            dot.fill.fore_color.rgb = theme.cyan
            dot.line.fill.background()
        p = slide.shapes.add_textbox(x + label_w + Inches(0.08), cursor, width - label_w - Inches(0.08), line_h).text_frame.paragraphs[0]
        p.text = value
        p.font.size = Pt(7.1)
        p.font.color.rgb = theme.text
        cursor += line_h
    return y + height


def _draw_text(slide, text: str, x: int, y: int, width: int, height: int, color: RGBColor, size: float, bold: bool = False) -> int:
    box = slide.shapes.add_textbox(x, y, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.clear()
    for idx, line in enumerate(text.splitlines() or [""]):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = line
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = color
        p.space_after = Pt(1)
    return y + height


def _draw_code(slide, code: str, x: int, y: int, width: int, height: int, theme: Theme) -> int:
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = theme.code_bg
    shape.line.color.rgb = theme.line if theme.name == "ai-pastel" else RGBColor(51, 65, 85)
    max_lines = max(6, int((height / EMU_PER_INCH) / 0.16))
    text = "\n".join(code.splitlines()[:max_lines])
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    tf.margin_left = Inches(0.11)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.08)
    p = tf.paragraphs[0]
    p.text = text
    p.font.name = "Consolas"
    p.font.size = Pt(6.5)
    p.font.color.rgb = theme.text if theme.name == "ai-pastel" else RGBColor(226, 232, 240)
    p.alignment = PP_ALIGN.LEFT
    return y + height


def _draw_architecture(slide, layers: list[dict[str, Any]], x: int, y: int, width: int, height: int, theme: Theme) -> int:
    if not layers:
        return y
    colors = [
        (theme.soft_blue, theme.blue),
        (theme.soft_cyan, theme.cyan),
        (theme.soft_green, theme.green),
        (theme.soft_orange, theme.orange),
    ]
    gap = Inches(0.16)
    arrow_h = Inches(0.24)
    layer_count = min(len(layers), 4)
    card_h = int((height - gap * (layer_count - 1) - arrow_h * (layer_count - 1)) / layer_count)
    cursor = y
    for index, layer in enumerate(layers[:4]):
        fill, accent = colors[index % len(colors)]
        layer_card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, cursor, width, card_h)
        layer_card.fill.solid()
        layer_card.fill.fore_color.rgb = fill
        layer_card.line.color.rgb = accent
        layer_card.line.width = Pt(1)

        title = slide.shapes.add_textbox(x + Inches(0.18), cursor + Inches(0.08), width * 0.34, Inches(0.28))
        p = title.text_frame.paragraphs[0]
        p.text = str(layer["title"])
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = theme.navy

        if layer.get("function"):
            chip = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x + width - Inches(2.45), cursor + Inches(0.08), Inches(2.2), Inches(0.28))
            chip.fill.solid()
            chip.fill.fore_color.rgb = theme.white
            chip.line.color.rgb = accent
            p = chip.text_frame.paragraphs[0]
            p.text = str(layer["function"])
            p.font.name = "Consolas"
            p.font.size = Pt(6.5)
            p.font.bold = True
            p.font.color.rgb = accent
            p.alignment = PP_ALIGN.CENTER

        body = "\n".join(f"- {item}" for item in layer.get("items", [])[:3])
        body_box = slide.shapes.add_textbox(x + Inches(0.22), cursor + Inches(0.45), width - Inches(0.45), max(Inches(0.28), card_h - Inches(0.5)))
        tf = body_box.text_frame
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        tf.margin_left = 0
        tf.margin_right = 0
        p = tf.paragraphs[0]
        p.text = body
        p.font.size = Pt(7.5)
        p.font.color.rgb = theme.text

        cursor += card_h
        if index < layer_count - 1:
            transition = str(layer.get("transition") or "")
            arrow = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, x + int(width * 0.47), cursor + Inches(0.02), Inches(0.38), arrow_h)
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = accent
            arrow.line.fill.background()
            if transition:
                label = slide.shapes.add_textbox(x + int(width * 0.52), cursor + Inches(0.03), int(width * 0.42), Inches(0.18))
                p = label.text_frame.paragraphs[0]
                p.text = transition
                p.font.size = Pt(6.5)
                p.font.bold = True
                p.font.color.rgb = theme.muted
            cursor += arrow_h + gap
    return y + height


def _draw_table(slide, rows: list[list[str]], x: int, y: int, width: int, height: int, theme: Theme, accent: RGBColor) -> int:
    rows = rows[:8]
    if not rows:
        return y
    cols = max(len(row) for row in rows)
    table_shape = slide.shapes.add_table(len(rows), cols, x, y, width, height)
    table = table_shape.table
    for col in range(cols):
        table.columns[col].width = int(width / cols)
    for row_index, row in enumerate(rows):
        for col_index in range(cols):
            cell = table.cell(row_index, col_index)
            cell.text = row[col_index] if col_index < len(row) else ""
            cell.margin_left = Inches(0.03)
            cell.margin_right = Inches(0.03)
            cell.margin_top = Inches(0.02)
            cell.margin_bottom = Inches(0.02)
            fill = cell.fill
            fill.solid()
            fill.fore_color.rgb = accent if row_index == 0 else RGBColor(248, 250, 252)
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(5.8 if cols > 3 else 7)
            p.font.bold = row_index == 0
            p.font.color.rgb = theme.white if row_index == 0 else theme.text
    return y + height


def _draw_image(slide, image_path: Path, x: int, y: int, width: int, height: int) -> int:
    slide.shapes.add_picture(str(image_path), x, y, width=width, height=height)
    return y + height


def _render_mermaid(source: str, diagram_dir: Path | None) -> Path | None:
    command = _mermaid_command()
    if not command:
        return None
    out_dir = diagram_dir or Path(tempfile.mkdtemp(prefix="md_to_ppt_mermaid_"))
    out_dir.mkdir(parents=True, exist_ok=True)
    source_path = out_dir / "diagram.mmd"
    png_path = out_dir / "diagram.png"
    source_path.write_text(source, encoding="utf-8")
    try:
        subprocess.run([*command, "-i", str(source_path), "-o", str(png_path), "-b", "transparent"], check=True, capture_output=True, text=True)
    except (OSError, subprocess.CalledProcessError):
        return None
    return png_path if png_path.exists() else None


def _mermaid_command() -> list[str] | None:
    mmdc = shutil.which("mmdc")
    if mmdc:
        return [mmdc]
    npx = shutil.which("npx")
    if npx:
        return [npx, "-y", "@mermaid-js/mermaid-cli"]
    return None


def _prepare_image(path: Path, diagram_dir: Path | None) -> Path | None:
    if not path.exists():
        mmd_path = path.with_suffix(".mmd")
        if mmd_path.exists():
            return _render_mermaid_file(mmd_path, diagram_dir or path.parent, path.with_suffix(".png").name)
        return None
    if path.suffix.lower() != ".svg":
        return path
    png_peer = path.with_suffix(".png")
    if png_peer.exists():
        return png_peer
    mmd_peer = path.with_suffix(".mmd")
    if mmd_peer.exists():
        rendered = _render_mermaid_file(mmd_peer, diagram_dir or path.parent, png_peer.name)
        if rendered:
            return rendered
    try:
        import cairosvg
    except (ImportError, OSError):
        return None
    out_dir = diagram_dir or path.parent
    out_dir.mkdir(parents=True, exist_ok=True)
    png_path = out_dir / f"{path.stem}.png"
    try:
        cairosvg.svg2png(url=str(path), write_to=str(png_path), output_width=1400)
    except OSError:
        return None
    return png_path


def _render_mermaid_file(source_path: Path, out_dir: Path, output_name: str) -> Path | None:
    command = _mermaid_command()
    if not command:
        return None
    out_dir.mkdir(parents=True, exist_ok=True)
    png_path = out_dir / output_name
    try:
        subprocess.run([*command, "-i", str(source_path), "-o", str(png_path), "-b", "transparent"], check=True, capture_output=True, text=True)
    except (OSError, subprocess.CalledProcessError):
        return None
    return png_path if png_path.exists() else None


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert Markdown into a polished technical PowerPoint deck.")
    parser.add_argument("input", type=Path, help="Input Markdown file")
    parser.add_argument("-o", "--output", type=Path, default=None, help="Output PPTX path")
    parser.add_argument("--diagram-dir", type=Path, default=Path("generated_diagrams"), help="Directory for rendered diagrams")
    parser.add_argument("--mode", choices=["deck", "poster"], default="deck", help="Use deck for multiple slides or poster for one long slide")
    parser.add_argument("--theme", choices=["technical", "ai-pastel"], default="technical", help="Visual theme")
    args = parser.parse_args()

    output = args.output or args.input.with_suffix(".pptx")
    build_presentation(args.input, output, args.diagram_dir, args.mode, args.theme)
    print(f"Created {output}")


if __name__ == "__main__":
    main()
