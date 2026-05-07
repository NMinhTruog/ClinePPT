from pathlib import Path

import builtins

from md_to_ppt import (
    MarkdownBlock,
    _prepare_image,
    build_presentation,
    extract_architecture_layers,
    format_bullet_item,
    parse_markdown,
    plan_deck_slides,
    plan_sections,
    split_subsections,
    theme_for_name,
    transform_visual_blocks,
)


def test_parse_markdown_detects_core_blocks(tmp_path):
    md = """# Main Title

## Overview
Short paragraph.

- first
- second

| A | B |
|---|---|
| one | two |

```mermaid
flowchart TD
  A --> B
```

![diagram](diagrams/diagram_0.svg)

```c
int main(void) { return 0; }
```
"""

    blocks = parse_markdown(md, tmp_path)

    assert blocks[0] == MarkdownBlock("heading", "Main Title", level=1)
    assert MarkdownBlock("heading", "Overview", level=2) in blocks
    assert MarkdownBlock("paragraph", "Short paragraph.") in blocks
    assert MarkdownBlock("bullets", ["first", "second"]) in blocks
    assert MarkdownBlock("table", [["A", "B"], ["one", "two"]]) in blocks
    assert MarkdownBlock("mermaid", "flowchart TD\n  A --> B", language="mermaid") in blocks
    assert MarkdownBlock("image", str(tmp_path / "diagrams" / "diagram_0.svg"), alt="diagram") in blocks
    assert MarkdownBlock("code", "int main(void) { return 0; }", language="c") in blocks


def test_plan_sections_groups_heading_content():
    blocks = parse_markdown(
        """# Title

## Definition
Body.

## Summary
- done
""",
        Path("."),
    )

    sections = plan_sections(blocks)

    assert sections[0].title == "Definition"
    assert [block.kind for block in sections[0].blocks] == ["paragraph"]
    assert sections[1].title == "Summary"
    assert [block.kind for block in sections[1].blocks] == ["bullets"]


def test_plan_deck_slides_groups_related_sections():
    sections = [
        MarkdownBlock("heading", "Definition", level=2),
        MarkdownBlock("paragraph", "Body."),
        MarkdownBlock("heading", "UE Internal Procedure", level=2),
        MarkdownBlock("bullets", ["a", "b"]),
        MarkdownBlock("heading", "SCG Failure Types", level=2),
        MarkdownBlock("table", [["A"], ["B"]]),
        MarkdownBlock("heading", "Code Implementation", level=2),
        MarkdownBlock("code", "int x;", language="c"),
        MarkdownBlock("heading", "Summary", level=2),
        MarkdownBlock("bullets", ["done"]),
    ]

    slides = plan_deck_slides(plan_sections(sections))

    assert [slide.title for slide in slides] == [
        "Technical Overview",
        "Failure Procedure",
        "Reference Tables",
        "Implementation Details",
        "Summary",
    ]


def test_prepare_image_returns_none_when_svg_converter_is_unavailable(tmp_path, monkeypatch):
    svg = tmp_path / "diagram.svg"
    svg.write_text("<svg></svg>", encoding="utf-8")
    real_import = builtins.__import__

    def fake_import(name, *args, **kwargs):
        if name == "cairosvg":
            raise OSError("missing cairo")
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", fake_import)

    assert _prepare_image(svg, tmp_path) is None


def test_transform_visual_blocks_converts_layer_architecture_code():
    section = SectionLike(
        "Code Implementation",
        [
            MarkdownBlock("subheading", "Layer Architecture Overview", level=3),
            MarkdownBlock(
                "code",
                """
RRC Layer (MCG)
- Receives SCGFailureInformation from RRC SCG
- Forwards to network via MCG SRB1
SCGFailureInformation
RRC Layer (SCG)
RrcNr_ProcessScgRlf()
- Receives failure indication from MAC/RLC
Random Access Problem Indication
MAC Layer (SCG)
MacRa_ProcessRaFailure()
- Detects RA failure
PRACH Transmission
PHY Layer (SCG)
- Transmits PRACH preambles
""".strip(),
            ),
        ],
    )

    transformed = transform_visual_blocks(section)

    assert transformed.blocks[0].kind == "architecture"
    assert [layer["title"] for layer in transformed.blocks[0].content] == [
        "RRC Layer (MCG)",
        "RRC Layer (SCG)",
        "MAC Layer (SCG)",
        "PHY Layer (SCG)",
    ]


def test_split_subsections_promotes_h3_groups_to_renderable_sections():
    section = SectionLike(
        "Code Implementation",
        [
            MarkdownBlock("subheading", "Layer Architecture Overview", level=3),
            MarkdownBlock("code", "RRC Layer (MCG)", language=None),
            MarkdownBlock("subheading", "Sequence Diagram (Mermaid)", level=3),
            MarkdownBlock("image", "diagram.png"),
        ],
    )

    split = split_subsections([section])

    assert [section.title for section in split] == [
        "Layer Architecture Overview",
        "Sequence Diagram (Mermaid)",
    ]


def test_extract_architecture_layers_parses_titles_functions_items_and_transitions():
    layers = extract_architecture_layers(
        """
RRC Layer (MCG)
- Receives SCGFailureInformation from RRC SCG
SCGFailureInformation
RRC Layer (SCG)
RrcNr_ProcessScgRlf()
- Builds SCGFailureInformation message
Random Access Problem Indication
MAC Layer (SCG)
MacRa_ProcessRaFailure()
- Detects RA failure
""".strip()
    )

    assert layers[0]["items"] == ["Receives SCGFailureInformation from RRC SCG"]
    assert layers[0]["transition"] == "SCGFailureInformation"
    assert layers[1]["function"] == "RrcNr_ProcessScgRlf()"


def test_theme_for_name_supports_ai_pastel():
    theme = theme_for_name("ai-pastel")

    assert theme.name == "ai-pastel"
    assert theme.cover_visual == "ai"


def test_build_presentation_accepts_ai_pastel_theme(tmp_path):
    md = tmp_path / "sample.md"
    md.write_text(
        """# Demo

## Definition
Short content.
""",
        encoding="utf-8",
    )
    output = tmp_path / "demo.pptx"

    build_presentation(md, output, mode="deck", theme_name="ai-pastel")

    assert output.exists()


def test_code_blocks_are_left_aligned_in_ai_pastel_theme(tmp_path):
    from pptx import Presentation
    from pptx.enum.text import PP_ALIGN

    md = tmp_path / "sample.md"
    md.write_text(
        """# Demo

## Code Implementation

### Key Code Snippets

```c
void demo(void)
{
    return;
}
```
""",
        encoding="utf-8",
    )
    output = tmp_path / "demo.pptx"

    build_presentation(md, output, mode="deck", theme_name="ai-pastel")

    prs = Presentation(output)
    code_shapes = [
        shape
        for slide in prs.slides
        for shape in slide.shapes
        if hasattr(shape, "text") and "void demo" in shape.text
    ]
    assert code_shapes
    assert code_shapes[0].text_frame.paragraphs[0].alignment in (None, PP_ALIGN.LEFT)


def test_ai_step_card_text_boxes_have_readable_height(tmp_path):
    from pptx import Presentation
    from pptx.util import Inches

    md = tmp_path / "sample.md"
    md.write_text(
        """# Demo

## UE Internal Procedure

### UE Behavior on Random Access Problem (SCG)
Per 3GPP TS 38.331 Clause 5.3.10.3 and TS 38.321 Clause 5.1.4:

1. **Step 1: MAC detects Random Access failure**
   - Spec: "If PREAMBLE_TRANSMISSION_COUNTER = preambleTransMax + 1"
   - Action: "indicate a Random Access problem to upper layers"
   - Code: `MacRa_ProcessRaFailure()`

2. **Step 2: RRC receives indication from SCG MAC**
   - Spec: "upon random access problem indication from SCG MAC"
   - Action: Consider SCG radio link failure detected
   - Code: `RrcNr_ProcessScgRlf()`

3. **Step 3: Determine failure type**
   - Spec: "set the failureType as randomAccessProblem"
   - Condition: Random access problem indication from SCG MAC
   - Code: `RrcNr_SetFailureType(RRC_FAILURE_RANDOM_ACCESS)`
""",
        encoding="utf-8",
    )
    output = tmp_path / "demo.pptx"

    build_presentation(md, output, mode="deck", theme_name="ai-pastel")

    prs = Presentation(output)
    value_shapes = [
        shape
        for slide in prs.slides
        for shape in slide.shapes
        if hasattr(shape, "text")
        and shape.text
        and shape.text not in {"Step", "Spec", "Action", "Code", "Condition"}
        and any(token in shape.text for token in ["MAC detects", "PREAMBLE", "RrcNr_", "radio link"])
    ]
    assert value_shapes
    assert min(shape.height for shape in value_shapes) >= Inches(0.16)


def test_format_bullet_item_removes_markdown_and_extracts_label():
    assert format_bullet_item('**Step 1: MAC detects Random Access failure**') == (
        "Step 1",
        "MAC detects Random Access failure",
    )
    assert format_bullet_item('Code: `MacRa_ProcessRaFailure()`') == (
        "Code",
        "MacRa_ProcessRaFailure()",
    )


class SectionLike:
    def __init__(self, title, blocks):
        self.title = title
        self.blocks = blocks
