"""
apply.py — Apply a format spec (from analyze.py) to a content document.

Usage:
    python apply.py <spec.json> <content.docx> <output.docx>
"""

import json
import sys
import os

from docx import Document

from .primitives import (
    set_doc_default_font,
    set_page_margins,
    format_body_text,
    format_headings,
    format_paragraph_spacing,
    handle_blank_lines,
    format_tables,
    format_table_borders,
    format_captions,
    OpResult,
)


def apply(spec_path: str, content_path: str, output_path: str) -> list[OpResult]:
    with open(spec_path, "r", encoding="utf-8") as f:
        spec = json.load(f)

    doc = Document(content_path)
    results = []

    # 1. Document defaults
    dd = spec.get("doc_defaults", {})
    if dd and any(v is not None for v in dd.values()):
        r = set_doc_default_font(
            doc,
            ea_font=dd.get("font_east_asia"),
            ascii_font=dd.get("font_ascii"),
            size_pt=dd.get("font_size_pt"),
        )
        results.append(r)
        print(f"  ✓ {r.message}")

    # 2. Page margins
    pm = spec.get("page_margins", {})
    if pm:
        r = set_page_margins(
            doc,
            top_mm=pm.get("margin_top_mm"),
            bottom_mm=pm.get("margin_bottom_mm"),
            left_mm=pm.get("margin_left_mm"),
            right_mm=pm.get("margin_right_mm"),
        )
        results.append(r)
        print(f"  ✓ {r.message}")

    # 3. Headings first (level 1/2/3)
    heading_configs = [(1, "heading_1"), (2, "heading_2"), (3, "heading_3")]
    for level, key in heading_configs:
        hf = spec.get("formats", {}).get(key)
        if hf:
            r = format_headings(
                doc,
                ea_font=hf.get("font_east_asia"),
                ascii_font=hf.get("font_ascii"),
                size_pt=hf.get("font_size_pt"),
                alignment=hf.get("alignment"),
                line_spacing_pt=hf.get("line_spacing_pt"),
                line_spacing_rule=hf.get("line_spacing_rule"),
                level=level,
            )
            results.append(r)
            print(f"  ✓ {r.message}")

    # 4. Paragraph spacing
    ps = spec.get("formats", {}).get("paragraph_spacing", {})
    if ps:
        r = format_paragraph_spacing(
            doc,
            space_before_pt=ps.get("space_before_pt"),
            space_after_pt=ps.get("space_after_pt"),
            role_filter=ps.get("role_filter"),
            line_spacing_pt=ps.get("line_spacing_pt"),
            line_spacing_rule=ps.get("line_spacing_rule"),
        )
        results.append(r)
        print(f"  ✓ {r.message}")

    # 5. Blank lines
    bl = spec.get("formats", {}).get("blank_lines", {})
    if bl:
        r = handle_blank_lines(
            doc,
            heading_1_before=bl.get("heading_1_before"),
            heading_1_after=bl.get("heading_1_after"),
            heading_2_before=bl.get("heading_2_before"),
            heading_2_after=bl.get("heading_2_after"),
            heading_3_before=bl.get("heading_3_before"),
            heading_3_after=bl.get("heading_3_after"),
            line_spacing_pt=bl.get("line_spacing_pt"),
        )
        results.append(r)
        print(f"  ✓ {r.message}")

    # 6. Tables
    tf = spec.get("formats", {}).get("tables", {})
    if tf:
        r = format_tables(
            doc,
            ea_font=tf.get("font_east_asia"),
            ascii_font=tf.get("font_ascii"),
            size_pt=tf.get("font_size_pt"),
            alignment=tf.get("alignment"),
            header_bold=tf.get("header_bold"),
            header_size_pt=tf.get("header_size_pt"),
            add_space_before=tf.get("add_space_before"),
            add_space_after=tf.get("add_space_after"),
        )
        results.append(r)
        print(f"  ✓ {r.message}")

    # 7. Table borders
    tb = spec.get("formats", {}).get("table_borders", {})
    if tb:
        r = format_table_borders(
            doc,
            style=tb.get("style"),
            top_border_size=tb.get("top_border_size"),
            header_bottom_size=tb.get("header_bottom_size"),
            bottom_border_size=tb.get("bottom_border_size"),
            data_border_size=tb.get("data_border_size"),
            sum_border_before=tb.get("sum_border_before"),
        )
        results.append(r)
        print(f"  ✓ {r.message}")

    # 8. Body text format
    bf = spec.get("formats", {}).get("body_text", {})
    if bf:
        r = format_body_text(
            doc,
            ea_font=bf.get("font_east_asia"),
            ascii_font=bf.get("font_ascii"),
            size_pt=bf.get("font_size_pt"),
            alignment=bf.get("alignment"),
            line_spacing_pt=bf.get("line_spacing_pt"),
            line_spacing_rule=bf.get("line_spacing_rule"),
            first_line_indent_pt=bf.get("first_line_indent_pt"),
        )
        results.append(r)
        print(f"  ✓ {r.message}")

    # 9. Table captions
    tcap = spec.get("formats", {}).get("table_caption", {})
    if tcap:
        r = format_captions(
            doc,
            caption_type="table",
            ea_font=tcap.get("font_east_asia"),
            ascii_font=tcap.get("font_ascii"),
            size_pt=tcap.get("font_size_pt"),
            alignment=tcap.get("alignment"),
            line_spacing_pt=tcap.get("line_spacing_pt"),
            line_spacing_rule=tcap.get("line_spacing_rule"),
            space_before_pt=tcap.get("space_before_pt"),
            space_after_pt=tcap.get("space_after_pt"),
        )
        results.append(r)
        print(f"  ✓ {r.message}")

    # 10. Figure captions
    fcap = spec.get("formats", {}).get("figure_caption", {})
    if fcap:
        r = format_captions(
            doc,
            caption_type="figure",
            ea_font=fcap.get("font_east_asia"),
            ascii_font=fcap.get("font_ascii"),
            size_pt=fcap.get("font_size_pt"),
            alignment=fcap.get("alignment"),
            line_spacing_pt=fcap.get("line_spacing_pt"),
            line_spacing_rule=fcap.get("line_spacing_rule"),
        )
        results.append(r)
        print(f"  ✓ {r.message}")

    # Save
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    doc.save(output_path)

    print(f"\n✅ Done! {len(results)} operations. Output: {output_path}")
    return results


def main():
    if len(sys.argv) != 4:
        print("Usage: python apply.py <spec.json> <content.docx> <output.docx>")
        sys.exit(1)
    apply(sys.argv[1], sys.argv[2], sys.argv[3])


if __name__ == "__main__":
    main()
