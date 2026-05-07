"""
analyze.py — Extract formatting specification from a template .docx.

Current version extracts:
- Document defaults (fonts, size, margins)
- Body text format (font, size, alignment, line spacing, first-line indent)
- Heading format (heading 1/2/3, chapter/section/subsection titles)
- Natural language hints: font names, sizes, blank lines, table formatting

Usage:
    python analyze.py <template.docx> <output.json>
"""

import json
import re
import sys
from docx import Document
from docx.oxml.ns import qn


def _get_doc_defaults(doc) -> dict:
    """Extract document-level default font settings from XML."""
    styles_xml = doc.styles.element
    defaults = styles_xml.find(qn("w:docDefaults"))
    result = {
        "font_east_asia": None,
        "font_ascii": None,
        "font_size_pt": None,
    }
    if defaults is not None:
        rpr_default = defaults.find(qn("w:rPrDefault"))
        if rpr_default is not None:
            rpr = rpr_default.find(qn("w:rPr"))
            if rpr is not None:
                fonts = rpr.find(qn("w:rFonts"))
                if fonts is not None:
                    result["font_east_asia"] = fonts.get(qn("w:eastAsia"))
                    result["font_ascii"] = fonts.get(qn("w:ascii"))
                sz = rpr.find(qn("w:sz"))
                if sz is not None:
                    result["font_size_pt"] = int(sz.get(qn("w:val"))) / 2
    # Fill defaults — every docx has these
    if result["font_east_asia"] is None:
        result["font_east_asia"] = "宋体"
    if result["font_ascii"] is None:
        result["font_ascii"] = "Times New Roman"
    if result["font_size_pt"] is None:
        result["font_size_pt"] = 12.0
    return result


def _get_page_margins(doc) -> dict:
    """Extract page margins from first section."""
    s = doc.sections[0]
    return {
        "margin_top_mm": round(s.top_margin.mm, 1),
        "margin_bottom_mm": round(s.bottom_margin.mm, 1),
        "margin_left_mm": round(s.left_margin.mm, 1),
        "margin_right_mm": round(s.right_margin.mm, 1),
    }


def _get_run_font_info(run) -> dict:
    """Get font info from a single run's XML."""
    rPr = run._element.find(qn("w:rPr"))
    if rPr is None:
        return {}

    info = {}
    fonts = rPr.find(qn("w:rFonts"))
    if fonts is not None:
        ea = fonts.get(qn("w:eastAsia"))
        asc = fonts.get(qn("w:ascii"))
        if ea:
            info["font_east_asia"] = ea
        if asc:
            info["font_ascii"] = asc

    sz = rPr.find(qn("w:sz"))
    if sz is not None:
        info["font_size_pt"] = int(sz.get(qn("w:val"))) / 2

    b = rPr.find(qn("w:b"))
    if b is not None:
        info["bold"] = True

    return info


def _get_para_spacing_info(para) -> dict:
    """Get paragraph spacing/indent info from XML."""
    pPr = para._element.find(qn("w:pPr"))
    if pPr is None:
        return {}

    info = {}

    # Alignment
    jc = pPr.find(qn("w:jc"))
    if jc is not None:
        val = jc.get(qn("w:val"))
        align_map = {
            "left": "left", "center": "center", "right": "right",
            "both": "justify",
        }
        info["alignment"] = align_map.get(val, val)
    elif para.alignment is not None:
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        m = {
            WD_ALIGN_PARAGRAPH.LEFT: "left",
            WD_ALIGN_PARAGRAPH.CENTER: "center",
            WD_ALIGN_PARAGRAPH.RIGHT: "right",
            WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
        }
        info["alignment"] = m.get(para.alignment)

    # Spacing
    spacing = pPr.find(qn("w:spacing"))
    if spacing is not None:
        line = spacing.get(qn("w:line"))
        line_rule = spacing.get(qn("w:lineRule"))
        if line:
            info["line_spacing_pt"] = int(line) / 20
        if line_rule:
            rule_map = {"auto": "auto", "exact": "exact", "atLeast": "at_least"}
            info["line_spacing_rule"] = rule_map.get(line_rule, line_rule)

        before = spacing.get(qn("w:before"))
        after = spacing.get(qn("w:after"))
        if before:
            info["space_before_pt"] = int(before) / 20
        if after:
            info["space_after_pt"] = int(after) / 20

    # Indentation
    ind = pPr.find(qn("w:ind"))
    if ind is not None:
        first_line = ind.get(qn("w:firstLine"))
        if first_line:
            info["first_line_indent_pt"] = int(first_line) / 20

    return info


def _classify_role(text: str, style_name: str) -> str | None:
    """Classify a paragraph into a semantic role based on style and content."""
    if not text:
        return None

    # Heading style
    if style_name:
        sn = style_name.lower()
        if sn == "heading 1" or sn == "heading1":
            return "heading_1"
        if sn == "heading 2" or sn == "heading2":
            return "heading_2"
        if sn == "heading 3" or sn == "heading3":
            return "heading_3"

    # "第X章" or "X 标题" pattern → heading 1
    if re.match(r'^第[一二三四五六七八九十百千\d]+章', text):
        return "heading_1"
    if re.match(r'^\d+\s+\S', text) and len(text) < 30:
        return "heading_1"

    # "X.X.X" pattern → heading 3
    if re.match(r'^\d+\.\d+\.\d+', text):
        return "heading_3"

    # "X.X" pattern → heading 2
    if re.match(r'^\d+\.\d+', text):
        return "heading_2"

    # Special headings
    if text.strip() in ("摘  要", "摘要", "目  录", "目录",
                         "参考文献", "参 考 文 献",
                         "致  谢", "致谢", "附录"):
        return "heading_1"

    return None


def _extract_para_format(para, doc_defaults: dict) -> dict:
    """Extract full format info from a paragraph."""
    sample = {}
    if para.runs:
        font_info = _get_run_font_info(para.runs[0])
        sample["font_east_asia"] = font_info.get("font_east_asia") or doc_defaults.get("font_east_asia")
        sample["font_ascii"] = font_info.get("font_ascii") or doc_defaults.get("font_ascii")
        sample["font_size_pt"] = font_info.get("font_size_pt") or doc_defaults.get("font_size_pt")
        sample["bold"] = font_info.get("bold", False)
    else:
        sample["font_east_asia"] = doc_defaults.get("font_east_asia")
        sample["font_ascii"] = doc_defaults.get("font_ascii")
        sample["font_size_pt"] = doc_defaults.get("font_size_pt")

    para_info = _get_para_spacing_info(para)
    sample.update(para_info)
    return sample


def _collect_heading_samples(doc, doc_defaults: dict) -> dict[str, list[dict]]:
    """Collect format samples for each heading level."""
    heading_samples: dict[str, list[dict]] = {
        "heading_1": [], "heading_2": [], "heading_3": [],
    }
    for para in doc.paragraphs:
        text = para.text.strip()
        role = _classify_role(text, para.style.name if para.style else "")
        if role not in heading_samples:
            continue
        sample = _extract_para_format(para, doc_defaults)
        sample["text_preview"] = text[:60]
        heading_samples[role].append(sample)
    return heading_samples


def _compute_heading_format(samples: list[dict], doc_defaults: dict) -> dict:
    """Compute consensus heading format. Headings don't have first-line indent."""
    if not samples:
        return {}

    def most_common(values):
        values = [v for v in values if v is not None]
        if not values:
            return None
        return max(set(values), key=values.count)

    fmt = {
        "font_east_asia": most_common([s.get("font_east_asia") for s in samples]),
        "font_ascii": most_common([s.get("font_ascii") for s in samples]),
        "font_size_pt": most_common([s.get("font_size_pt") for s in samples]),
        "bold": any(s.get("bold") for s in samples),
        "alignment": most_common([s.get("alignment") for s in samples]),
        "line_spacing_pt": most_common([s.get("line_spacing_pt") for s in samples]),
        "line_spacing_rule": most_common([s.get("line_spacing_rule") for s in samples]),
    }
    # Keep alignment even if None (to distinguish 'not set' from 'missing key')
    alignment_val = fmt.get("alignment")
    result = {k: v for k, v in fmt.items() if v is not None and v is not False}
    result["alignment"] = alignment_val
    return result


def _is_body_text(text: str, style_name: str) -> bool:
    """Check if a paragraph is likely body text."""
    if not text or len(text) < 10:
        return False
    if style_name and style_name.startswith("Heading"):
        return False
    if _classify_role(text, style_name):
        return False
    return True


def _parse_natural_language(doc) -> dict:
    """Read template's text paragraphs and extract format hints from natural language."""
    CHINESE_SIZE_MAP = {
        "初号": 42, "小初": 36, "一号": 26, "小一": 24,
        "二号": 22, "小二": 18, "三号": 16, "小三": 15,
        "四号": 14, "小四": 12, "五号": 10.5, "小五": 9,
        "八号": 5, "六号": 7.5, "小六": 6.5,
    }
    hints = {
        "body_text": {}, "heading_1": {}, "heading_2": {}, "heading_3": {},
        "blank_lines": {}, "tables": {}, "table_borders": {},
        "table_caption": {}, "figure_caption": {}, "paragraph_spacing": {},
    }

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue

        # ---- Font + size detection ----
        for cname, cpt in CHINESE_SIZE_MAP.items():
            if cname in text:
                role = None
                if "正文" in text or "摘要" in text:
                    role = "body_text"
                    hints[role]["font_size_pt"] = cpt
                    if "宋体" in text: hints[role]["font_east_asia"] = "宋体"
                    if "Times New Roman" in text or "TNR" in text: hints[role]["font_ascii"] = "Times New Roman"
                elif "章" in text and ("标题" in text or "标" in text):
                    role = "heading_1"
                    hints[role]["font_size_pt"] = cpt
                    if "黑体" in text: hints[role]["font_east_asia"] = "黑体"
                    if "楷体" in text: hints[role]["font_east_asia"] = "楷体_GB2312"
                elif re.search(r'节|小节|\.\d', text):
                    level = 2 if re.search(r'节|\.\d\s', text) else 3
                    role = f"heading_{level}"
                    hints[role]["font_size_pt"] = cpt
                    if "黑体" in text: hints[role]["font_east_asia"] = "黑体"
                    if "楷体" in text: hints[role]["font_east_asia"] = "楷体_GB2312"

                # Fallback: inline format like "3.1 基本荷载取值    黑体小三号"
                if not role and re.search(r'\d+\.\d+\.\d+', text):
                    hints["heading_3"]["font_size_pt"] = cpt
                    if "黑体" in text: hints["heading_3"]["font_east_asia"] = "黑体"
                    if "楷体" in text: hints["heading_3"]["font_east_asia"] = "楷体_GB2312"
                    if "Times New Roman" in text: hints["heading_3"]["font_ascii"] = "Times New Roman"
                elif not role and re.search(r'\d+\.\d+', text):
                    hints["heading_2"]["font_size_pt"] = cpt
                    if "黑体" in text: hints["heading_2"]["font_east_asia"] = "黑体"
                    if "楷体" in text: hints["heading_2"]["font_east_asia"] = "楷体_GB2312"
                    if "Times New Roman" in text: hints["heading_2"]["font_ascii"] = "Times New Roman"

        # ---- Table / Caption text ----
        if "表中文字" in text or "表内文字" in text:
            if "宋体" in text: hints["tables"]["font_east_asia"] = "宋体"
            if "Times New Roman" in text: hints["tables"]["font_ascii"] = "Times New Roman"
            if "五号" in text: hints["tables"]["font_size_pt"] = 10.5
            hints["tables"]["alignment"] = "center"
            hints["tables"]["header_bold"] = True
            if "add_space" not in hints["tables"]:
                hints["tables"]["add_space_before"] = True
                hints["tables"]["add_space_after"] = True
        if "表题注" in text:
            hints["table_caption"]["font_east_asia"] = "宋体"
            hints["table_caption"]["font_size_pt"] = 10.5
            hints["table_caption"]["alignment"] = "center"
        if "图题注" in text:
            hints["figure_caption"]["font_east_asia"] = "宋体"
            hints["figure_caption"]["font_size_pt"] = 10.5
            hints["figure_caption"]["alignment"] = "center"
        if "三线表" in text:
            hints["table_borders"]["style"] = "three_line"
        if "表头加粗" in text or "表头粗" in text:
            hints["tables"]["header_bold"] = True

        # ---- Alignment ----
        if "居中" in text and ("表" not in text or "表中" not in text):
            if "章" in text: hints["heading_1"]["alignment"] = "center"
            elif "正文" in text: hints["body_text"]["alignment"] = "center"
        if "两端对齐" in text or "分散对齐" in text:
            hints["body_text"]["alignment"] = "justify"
        if "左对齐" in text:
            if "标题" in text:
                hints["heading_2"]["alignment"] = "left"
                hints["heading_3"]["alignment"] = "left"

        # ---- First-line indent ----
        m = re.search(r'首行缩进(\d+)\s*字符', text)
        if m:
            chars = int(m.group(1))
            hints["body_text"]["first_line_indent_pt"] = chars * 12
        elif "首行缩进" in text:
            hints["body_text"]["first_line_indent_pt"] = 24.0

        # ---- Line spacing ----
        m = re.search(r'([\d.]+)\s*倍\s*行距', text)
        if m:
            hints["body_text"]["line_spacing_multiple"] = float(m.group(1))
        m = re.search(r'固定值\s*([\d.]+)\s*磅', text)
        if m:
            hints["body_text"]["line_spacing_pt"] = float(m.group(1))
            hints["body_text"]["line_spacing_rule"] = "exact"

        # ---- Blank lines ----
        if "空一行" in text:
            hints["blank_lines"]["line_spacing_pt"] = 20.0
            hints["blank_lines"]["heading_1_before"] = 1
            hints["blank_lines"]["heading_1_after"] = 1

        # ---- Paragraph spacing ----
        m = re.search(r'段[前后]\s*(\d+)\s*[磅pt]', text)
        if m:
            val = float(m.group(1))
            kw = "space_before_pt" if "段前" in text else "space_after_pt"
            hints["paragraph_spacing"][kw] = val

    return hints


def analyze(template_path: str) -> dict:
    doc = Document(template_path)

    doc_defaults = _get_doc_defaults(doc)
    page_margins = _get_page_margins(doc)

    # Heading samples (from XML)
    heading_samples = _collect_heading_samples(doc, doc_defaults)

    # Collect body text samples (from XML)
    body_samples = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if not _is_body_text(text, para.style.name if para.style else ""):
            continue
        sample = _extract_para_format(para, doc_defaults)
        sample["text_preview"] = text[:60]
        body_samples.append(sample)

    # Compute formats from XML
    body_format = _compute_consensus(body_samples, doc_defaults)
    h1_fmt = _compute_heading_format(heading_samples["heading_1"], doc_defaults)
    h2_fmt = _compute_heading_format(heading_samples["heading_2"], doc_defaults)
    h3_fmt = _compute_heading_format(heading_samples["heading_3"], doc_defaults)

    # Overlay natural language hints
    nl_hints = _parse_natural_language(doc)

    def _nl_merge(base: dict, hints: dict, is_heading: bool = False) -> dict:
        if not base:
            return hints if hints else {}
        result = dict(base)
        for k, v in hints.items():
            if v is not None and v is not False and v != {}:
                if is_heading:
                    result[k] = v
                else:
                    if k not in result or result.get(k) is None:
                        result[k] = v
        return result

    formats = {}
    formats["body_text"] = _nl_merge(body_format, nl_hints.get("body_text", {}), False)
    if h1_fmt or nl_hints.get("heading_1"):
        formats["heading_1"] = _nl_merge(h1_fmt, nl_hints.get("heading_1", {}), True)
    if h2_fmt or nl_hints.get("heading_2"):
        formats["heading_2"] = _nl_merge(h2_fmt, nl_hints.get("heading_2", {}), True)
    if h3_fmt or nl_hints.get("heading_3"):
        formats["heading_3"] = _nl_merge(h3_fmt, nl_hints.get("heading_3", {}), True)

    for extra_key in ["tables", "table_borders", "table_caption",
                       "figure_caption", "blank_lines", "paragraph_spacing"]:
        v = nl_hints.get(extra_key, {})
        if v:
            clean = {k2: v2 for k2, v2 in v.items() if v2 not in ({}, None, False, "")}
            if clean:
                formats[extra_key] = clean

    return {
        "source_file": template_path,
        "doc_defaults": doc_defaults,
        "page_margins": page_margins,
        "formats": formats,
    }


def _compute_consensus(samples: list[dict], doc_defaults: dict) -> dict:
    """Compute the most representative body text format from samples."""
    if not samples:
        return {
            "font_east_asia": doc_defaults.get("font_east_asia") or "宋体",
            "font_ascii": doc_defaults.get("font_ascii") or "Times New Roman",
            "font_size_pt": doc_defaults.get("font_size_pt") or 12.0,
            "alignment": "justify",
            "line_spacing_pt": None,
            "first_line_indent_pt": None,
        }

    def most_common(values):
        values = [v for v in values if v is not None]
        if not values:
            return None
        return max(set(values), key=values.count)

    return {
        "font_east_asia": most_common([s.get("font_east_asia") for s in samples]),
        "font_ascii": most_common([s.get("font_ascii") for s in samples]),
        "font_size_pt": most_common([s.get("font_size_pt") for s in samples]),
        "bold": any(s.get("bold") for s in samples),
        "alignment": most_common([s.get("alignment") for s in samples]),
        "line_spacing_pt": most_common([s.get("line_spacing_pt") for s in samples]),
        "line_spacing_rule": most_common([s.get("line_spacing_rule") for s in samples]),
        "first_line_indent_pt": most_common([s.get("first_line_indent_pt") for s in samples]),
    }


def main():
    if len(sys.argv) != 3:
        print("Usage: python analyze.py <template.docx> <output.json>")
        sys.exit(1)

    template_path = sys.argv[1]
    output_path = sys.argv[2]

    spec = analyze(template_path)

    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(spec, f, ensure_ascii=False, indent=2)

    bf = spec["formats"].get("body_text", {})
    h1 = spec["formats"].get("heading_1", {})
    h2 = spec["formats"].get("heading_2", {})
    h3 = spec["formats"].get("heading_3", {})

    print(f"✅ Analyzed: {template_path}")
    print(f"   Body text: {bf.get('font_east_asia')}/{bf.get('font_ascii')} "
          f"{bf.get('font_size_pt')}pt, "
          f"align={bf.get('alignment')}, "
          f"indent={bf.get('first_line_indent_pt')}pt")
    if h1:
        print(f"   Heading 1: {h1.get('font_east_asia')}/{h1.get('font_ascii')} "
              f"{h1.get('font_size_pt')}pt, align={h1.get('alignment')}")
    if h2:
        print(f"   Heading 2: {h2.get('font_east_asia')}/{h2.get('font_ascii')} "
              f"{h2.get('font_size_pt')}pt, align={h2.get('alignment')}")
    if h3:
        print(f"   Heading 3: {h3.get('font_east_asia')}/{h3.get('font_ascii')} "
              f"{h3.get('font_size_pt')}pt, align={h3.get('alignment')}")
    print(f"   Output: {output_path}")


if __name__ == "__main__":
    main()
