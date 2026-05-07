"""
primitives.py — Document operation primitives for .docx manipulation.

Each primitive:
  - Takes a Document + specific parameters
  - Returns OpResult(success, message, affected_count, details)

Interface convention:
  def primitive_name(doc, **params) -> OpResult

Adding new primitives:
  1. Write the function
  2. Register it with @register("name") decorator
  3. Done
"""

from dataclasses import dataclass, field
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Pt, Cm


@dataclass
class OpResult:
    success: bool
    message: str = ""
    affected_count: int = 0
    details: list[str] = field(default_factory=list)


def _align(s: str):
    if s is None:
        return WD_ALIGN_PARAGRAPH.LEFT
    return {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }.get(s, WD_ALIGN_PARAGRAPH.LEFT)


def _set_run_font(run, ea_font: str | None = None, ascii_font: str | None = None,
                  size_pt: float | None = None, bold: bool | None = None):
    rPr = run._element.get_or_add_rPr()
    if ea_font or ascii_font:
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        if ea_font:
            rFonts.set(qn("w:eastAsia"), ea_font)
        if ascii_font:
            rFonts.set(qn("w:ascii"), ascii_font)
            rFonts.set(qn("w:hAnsi"), ascii_font)
    if size_pt is not None:
        sz_val = str(int(size_pt * 2))
        sz_el = rPr.find(qn("w:sz"))
        if sz_el is None:
            sz_el = OxmlElement("w:sz")
            rPr.append(sz_el)
        sz_el.set(qn("w:val"), sz_val)
        szCs = rPr.find(qn("w:szCs"))
        if szCs is None:
            szCs = OxmlElement("w:szCs")
            rPr.append(szCs)
        szCs.set(qn("w:val"), sz_val)
    if bold is not None:
        if bold:
            b_el = rPr.find(qn("w:b"))
            if b_el is None:
                b_el = OxmlElement("w:b")
                rPr.append(b_el)
        else:
            b_el = rPr.find(qn("w:b"))
            if b_el is not None:
                rPr.remove(b_el)
            bCs_el = rPr.find(qn("w:bCs"))
            if bCs_el is not None:
                rPr.remove(bCs_el)


def _set_para_spacing_xml(para, line_spacing_pt: float | None = None,
                          line_rule: str = "exact",
                          first_line_indent_pt: float | None = None,
                          space_before_pt: float | None = None,
                          space_after_pt: float | None = None):
    pPr = para._element.get_or_add_pPr()
    spacing = pPr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        pPr.append(spacing)
    if line_spacing_pt is not None:
        rule_map = {"auto": "auto", "exact": "exact", "at_least": "atLeast"}
        spacing.set(qn("w:line"), str(int(line_spacing_pt * 20)))
        spacing.set(qn("w:lineRule"), rule_map.get(line_rule, "exact"))
    if space_before_pt is not None:
        spacing.set(qn("w:before"), str(int(space_before_pt * 20)))
    if space_after_pt is not None:
        spacing.set(qn("w:after"), str(int(space_after_pt * 20)))
    if first_line_indent_pt is not None:
        ind = pPr.find(qn("w:ind"))
        if ind is None:
            ind = OxmlElement("w:ind")
            pPr.append(ind)
        ind.set(qn("w:firstLine"), str(int(first_line_indent_pt * 20)))


PRIMITIVE_REGISTRY: dict[str, callable] = {}

def register(name: str):
    def decorator(fn):
        PRIMITIVE_REGISTRY[name] = fn
        return fn
    return decorator

def list_primitives() -> list[str]:
    return list(PRIMITIVE_REGISTRY.keys())


# ── Basic Primitives ────────────────────────────────────────────────────────

@register("set_doc_default_font")
def set_doc_default_font(doc: Document, ea_font: str = "宋体",
                         ascii_font: str = "Times New Roman",
                         size_pt: float = 12.0) -> OpResult:
    styles_xml = doc.styles.element
    defaults = styles_xml.find(qn("w:docDefaults"))
    if defaults is None:
        defaults = OxmlElement("w:docDefaults")
        styles_xml.insert(0, defaults)
    rpr_default = defaults.find(qn("w:rPrDefault"))
    if rpr_default is None:
        rpr_default = OxmlElement("w:rPrDefault")
        defaults.append(rpr_default)
    rPr = rpr_default.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        rpr_default.append(rPr)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    if ea_font: rFonts.set(qn("w:eastAsia"), ea_font)
    if ascii_font: rFonts.set(qn("w:ascii"), ascii_font); rFonts.set(qn("w:hAnsi"), ascii_font)
    if size_pt:
        sz_val = str(int(size_pt * 2))
        sz = rPr.find(qn("w:sz"))
        if sz is None:
            sz = OxmlElement("w:sz")
            rPr.append(sz)
        sz.set(qn("w:val"), sz_val)
        szCs = rPr.find(qn("w:szCs"))
        if szCs is None:
            szCs = OxmlElement("w:szCs")
            rPr.append(szCs)
        szCs.set(qn("w:val"), sz_val)
    return OpResult(True, f"Default font: {ea_font}/{ascii_font} {size_pt}pt")


@register("set_page_margins")
def set_page_margins(doc: Document, top_mm: float, bottom_mm: float,
                     left_mm: float, right_mm: float) -> OpResult:
    for section in doc.sections:
        section.top_margin = Cm(top_mm / 10)
        section.bottom_margin = Cm(bottom_mm / 10)
        section.left_margin = Cm(left_mm / 10)
        section.right_margin = Cm(right_mm / 10)
    return OpResult(True, f"Margins: T={top_mm} B={bottom_mm} L={left_mm} R={right_mm}mm")


@register("set_font")
def set_font(para, ea_font: str | None = None,
             ascii_font: str | None = None,
             size_pt: float | None = None,
             bold: bool | None = None) -> OpResult:
    count = 0
    for run in para.runs:
        _set_run_font(run, ea_font=ea_font, ascii_font=ascii_font, size_pt=size_pt, bold=bold)
        count += 1
    if not para.runs and para.text.strip():
        run = para.add_run(para.text)
        _set_run_font(run, ea_font=ea_font, ascii_font=ascii_font, size_pt=size_pt, bold=bold)
        count = 1
    return OpResult(True, f"Font set on {count} runs", affected_count=count)


@register("set_alignment")
def set_alignment(para, alignment: str) -> OpResult:
    para.alignment = _align(alignment)
    return OpResult(True, f"Alignment: {alignment}")


@register("set_line_spacing")
def set_line_spacing(para, spacing_pt: float, rule: str = "exact") -> OpResult:
    _set_para_spacing_xml(para, line_spacing_pt=spacing_pt, line_rule=rule)
    return OpResult(True, f"Line spacing: {spacing_pt}pt ({rule})")


@register("set_first_line_indent")
def set_first_line_indent(para, indent_pt: float) -> OpResult:
    _set_para_spacing_xml(para, first_line_indent_pt=indent_pt)
    return OpResult(True, f"First-line indent: {indent_pt}pt")


# ── Compound Primitives ─────────────────────────────────────────────────────

@register("format_body_text")
def format_body_text(doc: Document,
                     ea_font: str = "宋体",
                     ascii_font: str = "Times New Roman",
                     size_pt: float = 12.0,
                     alignment: str = "justify",
                     line_spacing_pt: float | None = None,
                     line_spacing_rule: str = "exact",
                     first_line_indent_pt: float | None = None) -> OpResult:
    count = 0
    details = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text or len(text) < 10:
            continue
        if para.style and para.style.name.startswith("Heading"):
            continue
        set_font(para, ea_font=ea_font, ascii_font=ascii_font, size_pt=size_pt)
        set_alignment(para, alignment)
        if line_spacing_pt:
            set_line_spacing(para, line_spacing_pt, line_spacing_rule)
        if first_line_indent_pt:
            set_first_line_indent(para, first_line_indent_pt)
        count += 1
        details.append(text[:40])
    return OpResult(True,
                    f"Body text: {ea_font}/{ascii_font} {size_pt}pt, "
                    f"{alignment}, ls={line_spacing_pt}pt, indent={first_line_indent_pt}pt. "
                    f"{count} paragraphs",
                    affected_count=count, details=details)


@register("format_headings")
def format_headings(doc: Document,
                    ea_font: str = "黑体",
                    ascii_font: str = "Times New Roman",
                    size_pt: float = 16.0,
                    alignment: str = "center",
                    line_spacing_pt: float | None = None,
                    line_spacing_rule: str = "exact",
                    level: int = 1) -> OpResult:
    import re
    patterns = {
        1: r'^(第[一二三四五六七八九十百千\d]+章|\d+\s+\S)',
        2: r'^\d+\.\d+(?!\.\d)',
        3: r'^\d+\.\d+\.\d+',
    }
    special_h1 = {"摘  要", "摘要", "目  录", "目录",
                   "参考文献", "参 考 文 献",
                   "致  谢", "致谢", "附录"}
    pattern = patterns.get(level)
    if not pattern:
        return OpResult(False, f"Unknown heading level: {level}")
    count = 0
    details = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        matches = False
        if level == 1:
            if re.match(pattern, text) or text in special_h1:
                matches = True
        else:
            if re.match(pattern, text):
                matches = True
        if not matches:
            continue
        set_font(para, ea_font=ea_font, ascii_font=ascii_font, size_pt=size_pt)
        set_alignment(para, alignment)
        pPr = para._element.get_or_add_pPr()
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            ind.attrib.pop(qn("w:firstLine"), None)
        from docx.oxml import OxmlElement as _OE
        ls_pt = line_spacing_pt if line_spacing_pt is not None else size_pt
        ls_twips = int(ls_pt * 20)
        spacing_el = pPr.find(qn("w:spacing"))
        if spacing_el is None:
            spacing_el = _OE("w:spacing")
            pPr.append(spacing_el)
        spacing_el.set(qn("w:line"), str(ls_twips))
        spacing_el.set(qn("w:lineRule"), "auto")
        style_name = f"Heading {level}"
        try:
            h_style = para.part.document.styles[style_name]
            h_style.font.name = ascii_font or "Times New Roman"
            h_rPr = h_style.element.find(qn("w:rPr"))
            if h_rPr is None:
                h_rPr = _OE("w:rPr")
                h_style.element.append(h_rPr)
            h_rFonts = h_rPr.find(qn("w:rFonts"))
            if h_rFonts is None:
                h_rFonts = _OE("w:rFonts")
                h_rPr.insert(0, h_rFonts)
            if ea_font: h_rFonts.set(qn("w:eastAsia"), ea_font)
            if ascii_font: h_rFonts.set(qn("w:ascii"), ascii_font); h_rFonts.set(qn("w:hAnsi"), ascii_font)
            h_sz = h_rPr.find(qn("w:sz"))
            if h_sz is None:
                h_sz = _OE("w:sz")
                h_rPr.append(h_sz)
            h_sz.set(qn("w:val"), str(int(size_pt * 2)))
            h_szCs = h_rPr.find(qn("w:szCs"))
            if h_szCs is None:
                h_szCs = _OE("w:szCs")
                h_rPr.append(h_szCs)
            h_szCs.set(qn("w:val"), str(int(size_pt * 2)))
            h_pPr = h_style.element.find(qn("w:pPr"))
            if h_pPr is None:
                h_pPr = _OE("w:pPr")
                h_style.element.insert(0, h_pPr)
            h_spacing = h_pPr.find(qn("w:spacing"))
            if h_spacing is None:
                h_spacing = _OE("w:spacing")
                h_pPr.append(h_spacing)
            h_spacing.set(qn("w:line"), str(ls_twips))
            h_spacing.set(qn("w:lineRule"), "auto")
            para.style = h_style
        except KeyError:
            pass
        count += 1
        details.append(text[:50])
    return OpResult(True,
                    f"Heading level {level}: {ea_font}/{ascii_font} {size_pt}pt, {alignment}. "
                    f"{count} headings formatted",
                    affected_count=count, details=details)


@register("format_paragraph_spacing")
def format_paragraph_spacing(doc: Document,
                              space_before_pt: float | None = None,
                              space_after_pt: float | None = None,
                              role_filter: str | None = None,
                              line_spacing_pt: float | None = None,
                              line_spacing_rule: str = "exact") -> OpResult:
    count = 0
    details = []
    for para in doc.paragraphs:
        text = para.text.strip()
        if role_filter is None:
            if not text or len(text) < 2:
                continue
        elif role_filter == "body":
            if not text or len(text) < 2:
                continue
            if para.style and para.style.name.startswith("Heading"):
                continue
        elif role_filter == "heading":
            if not (para.style and para.style.name.startswith("Heading")):
                continue
        pPr = para._element.get_or_add_pPr()
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            from docx.oxml import OxmlElement
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        if space_before_pt is not None:
            spacing.set(qn("w:before"), str(int(space_before_pt * 20)))
        if space_after_pt is not None:
            spacing.set(qn("w:after"), str(int(space_after_pt * 20)))
        if line_spacing_pt is not None:
            spacing.set(qn("w:line"), str(int(line_spacing_pt * 20)))
            spacing.set(qn("w:lineRule"), line_spacing_rule)
        count += 1
        if text:
            details.append(text[:40])
    return OpResult(True,
                    f"Paragraph spacing: before={space_before_pt}pt after={space_after_pt}pt "
                    f"filter={role_filter}. {count} paragraphs",
                    affected_count=count, details=details)


@register("handle_blank_lines")
def handle_blank_lines(doc: Document,
                       heading_1_before: int = 2,
                       heading_1_after: int = 1,
                       heading_2_before: int = 1,
                       heading_2_after: int = 0,
                       heading_3_before: int = 1,
                       heading_3_after: int = 0,
                       line_spacing_pt: float = 20.0) -> OpResult:
    from docx.oxml import OxmlElement as _OE
    heading_info = []
    for i, para in enumerate(doc.paragraphs):
        style = para.style.name if para.style else ""
        if not style.startswith("Heading"):
            continue
        try:
            level = int(style.replace("Heading ", ""))
        except ValueError:
            continue
        h_before = {1: heading_1_before, 2: heading_2_before, 3: heading_3_before}.get(level, 0)
        h_after = {1: heading_1_after, 2: heading_2_after, 3: heading_3_after}.get(level, 0)
        blank_before = h_before if h_before is not None else 0
        blank_after = h_after if h_after is not None else 0
        if blank_before > 0 or blank_after > 0:
            heading_info.append((i, para._element, blank_before, blank_after, para.text[:40], level))

    def make_blank_para():
        p = _OE("w:p")
        pPr = _OE("w:pPr")
        spacing = _OE("w:spacing")
        twips = int(line_spacing_pt * 20)
        spacing.set(qn("w:line"), str(twips))
        spacing.set(qn("w:lineRule"), "exact")
        pPr.append(spacing)
        p.append(pPr)
        return p

    total_inserted = 0
    details = []
    for para_idx, para_elem, blank_before, blank_after, text_preview, level in heading_info:
        parent = para_elem.getparent()
        # Remove existing blank paras before/after
        prev_elem = para_elem.getprevious()
        while prev_elem is not None:
            tag = prev_elem.tag.split('}')[-1] if '}' in prev_elem.tag else prev_elem.tag
            if tag == 'p' and (prev_elem.text is None or prev_elem.text.strip() == ''):
                next_prev = prev_elem.getprevious()
                parent.remove(prev_elem)
                prev_elem = next_prev
            else:
                break
        next_elem = para_elem.getnext()
        while next_elem is not None:
            tag = next_elem.tag.split('}')[-1] if '}' in next_elem.tag else next_elem.tag
            if tag == 'p' and (next_elem.text is None or next_elem.text.strip() == ''):
                next_next = next_elem.getnext()
                parent.remove(next_elem)
                next_elem = next_next
            else:
                break
        for _ in range(blank_after):
            para_elem.addnext(make_blank_para())
            total_inserted += 1
        for _ in range(blank_before):
            para_elem.addprevious(make_blank_para())
            total_inserted += 1
        details.append(f"H{level} \"{text_preview}\": +{blank_before}/+{blank_after} blanks")
    return OpResult(True,
                    f"Blank lines: H1({heading_1_before}b/{heading_1_after}a) "
                    f"H2({heading_2_before}b/{heading_2_after}a) "
                    f"H3({heading_3_before}b/{heading_3_after}a). "
                    f"{total_inserted} blank paragraphs inserted, {len(heading_info)} headings affected",
                    affected_count=total_inserted, details=details)


@register("format_tables")
def format_tables(doc: Document,
                  ea_font: str = "宋体",
                  ascii_font: str = "Times New Roman",
                  size_pt: float = 10.5,
                  alignment: str = "center",
                  header_bold: bool = True,
                  header_size_pt: float | None = None,
                  add_space_before: bool = False,
                  add_space_after: bool = False) -> OpResult:
    table_count = 0
    cell_count = 0
    details = []
    for table in doc.tables:
        try:
            table.alignment = _align(alignment)
        except Exception:
            pass

        if add_space_before:
            tbl_elem = table._tbl
            prev = tbl_elem.getprevious()
            needs_space = True
            if prev is not None:
                tag = prev.tag.split('}')[-1] if '}' in prev.tag else prev.tag
                if tag == 'p' and (prev.text is None or prev.text.strip() == ''):
                    needs_space = False
            if needs_space:
                blank = OxmlElement("w:p")
                bp = OxmlElement("w:pPr"); bs = OxmlElement("w:spacing")
                bs.set(qn("w:line"), "240"); bs.set(qn("w:lineRule"), "exact")
                bp.append(bs); blank.append(bp)
                tbl_elem.addprevious(blank)

        if add_space_after:
            tbl_elem = table._tbl
            nxt = tbl_elem.getnext()
            needs_space = True
            if nxt is not None:
                tag = nxt.tag.split('}')[-1] if '}' in nxt.tag else nxt.tag
                if tag == 'p' and (nxt.text is None or nxt.text.strip() == ''):
                    needs_space = False
            if needs_space:
                blank = OxmlElement("w:p")
                bp2 = OxmlElement("w:pPr"); bs2 = OxmlElement("w:spacing")
                bs2.set(qn("w:line"), "240"); bs2.set(qn("w:lineRule"), "exact")
                bp2.append(bs2); blank.append(bp2)
                tbl_elem.addnext(blank)

        for row_idx, row in enumerate(table.rows):
            is_header = (row_idx == 0)
            sz = (header_size_pt or size_pt) if is_header else size_pt
            bd = header_bold if is_header else False
            for cell in row.cells:
                for para in cell.paragraphs:
                    if para.runs:
                        for r in para.runs:
                            _set_run_font(r, ea_font=ea_font, ascii_font=ascii_font, size_pt=sz, bold=bd)
                    else:
                        r = para.add_run("")
                        _set_run_font(r, ea_font=ea_font, ascii_font=ascii_font, size_pt=sz, bold=bd)
                    para.alignment = _align(alignment)
                    cell_count += 1
        table_count += 1
        text = table.rows[0].cells[0].text[:30] if table.rows else "?"
        details.append(f"Table {table_count}: {text}")
    return OpResult(True,
                    f"Tables: {ea_font}/{ascii_font} {size_pt}pt {alignment}, "
                    f"header_bold={header_bold}. {table_count} tables, {cell_count} cells",
                    affected_count=table_count, details=details)


@register("format_captions")
def format_captions(doc: Document,
                    caption_type: str = "table",
                    ea_font: str = "宋体",
                    ascii_font: str = "Times New Roman",
                    size_pt: float = 10.5,
                    alignment: str = "center",
                    line_spacing_pt: float | None = None,
                    line_spacing_rule: str = "auto",
                    space_before_pt: float | None = None,
                    space_after_pt: float | None = None) -> OpResult:
    import re
    if caption_type == "table":
        pattern = re.compile(r"^表\s*[0-9]")
    elif caption_type == "figure":
        pattern = re.compile(r"^图\s*[0-9]")
    else:
        return OpResult(False, f"Unknown caption type: {caption_type}")
    count = 0
    details = []
    for para in doc.paragraphs:
        if pattern.match(para.text.strip()):
            set_font(para, ea_font=ea_font, ascii_font=ascii_font, size_pt=size_pt)
            set_alignment(para, alignment)
            if line_spacing_pt:
                set_line_spacing(para, line_spacing_pt, line_spacing_rule)
            if space_before_pt is not None or space_after_pt is not None:
                pPr = para._element.get_or_add_pPr()
                spacing_el = pPr.find(qn("w:spacing"))
                if spacing_el is None:
                    spacing_el = OxmlElement("w:spacing")
                    pPr.append(spacing_el)
                if space_before_pt is not None:
                    spacing_el.set(qn("w:before"), str(int(space_before_pt * 20)))
                if space_after_pt is not None:
                    spacing_el.set(qn("w:after"), str(int(space_after_pt * 20)))
            count += 1
            details.append(para.text[:40])
    return OpResult(True,
                    f"Captions ({caption_type}): {ea_font}/{ascii_font} {size_pt}pt {alignment}. "
                    f"{count} captions",
                    affected_count=count, details=details)


@register("format_table_borders")
def format_table_borders(doc: Document,
                         style: str = "three_line",
                         top_border_size: int = 12,
                         header_bottom_size: int = 8,
                         bottom_border_size: int = 12,
                         data_border_size: int = 0,
                         sum_border_before: int | None = None) -> OpResult:
    from docx.oxml import OxmlElement as _OE
    table_count = 0
    details = []
    for table in doc.tables:
        last_row_idx = len(table.rows) - 1
        for row_idx, row in enumerate(table.rows):
            is_header = (row_idx == 0)
            is_last = (row_idx == last_row_idx)
            for cell in row.cells:
                tc = cell._tc
                tcPr = tc.find(qn("w:tcPr"))
                tcBorders = _OE("w:tcBorders")
                if is_header and header_bottom_size > 0:
                    bottom = _OE("w:bottom")
                    bottom.set(qn("w:val"), "single")
                    bottom.set(qn("w:sz"), str(header_bottom_size))
                    bottom.set(qn("w:color"), "000000")
                    bottom.set(qn("w:space"), "0")
                    tcBorders.append(bottom)
                if is_header and top_border_size > 0:
                    top = _OE("w:top")
                    top.set(qn("w:val"), "single")
                    top.set(qn("w:sz"), str(top_border_size))
                    top.set(qn("w:color"), "000000")
                    top.set(qn("w:space"), "0")
                    tcBorders.append(top)
                if is_last and bottom_border_size > 0:
                    bottom_last = _OE("w:bottom")
                    bottom_last.set(qn("w:val"), "single")
                    bottom_last.set(qn("w:sz"), str(bottom_border_size))
                    bottom_last.set(qn("w:color"), "000000")
                    bottom_last.set(qn("w:space"), "0")
                    tcBorders.append(bottom_last)
                tcPr.append(tcBorders)
        table_count += 1
        details.append(f"Table {table_count}: {style}")
    return OpResult(True,
                    f"Table borders: style={style}, "
                    f"top={top_border_size} header_bottom={header_bottom_size} "
                    f"bottom={bottom_border_size}. {table_count} tables",
                    affected_count=table_count, details=details)
