---
name: docx-formatter
description: Format Word documents by extracting format specs from a template, then applying them to other documents. The AI reads the template's natural language formatting instructions to enrich the spec.
---

# DOCX Formatter

Format Word documents with fonts, headings, line spacing, tables and more — by learning formatting rules from a template.

## Installation

For AI agent users (Claude Code, Cline, Codex, Cursor, etc.):

```bash
npx skills add https://github.com/<your-repo>/docx-formatter --skill docx-formatter
```

Or clone and use directly:

```bash
git clone <repo-url>
cd docx-formatter
pip install python-docx
```

## Usage

### Step 1: Analyze template

Extract XML-level formatting info from a template `.docx`.

```bash
python scripts/analyze.py <template.docx> <spec.json>
```

### Step 2: Review spec and override (rarely needed)

The `analyze.py` script now reads both XML formatting AND natural language text in the template. It automatically detects patterns like "黑体三号", "空一行", "三线表", "表中文字：宋体五号" and fills in the spec accordingly.

**You should only manually modify spec.json when ALL of these are true:**

1. **Template has no readable Chinese/English text** — purely visual formatting
2. **analyze.py outputs null for key fields** — e.g. `font_east_asia: null` even for body text
3. **Template mentions a format that neither XML nor NL parser can handle** — rare edge cases

**In 90% of cases, you can go directly from Step 1 to Step 3 without any manual edits.**

### Step 3: Apply formatting

```bash
python scripts/apply.py <spec.json> <content.docx> <output.docx>
```

## Scripts

| Script | Purpose |
|--------|---------|
| `scripts/analyze.py` | Extract XML + NL format info from template → `spec.json` |
| `scripts/primitives.py` | Atomic & compound document operations library |
| `scripts/apply.py` | Read `spec.json` and apply formatting to content doc |

## spec.json Schema

```json
{
  "doc_defaults": { "font_east_asia": "宋体", "font_ascii": "Times New Roman", "font_size_pt": 12.0 },
  "page_margins": { "margin_top_mm": 25.4, "margin_bottom_mm": 25.4, "margin_left_mm": 31.7, "margin_right_mm": 25.4 },
  "formats": {
    "body_text":     { "font_east_asia": "宋体", "font_ascii": "Times New Roman", "font_size_pt": 12.0,
                       "alignment": "justify", "line_spacing_pt": 20.0, "line_spacing_rule": "exact",
                       "first_line_indent_pt": 24.0 },
    "heading_1":     { "font_east_asia": "黑体", "font_size_pt": 16.0, "alignment": "center" },
    "heading_2":     { "font_east_asia": "黑体", "font_size_pt": 15.0, "alignment": "left" },
    "heading_3":     { "font_east_asia": "楷体_GB2312", "font_size_pt": 14.0, "alignment": "left" },
    "tables":        { "font_east_asia": "宋体", "font_ascii": "Times New Roman", "font_size_pt": 10.5,
                       "alignment": "center", "header_bold": true },
    "table_borders": { "style": "three_line", "top_border_size": 12, "header_bottom_size": 8, "bottom_border_size": 12 },
    "table_caption": { "font_east_asia": "宋体", "font_size_pt": 10.5, "alignment": "center" },
    "figure_caption":{ "font_east_asia": "宋体", "font_size_pt": 10.5, "alignment": "center" },
    "blank_lines":   { "heading_1_before": 1, "heading_1_after": 1, "heading_2_before": 0, "heading_2_after": 0,
                       "heading_3_before": 0, "heading_3_after": 0, "line_spacing_pt": 20.0 }
  }
}
```

## Apply Execution Order

```
doc_defaults → page_margins → headings → paragraph_spacing → blank_lines → tables → table_borders → body_text → table_caption → figure_caption
```

## For Developers: Adding a New Feature

1. **Research** — Understand the feature's full scope and variations
2. **Extend `analyze.py`** — Add XML-level extraction + NL parsing
3. **Add primitive(s)** — In `primitives.py` with `@register("name")` decorator, returning `OpResult`
4. **Wire into `apply.py`** — Read from spec and call the primitive (no hardcoded defaults)
5. **Create test case** — Under `test-{n+1}-{feature}/` with template, content, output, spec
6. **Cover variations** — Test at least 2 variants
7. **Update this SKILL.md** — spec schema, primitives table, execution order

## Requirements

- Python 3.7+
- `python-docx` (`pip install python-docx`)
