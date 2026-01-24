#!/usr/bin/env python3
"""
Word to Markdown Converter

Converts .docx files to Markdown format with the following features:
- Multi-level bullet/numbered lists with proper indentation
- Code blocks detection (Courier New font)
- Simple tables (GFM format)
- Complex tables with merged cells (HTML format)
- Figure captions to image links
- Special symbol conversion
- Images and embedded objects (e.g., Visio) are skipped

Usage:
    python word2md.py <file.docx> [output.md]
"""

import sys
import re
from pathlib import Path
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn


# =============================================================================
# Configuration
# =============================================================================

# Special symbol mappings (font_name, char_code) -> text
SYMBOL_MAP = {
    # Wingdings arrows
    ("wingdings", "F0E0"): "->",  # Right arrow
    ("wingdings", "F0DF"): "<-",  # Left arrow
    ("wingdings", "F0E1"): "^",  # Up arrow
    ("wingdings", "F0E2"): "v",  # Down arrow
    # Symbol font - Greek lowercase
    ("symbol", "F061"): "α",  # alpha
    ("symbol", "F062"): "β",  # beta
    ("symbol", "F067"): "γ",  # gamma
    ("symbol", "F064"): "δ",  # delta
    ("symbol", "F071"): "θ",  # theta
    ("symbol", "F06C"): "λ",  # lambda
    ("symbol", "F06D"): "μ",  # mu
    ("symbol", "F070"): "π",  # pi
    ("symbol", "F073"): "σ",  # sigma
    ("symbol", "F077"): "ω",  # omega
    # Symbol font - Greek uppercase
    ("symbol", "F047"): "Γ",  # Gamma
    ("symbol", "F044"): "Δ",  # Delta
    ("symbol", "F051"): "Θ",  # Theta
    ("symbol", "F04C"): "Λ",  # Lambda
    ("symbol", "F050"): "Π",  # Pi
    ("symbol", "F053"): "Σ",  # Sigma
    ("symbol", "F046"): "Φ",  # Phi
    ("symbol", "F059"): "Ψ",  # Psi
    ("symbol", "F057"): "Ω",  # Omega
    # Symbol font - Common math operators
    ("symbol", "F0B1"): "±",  # plus-minus
    ("symbol", "F0B4"): "×",  # multiplication
    ("symbol", "F0B8"): "÷",  # division
    ("symbol", "F0A3"): "≤",  # less than or equal
    ("symbol", "F0B3"): "≥",  # greater than or equal
    ("symbol", "F0B9"): "≠",  # not equal
    ("symbol", "F0BB"): "≈",  # approximately equal
    ("symbol", "F0A5"): "∞",  # infinity
    ("symbol", "F0D6"): "√",  # square root
    ("symbol", "F0E5"): "∑",  # summation
    ("symbol", "F0F2"): "∫",  # integral
    ("symbol", "F0B6"): "∂",  # partial derivative
    ("symbol", "F0D1"): "∇",  # nabla/gradient
    ("symbol", "F0D7"): "·",  # middle dot (dot product)
}


# =============================================================================
# Text Extraction Helpers
# =============================================================================


def get_run_text(run, escape_fn=None):
    """Extract raw text from a run element: text, line breaks and special symbols."""
    parts = []
    for elem in run.iter():
        if elem.tag == qn("w:t") and elem.text:  # normal text
            parts.append(escape_fn(elem.text) if escape_fn else elem.text)
        elif elem.tag == qn("w:br"):  # soft line break (Shift+Enter)
            parts.append("<br>")
        elif elem.tag == qn("w:sym"):  # special symbol
            font = elem.get(qn("w:font"), "").lower()
            char = elem.get(qn("w:char"), "")
            text = SYMBOL_MAP.get((font, char), f"[sym:{font}:{char}]")
            parts.append(escape_fn(text) if escape_fn else text)
    return "".join(parts)


def get_run_format(run):
    """Extract text formatting from a run element."""
    format = {"bold": False, "italic": False, "strike": False}
    rPr = run.find(qn("w:rPr"))  # find run properties
    if rPr is None:
        return format

    for tag, key in [
        ("w:b", "bold"),
        ("w:i", "italic"),
        ("w:strike", "strike"),
    ]:  # check each format element
        elem = rPr.find(qn(tag))
        if elem is not None and elem.get(qn("w:val"), "true") != "false":
            format[key] = True

    return format


def apply_format(text, format, html=False):
    """Apply formatting to text (Markdown or HTML)."""
    if not text:
        return text

    if format["strike"]:
        text = f"<del>{text}</del>" if html else f"~~{text}~~"
    if format["bold"]:
        text = f"<strong>{text}</strong>" if html else f"**{text}**"
    if format["italic"]:
        text = f"<em>{text}</em>" if html else f"*{text}*"

    return text


def get_paragraph_text_with_format_xml(p_element):
    """Extract text with formatting from a <w:p> XML element."""
    result = []

    for child in p_element:
        if child.tag == qn("w:r"):
            text = get_run_text(child)
            if text:
                format = get_run_format(child)
                text = apply_format(text, format)
                result.append(text)

    return "".join(result)


def get_paragraph_style(paragraph):
    """Get the style name of a paragraph."""
    return paragraph.style.name if paragraph.style else None


def get_list_level(paragraph):
    """Extract list indentation level from paragraph. Returns None if not a list item."""
    pPr = paragraph._p.find(qn("w:pPr"))  # paragraph properties
    if pPr is None:
        return None

    numPr = pPr.find(qn("w:numPr"))  # numbering properties (only list items have this)
    if numPr is None:
        return None

    ilvl = numPr.find(qn("w:ilvl"))  # indent level
    if ilvl is None:
        return None

    return int(ilvl.get(qn("w:val")))


# =============================================================================
# Paragraph Detection
# =============================================================================


def is_code_paragraph(paragraph):
    """Check if entire paragraph uses Courier New font (code)."""
    runs = [r for r in paragraph.runs if r.text.strip()]
    if not runs:
        return False

    for run in runs:
        font_name = (run.font.name or "").lower()
        if "courier new" not in font_name:
            return False
    return True


def has_image(element):
    """Check if XML element contains an embedded image or OLE object."""
    return (
        element.find(".//" + qn("w:drawing")) is not None  # standard images
        or element.find(".//" + qn("w:pict")) is not None  # legacy VML images
        or element.find(".//" + qn("w:object")) is not None  # OLE objects
    )


# =============================================================================
# Paragraph Conversion
# =============================================================================


def convert_figure_caption(text):
    """Convert 'Figure N description' to markdown image link.

    Example: "Figure 1 Block diagram" -> "![Figure 1 Block diagram](images/Block_diagram.png)"
    """
    match = re.match(r"^(Figure\s+\d+)\s+(.+)$", text, re.IGNORECASE)
    if match:
        filename = match.group(2).replace(" ", "_") + ".png"
        return f"![{text}](images/{filename})"
    return None


def convert_paragraph_to_markdown(paragraph):
    """Convert a paragraph to markdown text.

    Handles different paragraph types in priority order:
    1. Figure caption -> image link
    2. Heading -> # marks
    3. List item -> - with indentation (all lists converted to unordered)
    4. Regular paragraph -> plain text
    """
    text = get_paragraph_text_with_format_xml(paragraph._p).strip()
    if not text:
        return ""

    style = get_paragraph_style(paragraph)
    level = get_list_level(paragraph)

    # Figure caption -> image link
    figure_md = convert_figure_caption(text)
    if figure_md:
        return figure_md

    # Heading: "Heading 1" -> "#", "Heading 2" -> "##", etc.
    if style and style.startswith("Heading"):
        try:
            h_level = int(style.replace("Heading ", "").replace("Heading", "1"))
            return "#" * h_level + " " + text
        except ValueError:
            pass  # fall through to regular paragraph if style name is unexpected

    # List item: level determines indentation (4 spaces per level)
    if level is not None:
        indent = "    " * level
        return f"{indent}- {text}"

    # Regular paragraph
    return text


# =============================================================================
# Table Conversion
# =============================================================================


def is_complex_table(table):
    """Check if table has complex content that requires HTML format.

    Complex cases (GFM cannot handle):
    1. Merged cells: rowspan (<w:vMerge>) or colspan (<w:gridSpan>)
    2. Nested tables: <w:tbl> inside a cell
    3. Images in cells: <w:drawing>, <w:pict>, or <w:object>
    """
    for row in table.rows:
        for cell in row.cells:
            tc = cell._tc

            # Case 1: Merged cells
            tcPr = tc.find(qn("w:tcPr"))
            if tcPr is not None:
                if tcPr.find(qn("w:vMerge")) is not None:  # vertical merge (rowspan)
                    return True
                gridSpan = tcPr.find(qn("w:gridSpan"))  # horizontal merge (colspan)
                if gridSpan is not None and int(gridSpan.get(qn("w:val"))) > 1:
                    return True

            # Case 2: Nested tables
            if tc.find(qn("w:tbl")) is not None:
                return True

            # Case 3: Images
            if has_image(tc):
                return True

    return False


def _html_escape(text):
    """Escape HTML special characters."""
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _html_cell_merge_props(tc):
    """Extract cell merge properties from XML."""
    tcPr = tc.find(qn("w:tcPr"))
    colspan = 1  # number of columns this cell spans (horizontal merge), default 1
    vmerge_restart = False  # this cell starts a vertical merge, default False
    vmerge_continue = False  # this cell continues a vertical merge, default False

    if tcPr is not None:
        # Horizontal merge: <w:gridSpan w:val="N"/> means cell spans N columns
        gridSpan = tcPr.find(qn("w:gridSpan"))
        if gridSpan is not None:
            colspan = int(gridSpan.get(qn("w:val")))

        # Vertical merge: <w:vMerge/> element indicates participation in rowspan
        vMerge = tcPr.find(qn("w:vMerge"))
        if vMerge is not None:
            vmerge_restart = vMerge.get(qn("w:val")) == "restart"
            vmerge_continue = not vmerge_restart

    return colspan, vmerge_restart, vmerge_continue


def _html_cell_content(tc):
    """Extract cell content: text with formatting, images, and nested tables."""
    contents = []

    for child in tc:  # iterate direct children of cell
        if child.tag == qn("w:p"):  # paragraph
            parts = []
            for elem in child:  # iterate direct children of paragraph
                if elem.tag == qn("w:r"):  # run element
                    if has_image(elem):
                        # Flush accumulated text, then add image placeholder
                        text = "".join(parts).strip()
                        if text:
                            contents.append(text)
                        parts.clear()
                        contents.append('<img src="PLACEHOLDER" alt="IMAGE">')
                    else:
                        # Normal run: extract text with formatting
                        text = get_run_text(elem, escape_fn=_html_escape)
                        if text:
                            fmt = get_run_format(elem)
                            text = apply_format(text, fmt, html=True)
                            parts.append(text)

            # Flush remaining text
            text = "".join(parts).strip()
            if text:
                contents.append(text)

        elif child.tag == qn("w:tbl"):  # nested table
            contents.append(_html_process_xml_table(child))

    return "<br>".join(contents)


def _html_find_tc_starts_at_column(tr, tgt_col):
    """Find the <w:tc> element that starts at given column index."""
    col = 0  # current column position
    for tc in tr.findall(qn("w:tc")):  # iterate all cells in the row
        if col == tgt_col:
            return tc  # return the cell if it starts at target column
        colspan, _, _ = _html_cell_merge_props(tc)
        col += colspan  # move to next cell
        if col > tgt_col:
            break  # return None if target is inside previous cell's colspan
    return None  # return None if target is out of range


def _html_calc_rowspan_map(tbl, num_cols):
    """Calculate rowspan for each vertically merged cell."""
    tr_elements = tbl.findall(qn("w:tr"))  # find all rows in the table
    rowspan_map = {}  # {(row_idx, col_idx): rowspan}

    for col_idx in range(num_cols):
        merge_start = None  # row index where current vertical merge starts
        for row_idx, tr in enumerate(tr_elements):
            tc = _html_find_tc_starts_at_column(tr, col_idx)
            if tc is None:  # column is inside colspan or out of range
                continue

            _, vmerge_restart, vmerge_continue = _html_cell_merge_props(tc)
            if vmerge_restart:  # start of vertical merge
                merge_start = row_idx
                rowspan_map[(row_idx, col_idx)] = 1
            elif vmerge_continue and merge_start is not None:
                rowspan_map[(merge_start, col_idx)] += 1
            else:  # not merged, reset merge start
                merge_start = None

    return rowspan_map


def _html_process_xml_table(tbl):
    """Convert raw <w:tbl> XML element to HTML. Supports nested tables."""
    tr_elements = tbl.findall(qn("w:tr"))  # find all rows in the table
    if not tr_elements:
        return ""

    # Count columns from first row (sum of colspans)
    num_cols = 0
    for tc in tr_elements[0].findall(qn("w:tc")):  # iterate all cells in the first row
        colspan, _, _ = _html_cell_merge_props(tc)
        num_cols += colspan

    rowspan_map = _html_calc_rowspan_map(tbl, num_cols)

    # Build HTML
    html = ["<table>"]
    for row_idx, tr in enumerate(tr_elements):
        html.append("<tr>")
        col_idx = 0

        for tc in tr.findall(qn("w:tc")):
            colspan, _, vmerge_continue = _html_cell_merge_props(tc)

            if vmerge_continue:  # skip continuation cells
                col_idx += colspan
                continue

            rowspan = rowspan_map.get((row_idx, col_idx), 1)  # default to 1
            attrs = []
            if rowspan > 1:
                attrs.append(f'rowspan="{rowspan}"')
            if colspan > 1:
                attrs.append(f'colspan="{colspan}"')

            tag = "th" if row_idx == 0 else "td"
            attr_str = (" " + " ".join(attrs)) if attrs else ""
            content = _html_cell_content(tc)

            html.append(f"<{tag}{attr_str}>{content}</{tag}>")
            col_idx += colspan

        html.append("</tr>")

    html.append("</table>")
    return "".join(html)


def convert_table_to_html(table):
    """Convert python-docx Table to HTML."""
    return _html_process_xml_table(table._tbl)


def _gfm_cell_text_with_format(cell):
    """Extract cell text with format."""
    paragraphs = []
    for p in cell._tc.findall(qn("w:p")):  # iterate all paragraphs in cell
        text = get_paragraph_text_with_format_xml(p)
        if text:
            paragraphs.append(text)
    # Join paragraphs with <br>, escape pipe character for GFM
    return "<br>".join(paragraphs).replace("|", "\\|").strip()


def convert_table_to_gfm(table):
    """Convert simple table to GFM markdown format."""
    rows = []
    for row in table.rows:
        cells = [_gfm_cell_text_with_format(cell) for cell in row.cells]
        rows.append("| " + " | ".join(cells) + " |")  # | Data1 | Data2 |

    if not rows:
        return ""

    # GFM requires separator row after header: | --- | --- |
    num_cols = len(table.rows[0].cells)
    separator = "| " + " | ".join(["---"] * num_cols) + " |"
    return "\n".join([rows[0], separator] + rows[1:])


def convert_table(table):
    """Convert table to markdown (HTML for complex tables, GFM for simple ones)."""
    if is_complex_table(table):
        return convert_table_to_html(table)
    return convert_table_to_gfm(table)


# =============================================================================
# Document Iteration
# =============================================================================


def iter_block_items(document):
    """Iterate through document body items (paragraphs and tables) in order."""
    for child in document._body._body:  # iterate raw XML elements
        if child.tag == qn("w:p"):  # paragraph element
            yield Paragraph(child, document._body)
        elif child.tag == qn("w:tbl"):  # table element
            yield Table(child, document._body)


# =============================================================================
# Main Conversion Logic
# =============================================================================


def convert_document(docx_path, output_path=None):
    """Convert a Word document to Markdown."""
    doc = Document(docx_path)
    output_path = output_path or Path(docx_path).with_suffix(".md")

    md_lines = []  # output lines
    code_block = []  # buffer for consecutive code lines

    def flush_code_block():
        """Output accumulated code lines as a fenced code block."""
        nonlocal code_block
        if not code_block:
            return
        md_lines.extend(["", "```"] + code_block + ["```", ""])
        code_block = []

    for item in iter_block_items(doc):
        if isinstance(item, Paragraph):
            # Images and embedded objects (Visio) -> placeholder
            if has_image(item._p):
                flush_code_block()
                md_lines.extend(["![IMAGE](PLACEHOLDER)", ""])
                continue

            # Code block (Courier New font)
            if is_code_paragraph(item):
                code_block.append(item.text)
                continue

            # Empty line inside code block - preserve it
            if not item.text.strip() and code_block:
                code_block.append("")
                continue

            # Normal paragraph
            flush_code_block()
            md_text = convert_paragraph_to_markdown(item)
            if md_text:
                md_lines.extend([md_text, ""])

        elif isinstance(item, Table):
            flush_code_block()
            if md_lines and md_lines[-1]:  # Ensure blank line before table
                md_lines.append("")
            md_lines.extend([convert_table(item), ""])

    flush_code_block()  # Handle document ending with code block

    # Clean up: Join lines and collapse excessive blank lines
    content = "\n".join(md_lines)
    content = re.sub(r"\n{3,}", "\n\n", content)

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(content)

    print(f"Converted: {docx_path} -> {output_path}")
    return output_path


# =============================================================================
# Entry Point
# =============================================================================


def main():
    if len(sys.argv) < 2:
        print("Usage: python word2md.py <file.docx> [output.md]")
        sys.exit(1)

    convert_document(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)


if __name__ == "__main__":
    main()
