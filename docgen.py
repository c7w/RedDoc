"""
Document generator: template-based approach.

Opens the reference .docx as a template, preserves ALL formatting
(fonts, sizes, spacing, page numbers, footnote restart-per-page, etc.),
and replaces only the variable content (period info, TOC entries, articles).

Template structure (from 送审稿):
  Para  0: "学习参考资料·第一议题"         (Heading 2)   ← keep
  Para  1: "(2026年第4期 总第109期)"       (Normal)      ← REPLACE period text
  Para  2: (empty)                          (Normal)      ← keep
  Para  3: "党委宣传部 编 ... 日期"         (Normal)      ← REPLACE date
  Para  4: "———————..."                     (toc 1)       ← keep
  Para  5: (empty)                          (toc 1)       ← keep
  Para  6: "目  录"                         (toc 1)       ← keep
  Para  7-12: TOC entries                   (toc 1)       ← REPLACE
  Para 13: (empty) [SECTION BREAK]          (toc 1)       ← keep
  Para 14: (empty) spacer                   (Normal Web)  ← keep
  Para 15-72: Articles                      (标题11/Normal) ← REPLACE
  Para 73: (empty) [SECTION BREAK]          (Normal)      ← keep
  Para 74+: trailing                                      ← keep
"""
import copy
import re
from datetime import date
from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import lxml.etree as etree

# Template file path
TEMPLATE_PATH = Path(__file__).parent / "【送审稿】第一议题学习参考资料（2026年第4期+总第109期).docx"

# TOC tab stop position (from reference: pos=7483 twips)
TOC_TAB_POS = 7483

# Font constants
FONT_TOC_EA = "宋体"
FONT_TOC_LATIN = "Times New Roman Regular"
FONT_ARTICLE_TITLE = "黑体"
FONT_BODY_EA = "宋体"
FONT_BODY_LATIN = "Times New Roman"
SIZE_ARTICLE_TITLE = Pt(15)
BODY_FIRST_INDENT = Cm(0.85)
PAGE_FOOTER_TEXTBOX_WIDTH_PT = 18.0

# Title line capacity: ~25 Chinese chars at 15pt within usable width 7483 twips
TITLE_MAX_DISPLAY_WIDTH = 25
_TITLE_BREAK_CHARS = set("，、；：。！？——…—")


def _char_display_width(ch: str) -> float:
    """Estimate character display width (Chinese=1, ASCII≈0.5)."""
    if "\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" or "\uff00" <= ch <= "\uffef":
        return 1.0
    return 0.5


def _display_width(text: str) -> float:
    return sum(_char_display_width(c) for c in text)


def smart_split_title(title: str, max_width: float = TITLE_MAX_DISPLAY_WIDTH) -> list[str]:
    """Split a long title into multiple lines at natural break points."""
    if _display_width(title) <= max_width:
        return [title]

    best_pos = None
    best_distance = float("inf")
    half = max_width / 2
    running_w = 0.0

    for i, ch in enumerate(title):
        running_w += _char_display_width(ch)
        if running_w > max_width:
            break
        if ch in _TITLE_BREAK_CHARS or ch == " ":
            dist = abs(running_w - half)
            if dist < best_distance:
                best_distance = dist
                best_pos = i + 1

    if best_pos is None:
        mid_w = 0.0
        for i, ch in enumerate(title):
            mid_w += _char_display_width(ch)
            if mid_w >= half:
                best_pos = i + 1
                break

    first = title[:best_pos].rstrip()
    rest = title[best_pos:].lstrip()
    if not rest:
        return [first]
    return [first] + smart_split_title(rest, max_width)


def set_run_font(run, ea_font=None, latin_font=None, size=None, bold=None):
    """Set font properties on a run, including East Asian font."""
    if size:
        run.font.size = size
    if bold is not None:
        run.font.bold = bold
    rpr = run._element.get_or_add_rPr()
    if ea_font or latin_font:
        rfonts = rpr.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
            rpr.insert(0, rfonts)
        if ea_font:
            rfonts.set(qn("w:eastAsia"), ea_font)
        if latin_font:
            rfonts.set(qn("w:ascii"), latin_font)
            rfonts.set(qn("w:hAnsi"), latin_font)


# ─────────────────────────────────────────────
# XML-level paragraph operations
# ─────────────────────────────────────────────

def _remove_paragraph(paragraph):
    """Remove a paragraph element from the document body."""
    p = paragraph._element
    p.getparent().remove(p)


def _insert_paragraph_after(doc, ref_paragraph, style_name=None):
    """
    Insert a new empty paragraph after ref_paragraph in the XML tree.
    Returns the new Paragraph object.
    """
    from docx.text.paragraph import Paragraph

    new_p = parse_xml(f'<w:p {nsdecls("w")}/>')
    ref_paragraph._element.addnext(new_p)

    new_para = Paragraph(new_p, doc)
    if style_name:
        new_para.style = doc.styles[style_name]
    return new_para


def _clear_paragraph_content(paragraph):
    """Remove all runs and content from a paragraph, keeping the paragraph element."""
    p = paragraph._element
    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    # Remove all child elements except pPr (paragraph properties)
    for child in list(p):
        if child.tag != qn("w:pPr"):
            p.remove(child)


# ─────────────────────────────────────────────
# Footnote handling
# ─────────────────────────────────────────────

def _get_footnotes_part(doc):
    """Get the footnotes XML part from the document."""
    for rel in doc.part.rels.values():
        if "footnote" in rel.reltype.lower():
            return rel.target_part
    return None


def _add_footnote_to_paragraph(paragraph, footnote_text, doc):
    """
    Add a footnote to the end of a paragraph.
    The template already has footnote numbering set to restart each page.
    Uses template style IDs: "14" (footnote reference char), "7" (footnote text para).
    """
    if not footnote_text:
        return

    footnotes_part = _get_footnotes_part(doc)
    if footnotes_part is None:
        print("  [WARN] No footnotes part in template")
        return

    footnotes_xml = etree.fromstring(footnotes_part.blob)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    # Find next footnote ID
    existing_ids = []
    for fn in footnotes_xml.findall(".//w:footnote", ns):
        fn_id = fn.get(qn("w:id"))
        if fn_id is not None:
            existing_ids.append(int(fn_id))
    next_id = max(existing_ids, default=-1) + 1

    # Create footnote element
    footnote_el = etree.SubElement(footnotes_xml, qn("w:footnote"))
    footnote_el.set(qn("w:id"), str(next_id))

    fn_para = etree.SubElement(footnote_el, qn("w:p"))
    fn_ppr = etree.SubElement(fn_para, qn("w:pPr"))
    # Use template style ID "7" (= "footnote text")
    fn_pstyle = etree.SubElement(fn_ppr, qn("w:pStyle"))
    fn_pstyle.set(qn("w:val"), "7")
    # Match template: line spacing 240 auto
    fn_spacing = etree.SubElement(fn_ppr, qn("w:spacing"))
    fn_spacing.set(qn("w:line"), "240")
    fn_spacing.set(qn("w:lineRule"), "auto")

    # Footnote ref mark inside the footnote
    # Template uses rStyle="14" with vertAlign="baseline" (not superscript in footnote area)
    fn_ref_run = etree.SubElement(fn_para, qn("w:r"))
    fn_ref_rpr = etree.SubElement(fn_ref_run, qn("w:rPr"))
    fn_ref_style = etree.SubElement(fn_ref_rpr, qn("w:rStyle"))
    fn_ref_style.set(qn("w:val"), "14")
    fn_vert = etree.SubElement(fn_ref_rpr, qn("w:vertAlign"))
    fn_vert.set(qn("w:val"), "baseline")
    etree.SubElement(fn_ref_run, qn("w:footnoteRef"))

    # Space after footnote number
    space_run = etree.SubElement(fn_para, qn("w:r"))
    space_t = etree.SubElement(space_run, qn("w:t"))
    space_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    space_t.text = " "

    # Footnote text content
    text_run = etree.SubElement(fn_para, qn("w:r"))
    text_t = etree.SubElement(text_run, qn("w:t"))
    text_t.text = footnote_text

    # Save back
    footnotes_part._blob = etree.tostring(
        footnotes_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )

    # Add footnote reference mark in the main paragraph
    # Template uses rStyle="14" and rFonts hint="eastAsia"
    run_el = etree.SubElement(paragraph._element, qn("w:r"))
    run_rpr = etree.SubElement(run_el, qn("w:rPr"))
    run_rstyle = etree.SubElement(run_rpr, qn("w:rStyle"))
    run_rstyle.set(qn("w:val"), "14")
    run_rfonts = etree.SubElement(run_rpr, qn("w:rFonts"))
    run_rfonts.set(qn("w:hint"), "eastAsia")
    run_lang = etree.SubElement(run_rpr, qn("w:lang"))
    run_lang.set(qn("w:val"), "en-US")
    run_lang.set(qn("w:eastAsia"), "zh-CN")
    fn_ref = etree.SubElement(run_el, qn("w:footnoteReference"))
    fn_ref.set(qn("w:id"), str(next_id))


def _clear_old_footnotes(doc):
    """Remove all user footnotes (keep only separator footnotes with type attribute)."""
    footnotes_part = _get_footnotes_part(doc)
    if not footnotes_part:
        return

    footnotes_xml = etree.fromstring(footnotes_part.blob)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}

    for fn in list(footnotes_xml.findall(".//w:footnote", ns)):
        fn_type = fn.get(qn("w:type"))
        # Keep ONLY the built-in separator and continuationSeparator footnotes
        if fn_type in ("separator", "continuationSeparator"):
            continue
        # Remove all user footnotes (no type attribute)
        footnotes_xml.remove(fn)

    footnotes_part._blob = etree.tostring(
        footnotes_xml, xml_declaration=True, encoding="UTF-8", standalone=True
    )


def _set_style_attr(style: str, key: str, value: str) -> str:
    """Update or append a CSS-like VML style attribute."""
    parts = []
    found = False
    for part in style.split(";"):
        part = part.strip()
        if not part:
            continue
        if ":" not in part:
            parts.append(part)
            continue
        attr_key, attr_val = [item.strip() for item in part.split(":", 1)]
        if attr_key == key:
            parts.append(f"{key}:{value}")
            found = True
        else:
            parts.append(f"{attr_key}:{attr_val}")
    if not found:
        parts.append(f"{key}:{value}")
    return ";".join(parts) + ";"


def _narrow_page_number_footer(doc):
    """
    Rewrite PAGE-field footers to use a narrow centered textbox like the
    expected Office-friendly document, while preserving existing text styling.
    """
    ns = {
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
        "v": "urn:schemas-microsoft-com:vml",
        "w10": "urn:schemas-microsoft-com:office:word",
        "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    }
    width_pt = PAGE_FOOTER_TEXTBOX_WIDTH_PT
    width_emu = str(int(width_pt * 12700))

    for rel in doc.part.rels.values():
        if "footer" not in rel.reltype.lower():
            continue
        footer_part = rel.target_part
        if b" PAGE " not in footer_part.blob:
            continue

        footer_xml = etree.fromstring(footer_part.blob)

        for extent in footer_xml.findall(".//wp:extent", ns):
            extent.set("cx", width_emu)

        for ext in footer_xml.findall(".//a:xfrm/a:ext", ns):
            ext.set("cx", width_emu)

        for position_h in footer_xml.findall(".//wp:anchor/wp:positionH", ns):
            position_h.set("relativeFrom", "margin")
            for child in list(position_h):
                position_h.remove(child)
            align = etree.SubElement(position_h, qn("wp:align"))
            align.text = "center"

        for body_pr in footer_xml.findall(".//wps:bodyPr", ns):
            body_pr.set("wrap", "square")

        for wrap in footer_xml.findall(".//w10:wrap", ns):
            wrap.set("anchorx", "margin")

        for shape in footer_xml.findall(".//v:shape", ns):
            style = shape.get("style", "")
            style = _set_style_attr(style, "width", f"{width_pt:g}pt")
            style = _set_style_attr(style, "mso-position-horizontal", "center")
            style = _set_style_attr(style, "mso-position-horizontal-relative", "margin")
            shape.set("style", style)

        footer_part._element = parse_xml(
            etree.tostring(
                footer_xml, xml_declaration=True, encoding="UTF-8", standalone=True
            )
        )


# ─────────────────────────────────────────────
# Last page table update
# ─────────────────────────────────────────────

def _update_last_page_table(doc, config: dict):
    """
    Update the 2x2 table on the last page with reviewer/editor info.
    Template table layout:
        [0,0]: 审核：XXX      [0,1]: 责任编辑：XXX
        [1,0]: 网址：XXX      [1,1]: 联系电话：XXX
    Preserves existing cell formatting, only replaces text content.
    """
    if not doc.tables:
        print("  [WARN] No tables found in document")
        return

    table = doc.tables[-1]  # last table in document

    cell_map = {
        (0, 0): ("审核：", config.get("reviewer", "")),
        (0, 1): ("责任编辑：", config.get("editors", "")),
        (1, 0): ("网址：", config.get("website", "")),
        (1, 1): ("联系电话：", config.get("phone", "")),
    }

    for (row_idx, col_idx), (label, value) in cell_map.items():
        if row_idx >= len(table.rows) or col_idx >= len(table.columns):
            continue
        cell = table.cell(row_idx, col_idx)
        for para in cell.paragraphs:
            # Preserve paragraph properties but replace text
            for run in para.runs:
                run.text = ""
            if para.runs:
                para.runs[0].text = label + value
            elif para.text or True:
                _clear_paragraph_content(para)
                run = para.add_run(label + value)

    print(f"  Updated last page table: reviewer={config.get('reviewer')}, editors={config.get('editors')}")


# ─────────────────────────────────────────────
# Main document generation
# ─────────────────────────────────────────────

def generate_document(
    articles_by_category: dict[str, list[dict]],
    start_date: date,
    end_date: date,
    output_path: str,
    preserve_order: bool = False,
    last_page_config: dict | None = None,
    period_number: str = "",
    total_period: str = "",
):
    """
    Generate the document by modifying the template.
    Preserves all formatting from the reference document.
    When preserve_order=True, articles maintain the order they were passed in
    (used by the web UI where user controls ordering).
    last_page_config: {reviewer, editors, website, phone} for the last page table.
    """
    template_path = str(TEMPLATE_PATH)
    print(f"Using template: {template_path}")
    doc = Document(template_path)

    # ── Build ordered article list ──
    all_articles = []
    for cat_name, articles in articles_by_category.items():
        for art in articles:
            all_articles.append((cat_name, art))
    if not preserve_order:
        all_articles.sort(key=lambda x: x[1].get("date", date.min))

    # ── Step 1: Update cover page text ──
    _update_cover(doc, start_date, end_date, period_number, total_period)

    # ── Step 2: Replace TOC entries ──
    _replace_toc_entries(doc, all_articles)

    # ── Step 3: Clear old footnotes ──
    _clear_old_footnotes(doc)

    # ── Step 4: Replace article content ──
    _replace_articles(doc, all_articles)

    # ── Step 5: Update last page table (reviewer, editors, etc.) ──
    if last_page_config:
        _update_last_page_table(doc, last_page_config)

    # ── Step 6: Narrow PAGE footer textbox for Office-compatible rendering ──
    _narrow_page_number_footer(doc)

    # ── Save ──
    doc.save(output_path)
    print(f"\nDocument saved to: {output_path}")


def _update_cover(doc, start_date: date, end_date: date,
                   period_number: str = "", total_period: str = ""):
    """Update period info (para 1) and editor date (para 3)."""
    # Para 1: period text — use period numbers if provided, otherwise date range
    p1 = doc.paragraphs[1]
    _clear_paragraph_content(p1)
    if period_number and total_period:
        period_text = f"（{start_date.year}年第{period_number}期 总第{total_period}期）"
    else:
        start_str = f"{start_date.month}月{start_date.day}日"
        end_str = f"{end_date.month}月{end_date.day}日"
        period_text = f"（{start_date.year}年 {start_str}—{end_str}）"
    run = p1.add_run(period_text)
    run.font.bold = True

    # Para 3: editor date
    p3 = doc.paragraphs[3]
    _clear_paragraph_content(p3)
    date_str = f"{end_date.year} 年 {end_date.month}月{end_date.day}日"
    run1 = p3.add_run("党委宣传部 编")
    set_run_font(run1, size=Pt(14), bold=True)
    run_sp1 = p3.add_run(" ")
    set_run_font(run_sp1, size=Pt(14), bold=True)
    run_sp2 = p3.add_run(" ")
    set_run_font(run_sp2, size=Pt(14), bold=True)
    run_sp3 = p3.add_run("                       ")
    run_sp3.font.bold = True
    run3 = p3.add_run(date_str)
    set_run_font(run3, size=Pt(14), bold=True)


def _make_toc_rpr_xml():
    """Create the common rPr XML fragment for TOC entry runs."""
    rpr = etree.Element(qn("w:rPr"))
    rfonts = etree.SubElement(rpr, qn("w:rFonts"))
    rfonts.set(qn("w:hint"), "default")
    rfonts.set(qn("w:ascii"), FONT_TOC_LATIN)
    rfonts.set(qn("w:hAnsi"), FONT_TOC_LATIN)
    rfonts.set(qn("w:eastAsia"), FONT_TOC_EA)
    rfonts.set(qn("w:cs"), FONT_TOC_LATIN)
    b = etree.SubElement(rpr, qn("w:b"))
    b.set(qn("w:val"), "0")
    bcs = etree.SubElement(rpr, qn("w:bCs"))
    bcs.set(qn("w:val"), "0")
    return rpr


def _replace_toc_entries(doc, all_articles):
    """
    Remove old TOC entries (paras 7-12) and insert new ones.
    Keep para 6 ("目 录") and para 13 (section break).
    Uses HYPERLINK + PAGEREF fields matching the reference template structure.
    """
    # Find the TOC entries: paragraphs between "目  录" and the section break
    toc_heading_idx = 6  # "目  录"

    # Remove old TOC entries (paras 7 through 12)
    paras_to_remove = []
    for i in range(7, len(doc.paragraphs)):
        p = doc.paragraphs[i]
        ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        has_sectpr = p._element.find(f'.//{{{ns_w}}}sectPr') is not None
        if has_sectpr:
            break
        paras_to_remove.append(p)

    for p in paras_to_remove:
        _remove_paragraph(p)

    # Insert new TOC entries after para 6 ("目  录")
    toc_heading = doc.paragraphs[toc_heading_idx]
    last_inserted = toc_heading

    for art_idx, (_cat, art) in enumerate(all_articles):
        title_text = art.get("title", "")
        bookmark_name = f"_Toc_Art_{art_idx}"

        new_para = _insert_paragraph_after(doc, last_inserted, "toc 1")
        p_el = new_para._element

        # Set tab stops (right-aligned dot leader)
        ppr = p_el.get_or_add_pPr()
        tabs = parse_xml(
            f'<w:tabs {nsdecls("w")}>'
            f'<w:tab w:val="right" w:leader="dot" w:pos="{TOC_TAB_POS}"/>'
            f'<w:tab w:val="clear" w:pos="7587"/>'
            f'</w:tabs>'
        )
        ppr.append(tabs)

        # Also add rPr to pPr (paragraph-level default run formatting)
        ppr_rpr = copy.deepcopy(_make_toc_rpr_xml())
        ppr.append(ppr_rpr)

        # ── HYPERLINK field begin ──
        r_hyp_begin = etree.SubElement(p_el, qn("w:r"))
        rpr1 = copy.deepcopy(_make_toc_rpr_xml())
        szcs1 = etree.SubElement(rpr1, qn("w:szCs"))
        szcs1.set(qn("w:val"), "32")
        r_hyp_begin.append(rpr1)
        fld_begin = etree.SubElement(r_hyp_begin, qn("w:fldChar"))
        fld_begin.set(qn("w:fldCharType"), "begin")

        # HYPERLINK instrText
        r_hyp_instr = etree.SubElement(p_el, qn("w:r"))
        rpr2 = copy.deepcopy(_make_toc_rpr_xml())
        szcs2 = etree.SubElement(rpr2, qn("w:szCs"))
        szcs2.set(qn("w:val"), "32")
        r_hyp_instr.append(rpr2)
        instr_text = etree.SubElement(r_hyp_instr, qn("w:instrText"))
        instr_text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        instr_text.text = f' HYPERLINK \\l {bookmark_name} '

        # HYPERLINK field separate
        r_hyp_sep = etree.SubElement(p_el, qn("w:r"))
        rpr3 = copy.deepcopy(_make_toc_rpr_xml())
        szcs3 = etree.SubElement(rpr3, qn("w:szCs"))
        szcs3.set(qn("w:val"), "32")
        r_hyp_sep.append(rpr3)
        fld_sep = etree.SubElement(r_hyp_sep, qn("w:fldChar"))
        fld_sep.set(qn("w:fldCharType"), "separate")

        # ── Title text run ──
        r_title = etree.SubElement(p_el, qn("w:r"))
        rpr_title = copy.deepcopy(_make_toc_rpr_xml())
        szcs_t = etree.SubElement(rpr_title, qn("w:szCs"))
        szcs_t.set(qn("w:val"), "24")
        lang_t = etree.SubElement(rpr_title, qn("w:lang"))
        lang_t.set(qn("w:val"), "en-US")
        lang_t.set(qn("w:eastAsia"), "zh-CN")
        lang_t.set(qn("w:bidi"), "ar-SA")
        r_title.append(rpr_title)
        t_el = etree.SubElement(r_title, qn("w:t"))
        t_el.text = title_text

        # ── Tab character ──
        r_tab = etree.SubElement(p_el, qn("w:r"))
        rpr_tab = copy.deepcopy(_make_toc_rpr_xml())
        r_tab.append(rpr_tab)
        etree.SubElement(r_tab, qn("w:tab"))

        # ── PAGEREF field begin ──
        r_pr_begin = etree.SubElement(p_el, qn("w:r"))
        rpr_prb = copy.deepcopy(_make_toc_rpr_xml())
        r_pr_begin.append(rpr_prb)
        fld_pr_begin = etree.SubElement(r_pr_begin, qn("w:fldChar"))
        fld_pr_begin.set(qn("w:fldCharType"), "begin")

        # PAGEREF instrText
        r_pr_instr = etree.SubElement(p_el, qn("w:r"))
        rpr_pri = copy.deepcopy(_make_toc_rpr_xml())
        r_pr_instr.append(rpr_pri)
        pr_instr = etree.SubElement(r_pr_instr, qn("w:instrText"))
        pr_instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        pr_instr.text = f' PAGEREF {bookmark_name} \\h '

        # PAGEREF field separate
        r_pr_sep = etree.SubElement(p_el, qn("w:r"))
        rpr_prs = copy.deepcopy(_make_toc_rpr_xml())
        r_pr_sep.append(rpr_prs)
        fld_pr_sep = etree.SubElement(r_pr_sep, qn("w:fldChar"))
        fld_pr_sep.set(qn("w:fldCharType"), "separate")

        # Page number placeholder text
        r_pg = etree.SubElement(p_el, qn("w:r"))
        rpr_pg = copy.deepcopy(_make_toc_rpr_xml())
        r_pg.append(rpr_pg)
        pg_t = etree.SubElement(r_pg, qn("w:t"))
        pg_t.text = "1"  # placeholder — updates when user presses Ctrl+A F9

        # PAGEREF field end
        r_pr_end = etree.SubElement(p_el, qn("w:r"))
        rpr_pre = copy.deepcopy(_make_toc_rpr_xml())
        r_pr_end.append(rpr_pre)
        fld_pr_end = etree.SubElement(r_pr_end, qn("w:fldChar"))
        fld_pr_end.set(qn("w:fldCharType"), "end")

        # ── HYPERLINK field end ──
        r_hyp_end = etree.SubElement(p_el, qn("w:r"))
        rpr_he = copy.deepcopy(_make_toc_rpr_xml())
        szcs_he = etree.SubElement(rpr_he, qn("w:szCs"))
        szcs_he.set(qn("w:val"), "32")
        r_hyp_end.append(rpr_he)
        fld_hyp_end = etree.SubElement(r_hyp_end, qn("w:fldChar"))
        fld_hyp_end.set(qn("w:fldCharType"), "end")

        last_inserted = new_para


def _replace_articles(doc, all_articles):
    """
    Remove old article content and insert new articles.

    Template article area: from the paragraph AFTER the first section break
    to the paragraph with the second section break.
    """
    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    # Find the first section break (end of TOC section)
    first_sect_break_idx = None
    for i, p in enumerate(doc.paragraphs):
        has_sectpr = p._element.find(f'.//{{{ns_w}}}sectPr') is not None
        if has_sectpr:
            first_sect_break_idx = i
            break

    if first_sect_break_idx is None:
        print("[ERROR] Could not find first section break")
        return

    # Find the second section break (end of content section)
    second_sect_break_idx = None
    for i, p in enumerate(doc.paragraphs):
        if i <= first_sect_break_idx:
            continue
        has_sectpr = p._element.find(f'.//{{{ns_w}}}sectPr') is not None
        if has_sectpr:
            second_sect_break_idx = i
            break

    # Remove all paragraphs between first and second section breaks
    # (exclusive of both break paragraphs)
    paras_to_remove = []
    start_rm = first_sect_break_idx + 1
    end_rm = second_sect_break_idx if second_sect_break_idx else len(doc.paragraphs)
    for i in range(start_rm, end_rm):
        paras_to_remove.append(doc.paragraphs[i])

    for p in paras_to_remove:
        _remove_paragraph(p)

    # Now insert new articles after the first section break paragraph
    sect_break_para = doc.paragraphs[first_sect_break_idx]
    last_inserted = sect_break_para

    # Add an initial empty spacer (Normal Web style, matching template)
    spacer = _insert_paragraph_after(doc, last_inserted)
    last_inserted = spacer

    # Track bookmark IDs (must be unique across the document)
    bookmark_id_counter = 100  # start high to avoid conflicts with template

    for art_idx, (_cat, art) in enumerate(all_articles):
        raw_title_lines = art.get("title_lines", [art.get("title", "")])
        title_lines = []
        for tl in raw_title_lines:
            title_lines.extend(smart_split_title(tl))
        body_paragraphs = art.get("body_paragraphs", [])
        footnote_text = art.get("footnote", "")
        bookmark_name = f"_Toc_Art_{art_idx}"

        # ── Page break before each article (except first) ──
        if art_idx > 0:
            break_para = _insert_paragraph_after(doc, last_inserted)
            run = break_para.add_run()
            run.add_break(WD_BREAK.PAGE)
            last_inserted = break_para

        # ── Article Title (标题11 style) ──
        title_para = _insert_paragraph_after(doc, last_inserted, "标题11")
        p_el = title_para._element

        # Add bookmark start (before title content)
        bm_start = etree.SubElement(p_el, qn("w:bookmarkStart"))
        bm_start.set(qn("w:id"), str(bookmark_id_counter))
        bm_start.set(qn("w:name"), bookmark_name)

        # Title lines joined with line breaks
        for i, line in enumerate(title_lines):
            if i > 0:
                run_br = title_para.add_run()
                set_run_font(
                    run_br,
                    ea_font=FONT_ARTICLE_TITLE,
                    latin_font=FONT_ARTICLE_TITLE,
                    size=SIZE_ARTICLE_TITLE,
                )
                run_br.add_break()
            run = title_para.add_run(line)
            set_run_font(
                run,
                ea_font=FONT_ARTICLE_TITLE,
                latin_font=FONT_ARTICLE_TITLE,
                size=SIZE_ARTICLE_TITLE,
            )

        # Add bookmark end (after title content, before footnote)
        bm_end = etree.SubElement(p_el, qn("w:bookmarkEnd"))
        bm_end.set(qn("w:id"), str(bookmark_id_counter))
        bookmark_id_counter += 1

        # Add footnote to the title
        if footnote_text:
            _add_footnote_to_paragraph(title_para, footnote_text, doc)

        last_inserted = title_para

        # ── Body paragraphs (Normal style, JUSTIFY) ──
        # Each paragraph is either a plain string (legacy) or a list of
        # rich-text segments: [{"text": str, "bold": bool}, ...]
        for para_data in body_paragraphs:
            body_para = _insert_paragraph_after(doc, last_inserted, "Normal")
            body_para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            body_para.paragraph_format.first_line_indent = BODY_FIRST_INDENT

            if isinstance(para_data, str):
                # Legacy plain-text format
                run = body_para.add_run(para_data)
                set_run_font(run, ea_font=FONT_BODY_EA, latin_font=FONT_BODY_LATIN)
            else:
                # Rich-text segments with bold info
                for seg in para_data:
                    run = body_para.add_run(seg["text"])
                    set_run_font(
                        run,
                        ea_font=FONT_BODY_EA,
                        latin_font=FONT_BODY_LATIN,
                        bold=seg.get("bold", False) or None,
                    )

            last_inserted = body_para
