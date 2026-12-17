"""Build design-matched Word deliverables (.docx) from the sanitized showcase HTML pages.

Outputs in exports/:
  - etl-sqlmi-complete.docx      (Cover + Overview + 14 Presentation Slides + Full Workflow Guide)
  - etl-sqlmi-presentation.docx  (Landscape 16:9 presentation companion for all 14 slides)
"""
from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
EXPORTS_DIR = ROOT / "exports"
ASSET_DIR = ROOT / ".export_tmp"

# Website Light Mode body palette + Dark Mode banner/code surfaces
INK = RGBColor(0x0F, 0x17, 0x2A)
INK_MUTED = RGBColor(0x47, 0x55, 0x69)
INK_DIM = RGBColor(0x64, 0x74, 0x8B)
WHITE = RGBColor(0xF1, 0xF5, 0xF9)
CODE_FG = RGBColor(0xE2, 0xE8, 0xF0)
CYAN_DARK = RGBColor(0x02, 0x84, 0xC7)
CYAN_LIGHT = RGBColor(0x38, 0xBD, 0xF8)
GREEN = RGBColor(0x05, 0x96, 0x69)
AMBER = RGBColor(0xD9, 0x77, 0x06)
RED = RGBColor(0xDC, 0x26, 0x26)
PURPLE = RGBColor(0x7C, 0x3A, 0xED)

HEX_DARK_BANNER = "0D1526"
HEX_CODE_BG = "0F172A"
HEX_CODE_HDR = "1E293B"
HEX_SURFACE = "F8FAFC"
HEX_SURFACE_2 = "F1F5F9"
HEX_BORDER = "CBD5E1"
HEX_CALLOUT_BLUE = "E0F2FE"
HEX_CALLOUT_GREEN = "ECFDF5"
HEX_CALLOUT_AMBER = "FEF3C7"


@dataclass
class Node:
    tag: str
    attrs: dict[str, str] = field(default_factory=dict)
    children: list[Node | str] = field(default_factory=list)

    @property
    def classes(self) -> set[str]:
        return set((self.attrs.get("class") or "").split())

    def has_class(self, name: str) -> bool:
        return name in self.classes

    def find_all(self, *, tag: str | None = None, cls: str | None = None) -> list[Node]:
        out: list[Node] = []
        for child in self.children:
            if isinstance(child, Node):
                if (tag is None or child.tag == tag) and (cls is None or child.has_class(cls)):
                    out.append(child)
                out.extend(child.find_all(tag=tag, cls=cls))
        return out

    def find(self, *, tag: str | None = None, cls: str | None = None) -> Node | None:
        matches = self.find_all(tag=tag, cls=cls)
        return matches[0] if matches else None

    def text(self, *, preserve_ws: bool = False) -> str:
        parts: list[str] = []
        for child in self.children:
            if isinstance(child, str):
                parts.append(child)
            elif child.tag == "br":
                parts.append("\n")
            else:
                parts.append(child.text(preserve_ws=preserve_ws))
        raw = "".join(parts)
        if preserve_ws:
            return raw.strip("\r\n")
        return re.sub(r"\s+", " ", raw).strip()


class _DOMBuilder(HTMLParser):
    VOID_TAGS = {"meta", "link", "br", "hr", "img", "input"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.root = Node("document")
        self.stack: list[Node] = [self.root]
        self._skip_depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag in ("script", "style", "svg"):
            self._skip_depth += 1
            if tag == "svg":
                node = Node("svg", {k: (v or "") for k, v in attrs})
                self.stack[-1].children.append(node)
            return
        if self._skip_depth > 0:
            return
        node = Node(tag, {k: (v or "") for k, v in attrs})
        self.stack[-1].children.append(node)
        if tag not in self.VOID_TAGS:
            self.stack.append(node)

    def handle_endtag(self, tag: str) -> None:
        if tag in ("script", "style", "svg"):
            if self._skip_depth > 0:
                self._skip_depth -= 1
            return
        if self._skip_depth > 0:
            return
        for idx in range(len(self.stack) - 1, 0, -1):
            if self.stack[idx].tag == tag:
                del self.stack[idx:]
                break

    def handle_data(self, data: str) -> None:
        if self._skip_depth == 0 and data:
            self.stack[-1].children.append(data)


def parse_html(path: Path) -> tuple[Node, str]:
    raw = path.read_text(encoding="utf-8")
    builder = _DOMBuilder()
    builder.feed(raw)
    return builder.root, raw


def extract_notes(raw_html: str) -> list[str]:
    m = re.search(r"const\s+NOTES\s*=\s*(\[[\s\S]*?\]);", raw_html)
    if not m:
        return []
    return json.loads(m.group(1))


# ---------- XML & Styling Helpers ----------

def _set_cell_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(old)
    tc_pr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def _set_cell_margins(cell, top: int = 100, bottom: int = 100, left: int = 140, right: int = 140) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:tcMar")):
        tc_pr.remove(old)
    tc_pr.append(parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        f'<w:top w:w="{top}" w:type="dxa"/>'
        f'<w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'<w:left w:w="{left}" w:type="dxa"/>'
        f'<w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tcMar>'
    ))


def _set_cell_borders(cell, *, top: str | None = None, bottom: str | None = None,
                      left: str | None = None, right: str | None = None,
                      sz: int = 4, left_sz: int | None = None) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    for old in tc_pr.findall(qn("w:tcBorders")):
        tc_pr.remove(old)
    parts = []
    for side, color in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        width = left_sz if (side == "left" and left_sz is not None) else sz
        if color:
            parts.append(f'<w:{side} w:val="single" w:sz="{width}" w:space="0" w:color="{color}"/>')
        else:
            parts.append(f'<w:{side} w:val="none"/>')
    tc_pr.append(parse_xml(f'<w:tcBorders {nsdecls("w")}>{"".join(parts)}</w:tcBorders>'))


def _set_row_cant_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:cantSplit")) is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def _set_row_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    if tr_pr.find(qn("w:tblHeader")) is None:
        tr_pr.append(OxmlElement("w:tblHeader"))


def _set_table_col_widths(table, widths: list[Inches]) -> None:
    table.autofit = False
    for row in table.rows:
        for idx, width in enumerate(widths):
            if idx < len(row.cells):
                row.cells[idx].width = width


def _add_page_number_fields(paragraph) -> None:
    for part in ("PAGE", "NUMPAGES"):
        if part == "PAGE":
            r = paragraph.add_run("Page ")
            r.font.size = Pt(8.5)
            r.font.color.rgb = INK_DIM
        else:
            r = paragraph.add_run(" of ")
            r.font.size = Pt(8.5)
            r.font.color.rgb = INK_DIM
        fld = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="{part}"/>')
        paragraph._p.append(fld)


def _configure_document(doc: Document, *, landscape: bool) -> float:
    section = doc.sections[0]
    if landscape:
        section.page_width = Inches(13.333)
        section.page_height = Inches(7.5)
        margin = 0.55
    else:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11.0)
        margin = 0.65
    section.top_margin = Inches(margin)
    section.bottom_margin = Inches(margin)
    section.left_margin = Inches(margin)
    section.right_margin = Inches(margin)
    section.different_first_page_header_footer = True

    normal = doc.styles["Normal"]
    normal.font.name = "Segoe UI"
    normal.font.size = Pt(10)
    normal.font.color.rgb = INK

    for level, size, color in ((1, 17, INK), (2, 13.5, CYAN_DARK), (3, 11.5, INK)):
        style = doc.styles[f"Heading {level}"]
        style.font.name = "Segoe UI"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = color

    hdr = section.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hdr.add_run("etl-sqlmi-framework  |  Architecture & Workflow Reference")
    hr.font.size = Pt(8.5)
    hr.font.color.rgb = INK_DIM

    ftr = section.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fr = ftr.add_run("Sanitized Technical Reference  ·  ")
    fr.font.size = Pt(8.5)
    fr.font.color.rgb = INK_DIM
    _add_page_number_fields(ftr)

    return float(section.page_width.inches - section.left_margin.inches - section.right_margin.inches)


# ---------- Rich Inline & Block Renderers ----------

def _badge_color(node: Node) -> RGBColor:
    if node.has_class("badge-green"):
        return GREEN
    if node.has_class("badge-amber"):
        return AMBER
    if node.has_class("badge-red"):
        return RED
    if node.has_class("badge-purple"):
        return PURPLE
    return CYAN_DARK


def _emit_inline(paragraph, node_or_str: Node | str, *, bold: bool = False,
                 code: bool = False, color: RGBColor | None = None, size: float = 9.5) -> None:
    if isinstance(node_or_str, str):
        text = re.sub(r"\s+", " ", node_or_str)
        if not text:
            return
        if not paragraph.runs and text == " ":
            return
        r = paragraph.add_run(text)
        r.bold = bold
        r.font.size = Pt(size)
        if code:
            r.font.name = "Consolas"
            r.font.color.rgb = color or CYAN_DARK
        else:
            r.font.name = "Segoe UI"
            r.font.color.rgb = color or INK
        return

    tag = node_or_str.tag
    if tag == "br":
        paragraph.add_run().add_break()
        return
    if tag == "a" and node_or_str.has_class("card-link"):
        return
    is_badge = node_or_str.has_class("badge")
    next_bold = bold or tag in ("strong", "b") or is_badge
    next_code = code or tag == "code"
    next_color = _badge_color(node_or_str) if is_badge else color
    if is_badge:
        r = paragraph.add_run(" [" + node_or_str.text() + "]")
        r.bold = True
        r.font.name = "Consolas"
        r.font.size = Pt(max(size - 1.0, 8.0))
        r.font.color.rgb = next_color
        return
    for child in node_or_str.children:
        _emit_inline(paragraph, child, bold=next_bold, code=next_code, color=next_color, size=size)


def add_banner(doc: Document, width_in: float, *, eyebrow: str, title: str,
               subtitle: str = "", pill: str = "") -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    _set_table_col_widths(tbl, [Inches(width_in)])
    _set_row_cant_split(tbl.rows[0])
    _set_cell_shading(cell, HEX_DARK_BANNER)
    _set_cell_margins(cell, top=140, bottom=140, left=180, right=180)
    _set_cell_borders(cell, top="1E293B", bottom="38BDF8", left="38BDF8", right="1E293B", sz=6, left_sz=24)

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    top_text = eyebrow.upper()
    if pill:
        top_text = f"{top_text}   |   {pill}"
    r_eye = p.add_run(top_text)
    r_eye.bold = True
    r_eye.font.name = "Consolas"
    r_eye.font.size = Pt(8.5)
    r_eye.font.color.rgb = CYAN_LIGHT

    p2 = cell.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(2 if subtitle else 0)
    p2.paragraph_format.keep_with_next = True
    r_title = p2.add_run(title)
    r_title.bold = True
    r_title.font.name = "Segoe UI"
    r_title.font.size = Pt(13)
    r_title.font.color.rgb = WHITE

    if subtitle:
        p3 = cell.add_paragraph()
        p3.paragraph_format.space_before = Pt(0)
        p3.paragraph_format.space_after = Pt(0)
        p3.paragraph_format.keep_with_next = True
        r_sub = p3.add_run(subtitle)
        r_sub.font.name = "Segoe UI"
        r_sub.font.size = Pt(9.5)
        r_sub.font.color.rgb = RGBColor(0x94, 0xA3, 0xB8)


def add_code_block(doc: Document, width_in: float, code_text: str, *, caption: str = "") -> None:
    rows = 2 if caption else 1
    tbl = doc.add_table(rows=rows, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_col_widths(tbl, [Inches(width_in)])
    idx = 0
    if caption:
        hdr = tbl.cell(0, 0)
        _set_row_cant_split(tbl.rows[0])
        _set_cell_shading(hdr, HEX_CODE_HDR)
        _set_cell_margins(hdr, top=70, bottom=70, left=140, right=140)
        _set_cell_borders(hdr, top="334155", bottom="334155", left="38BDF8", right="334155", sz=4, left_sz=18)
        hp = hdr.paragraphs[0]
        hp.paragraph_format.space_before = Pt(0)
        hp.paragraph_format.space_after = Pt(0)
        hp.paragraph_format.keep_with_next = True
        hr = hp.add_run(caption)
        hr.bold = True
        hr.font.name = "Segoe UI"
        hr.font.size = Pt(8.5)
        hr.font.color.rgb = CYAN_LIGHT
        idx = 1

    cell = tbl.cell(idx, 0)
    _set_row_cant_split(tbl.rows[idx])
    _set_cell_shading(cell, HEX_CODE_BG)
    _set_cell_margins(cell, top=100, bottom=100, left=140, right=140)
    _set_cell_borders(cell, top="334155", bottom="334155", left="38BDF8", right="334155", sz=4, left_sz=18)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.12
    r = p.add_run(code_text)
    r.font.name = "Consolas"
    r.font.size = Pt(8.2)
    r.font.color.rgb = CODE_FG


def add_callout_box(doc: Document, width_in: float, *, title: str = "", body_node: Node | str,
                    accent_hex: str = "0284C7", fill_hex: str = HEX_CALLOUT_BLUE) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    _set_table_col_widths(tbl, [Inches(width_in)])
    _set_row_cant_split(tbl.rows[0])
    _set_cell_shading(cell, fill_hex)
    _set_cell_margins(cell, top=100, bottom=100, left=150, right=140)
    _set_cell_borders(cell, top=HEX_BORDER, bottom=HEX_BORDER, left=accent_hex, right=HEX_BORDER, sz=4, left_sz=24)

    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3 if title else 0)
    if title:
        rt = p.add_run(title)
        rt.bold = True
        rt.font.name = "Segoe UI"
        rt.font.size = Pt(9.5)
        rt.font.color.rgb = INK
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
    if isinstance(body_node, str):
        r = p.add_run(body_node)
        r.font.name = "Segoe UI"
        r.font.size = Pt(9.2)
        r.font.color.rgb = INK
    else:
        _emit_inline(p, body_node, size=9.2)


def add_html_table(doc: Document, width_in: float, table_node: Node) -> None:
    rows_nodes = table_node.find_all(tag="tr")
    if not rows_nodes:
        return
    ncols = max(len([c for c in r.children if isinstance(c, Node) and c.tag in ("th", "td")]) for r in rows_nodes)
    if ncols == 0:
        return
    tbl = doc.add_table(rows=len(rows_nodes), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_w = Inches(width_in / ncols)
    _set_table_col_widths(tbl, [col_w] * ncols)

    for r_idx, tr in enumerate(rows_nodes):
        row = tbl.rows[r_idx]
        _set_row_cant_split(row)
        cells_nodes = [c for c in tr.children if isinstance(c, Node) and c.tag in ("th", "td")]
        is_header = any(c.tag == "th" for c in cells_nodes)
        if is_header and r_idx == 0:
            _set_row_header(row)
        for c_idx, td in enumerate(cells_nodes):
            cell = row.cells[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            fill = HEX_DARK_BANNER if is_header else (HEX_SURFACE if r_idx % 2 == 1 else "FFFFFF")
            _set_cell_shading(cell, fill)
            _set_cell_margins(cell, top=75, bottom=75, left=100, right=100)
            _set_cell_borders(cell, top=HEX_BORDER, bottom=HEX_BORDER, left=HEX_BORDER, right=HEX_BORDER, sz=4)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            if is_header:
                rt = p.add_run(td.text())
                rt.bold = True
                rt.font.name = "Segoe UI"
                rt.font.size = Pt(8.8)
                rt.font.color.rgb = WHITE
            else:
                _emit_inline(p, td, size=8.8)


def add_picture_centered(doc: Document, image_path: Path, width_in: float, caption: str = "") -> None:
    if not image_path.exists():
        raise FileNotFoundError(f"Missing rendered asset: {image_path}")
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3 if caption else 8)
    p.paragraph_format.keep_with_next = bool(caption)
    p.add_run().add_picture(str(image_path), width=Inches(width_in))
    if caption:
        cp = doc.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(8)
        cr = cp.add_run(caption)
        cr.italic = True
        cr.font.name = "Segoe UI"
        cr.font.size = Pt(8.5)
        cr.font.color.rgb = INK_DIM


def add_spacer(doc: Document, pts: float = 6) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(pts)


def render_card_node(doc: Document, width_in: float, card: Node) -> None:
    title_node = card.find(cls="card-title") or card.find(tag="h3")
    if title_node is not None:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.keep_with_next = True
        _emit_inline(p, title_node, bold=True, size=10.5)

    for child in card.children:
        if not isinstance(child, Node):
            continue
        if child is title_node or child.has_class("card-title") or child.tag == "h3":
            continue
        if child.has_class("card-top"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.keep_with_next = True
            _emit_inline(p, child, bold=True, size=10.5)
        elif child.tag == "p":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            _emit_inline(p, child, size=9.5)
        elif child.tag in ("ul", "ol"):
            ordered = child.tag == "ol"
            items = [li for li in child.children if isinstance(li, Node) and li.tag == "li"]
            for idx, li in enumerate(items, 1):
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Inches(0.24)
                p.paragraph_format.first_line_indent = Inches(-0.16)
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(2)
                marker = f"{idx}. " if ordered else "\u2022 "
                rm = p.add_run(marker)
                rm.bold = True
                rm.font.name = "Segoe UI"
                rm.font.size = Pt(9.3)
                rm.font.color.rgb = CYAN_DARK
                _emit_inline(p, li, size=9.3)
        elif child.tag == "pre":
            add_code_block(doc, width_in, child.text(preserve_ws=True))
        elif child.tag == "table":
            add_html_table(doc, width_in, child)
        elif child.has_class("callout"):
            add_callout_box(doc, width_in, body_node=child)
        elif child.has_class("svg-box"):
            continue
        else:
            render_container_children(doc, width_in, child)


def render_container_children(doc: Document, width_in: float, container: Node) -> None:
    for child in container.children:
        if not isinstance(child, Node):
            continue
        if child.has_class("svg-box") or child.tag == "svg":
            continue
        if child.has_class("card") or child.has_class("info-box"):
            render_card_node(doc, width_in, child)
        elif child.tag == "table":
            add_html_table(doc, width_in, child)
        elif child.tag == "pre":
            add_code_block(doc, width_in, child.text(preserve_ws=True))
        elif child.tag == "details":
            summary = child.find(tag="summary")
            pre = child.find(tag="pre")
            cap = summary.text() if summary else "Code / Configuration"
            if pre:
                add_spacer(doc, 2)
                add_code_block(doc, width_in, pre.text(preserve_ws=True), caption=cap)
        elif child.has_class("callout"):
            fill = HEX_CALLOUT_GREEN if child.has_class("green") else (
                HEX_CALLOUT_AMBER if child.has_class("amber") else HEX_CALLOUT_BLUE
            )
            accent = "059669" if child.has_class("green") else (
                "D97706" if child.has_class("amber") else "0284C7"
            )
            add_spacer(doc, 2)
            add_callout_box(doc, width_in, body_node=child, accent_hex=accent, fill_hex=fill)
        elif child.tag in ("ul", "ol"):
            ordered = child.tag == "ol" or child.has_class("step-list")
            items = [li for li in child.children if isinstance(li, Node) and li.tag == "li"]
            for idx, li in enumerate(items, 1):
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Inches(0.25)
                p.paragraph_format.first_line_indent = Inches(-0.17)
                p.paragraph_format.space_before = Pt(2)
                p.paragraph_format.space_after = Pt(3)
                marker = f"{idx}. " if ordered else "\u2022 "
                rm = p.add_run(marker)
                rm.bold = True
                rm.font.name = "Segoe UI"
                rm.font.size = Pt(9.5)
                rm.font.color.rgb = CYAN_DARK
                _emit_inline(p, li, size=9.5)
        elif child.tag == "p":
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(4)
            _emit_inline(p, child, size=9.5)
        elif child.tag in ("h1", "h2", "h3"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.keep_with_next = True
            _emit_inline(p, child, bold=True, size=11.0)
        elif child.has_class("grid-4"):
            kpis = child.find_all(cls="kpi")
            if kpis:
                add_kpi_grid(doc, width_in, kpis)
        else:
            render_container_children(doc, width_in, child)


def add_kpi_grid(doc: Document, width_in: float, kpis: list[Node]) -> None:
    tbl = doc.add_table(rows=1, cols=len(kpis))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_col_widths(tbl, [Inches(width_in / len(kpis))] * len(kpis))
    _set_row_cant_split(tbl.rows[0])
    for idx, kpi in enumerate(kpis):
        cell = tbl.cell(0, idx)
        _set_cell_shading(cell, HEX_SURFACE)
        _set_cell_margins(cell, top=90, bottom=90, left=100, right=100)
        _set_cell_borders(cell, top="0284C7", bottom=HEX_BORDER, left=HEX_BORDER, right=HEX_BORDER, sz=4)
        val = kpi.find(cls="kpi-val")
        lbl = kpi.find(cls="kpi-lbl")
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        rv = p.add_run(val.text() if val else "")
        rv.bold = True
        rv.font.name = "Segoe UI"
        rv.font.size = Pt(13)
        rv.font.color.rgb = CYAN_DARK
        if lbl:
            pl = cell.add_paragraph()
            pl.paragraph_format.space_before = Pt(0)
            pl.paragraph_format.space_after = Pt(0)
            _emit_inline(pl, lbl, size=8.5)


# ---------- Asset Resolution ----------

def resolve_assets() -> dict[str, Path | list[Path]]:
    if not ASSET_DIR.exists():
        raise FileNotFoundError(
            f"Asset directory {ASSET_DIR} does not exist. Run scripts/render_assets.py first."
        )
    svgs_dir = ASSET_DIR / "svgs"
    slides_dir = ASSET_DIR / "slides"
    manifest_path = ASSET_DIR / "manifest.json"
    if manifest_path.exists():
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        svg_paths = [Path(item["path"]) for item in manifest.get("svgs", [])]
        slide_paths = [Path(item["path"]) for item in manifest.get("slides", [])]
    else:
        svg_paths = sorted(svgs_dir.glob("*.png")) if svgs_dir.exists() else []
        slide_paths = sorted(slides_dir.glob("slide_*.png")) if slides_dir.exists() else []

    if len(slide_paths) != 14:
        raise FileNotFoundError(
            f"Expected 14 slide PNGs in {slides_dir}, found {len(slide_paths)}: {[p.name for p in slide_paths]}"
        )

    index_svgs = [p for p in svg_paths if p.name.startswith("index_")]
    pres_svgs = sorted(
        [p for p in svg_paths if p.name.startswith("presentation_")],
        key=lambda p: int(re.findall(r"\d+", p.stem)[-1]),
    )
    wf_svgs = sorted(
        [p for p in svg_paths if p.name.startswith("workflows_")],
        key=lambda p: int(re.findall(r"\d+", p.stem)[-1]),
    )
    if len(index_svgs) != 1 or len(pres_svgs) != 6 or len(wf_svgs) != 6:
        raise FileNotFoundError(
            f"Expected 1 index SVG, 6 presentation SVGs, 6 workflows SVGs in {svgs_dir}; "
            f"got index={len(index_svgs)}, pres={len(pres_svgs)}, wf={len(wf_svgs)}"
        )
    for p in [*slide_paths, *index_svgs, *pres_svgs, *wf_svgs]:
        if not p.exists():
            raise FileNotFoundError(f"Manifest references missing file: {p}")

    return {
        "slides": slide_paths,
        "index_svg": index_svgs[0],
        "pres_svgs": pres_svgs,
        "wf_svgs": wf_svgs,
    }


# ---------- Document Builders ----------

def _add_cover_page(doc: Document, width_in: float, title: str, subtitle: str, badge: str) -> None:
    add_spacer(doc, 24)
    add_banner(doc, width_in, eyebrow=badge, title=title, subtitle=subtitle, pill="Verified Architecture")
    add_spacer(doc, 12)
    add_callout_box(
        doc,
        width_in,
        title="Document Scope & Design Fidelity",
        body_node=(
            "Generated directly from the sanitized showcase HTML sources (index.html, presentation.html, "
            "workflows.html) with 300-DPI rendered SVG and 16:9 slide visuals, full tables, monospace "
            "YAML/T-SQL/Bicep blocks, and speaker notes. Contains zero secrets and zero private environment IDs."
        ),
        accent_hex="059669",
        fill_hex=HEX_CALLOUT_GREEN,
    )
    doc.add_page_break()


def _render_slide_section(doc: Document, width_in: float, idx: int, slide: Node,
                          slide_png: Path, note_text: str, *,
                          pres_svg_png: Path | None = None,
                          img_width_in: float | None = None) -> None:
    title = slide.attrs.get("data-title") or f"Slide {idx:02d}"
    tag = slide.attrs.get("data-tag") or f"{idx:02d}"
    eyebrow_node = slide.find(cls="eyebrow")
    sub_node = slide.find(cls="slide-sub")
    pill_node = slide.find(cls="tag-pill")
    eyebrow = eyebrow_node.text() if eyebrow_node else tag
    subtitle = sub_node.text() if sub_node else ""
    pill = pill_node.text() if pill_node else tag

    add_banner(doc, width_in, eyebrow=f"Slide {idx:02d} / 14  ·  {eyebrow}",
               title=title, subtitle=subtitle, pill=pill)
    add_picture_centered(
        doc,
        slide_png,
        img_width_in or width_in,
        caption=f"Slide {idx:02d} — {title} (16:9 Visual)",
    )
    if pres_svg_png is not None:
        add_picture_centered(
            doc,
            pres_svg_png,
            min(width_in, 6.8),
            caption=f"Slide {idx:02d} — High-Resolution Vector Diagram",
        )

    body = slide.find(cls="slide-body")
    if body is not None:
        render_container_children(doc, width_in, body)

    if note_text:
        add_spacer(doc, 3)
        add_callout_box(
            doc,
            width_in,
            title=f"Speaker Notes (Slide {idx:02d})",
            body_node=note_text,
            accent_hex="7C3AED",
            fill_hex="F5F3FF",
        )


def build_presentation_docx(assets: dict) -> Path:
    pres_dom, pres_raw = parse_html(ROOT / "presentation.html")
    slides = pres_dom.find_all(tag="section", cls="slide")
    notes = extract_notes(pres_raw)

    doc = Document()
    width_in = _configure_document(doc, landscape=True)
    _add_cover_page(
        doc,
        width_in,
        title="etl-sqlmi-framework — 14-Slide Architecture & Engineering Deck",
        subtitle="Widescreen 16:9 Presentation Companion with High-DPI Visuals, Code Snippets & Speaker Notes",
        badge="PARTNER PRESENTATION COMPANION",
    )

    for idx, slide in enumerate(slides, 1):
        note_text = notes[idx - 1] if idx - 1 < len(notes) else ""
        _render_slide_section(
            doc,
            width_in,
            idx,
            slide,
            assets["slides"][idx - 1],
            note_text,
            img_width_in=9.0,
        )
        if idx < len(slides):
            doc.add_page_break()

    out_path = EXPORTS_DIR / "etl-sqlmi-presentation.docx"
    EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path


def build_complete_docx(assets: dict) -> Path:
    idx_dom, _ = parse_html(ROOT / "index.html")
    pres_dom, pres_raw = parse_html(ROOT / "presentation.html")
    wf_dom, _ = parse_html(ROOT / "workflows.html")

    slides = pres_dom.find_all(tag="section", cls="slide")
    notes = extract_notes(pres_raw)
    pres_svgs = list(assets["pres_svgs"])
    pres_svg_iter = iter(pres_svgs)

    doc = Document()
    width_in = _configure_document(doc, landscape=False)
    _add_cover_page(
        doc,
        width_in,
        title="etl-sqlmi-framework — Complete Architecture, Deck & Workflow Guide",
        subtitle="Part 1: Executive Overview  ·  Part 2: 14-Slide Architecture Deck  ·  Part 3: Workflow & Runbook Guide",
        badge="MASTER TECHNICAL SPECIFICATION",
    )

    # PART 1: EXECUTIVE OVERVIEW (index.html)
    doc.add_heading("Part 1: Executive Overview & System Snapshot", level=1)
    idx_main = idx_dom.find(tag="main") or idx_dom
    for sec in idx_main.find_all(tag="section"):
        hero_h1 = sec.find(tag="h1")
        sec_head = sec.find(cls="section-head")
        if hero_h1 is not None:
            eyebrow = sec.find(cls="eyebrow")
            lead = sec.find(cls="hero-lead")
            add_banner(
                doc,
                width_in,
                eyebrow=eyebrow.text() if eyebrow else "Overview",
                title=hero_h1.text(),
                subtitle=lead.text() if lead else "",
            )
            add_spacer(doc, 4)
            kpis = sec.find_all(cls="kpi")
            if kpis:
                add_kpi_grid(doc, width_in, kpis)
                add_spacer(doc, 6)
        elif sec_head is not None:
            h2 = sec_head.find(tag="h2")
            p_sub = sec_head.find(tag="p")
            if h2:
                doc.add_heading(h2.text(), level=2)
            if p_sub:
                p = doc.add_paragraph()
                _emit_inline(p, p_sub, size=9.5)
            if sec.find(cls="svg-panel") is not None:
                add_picture_centered(
                    doc,
                    assets["index_svg"],
                    width_in,
                    caption="End-to-End VNet Topology (Overview Preview)",
                )
            for card in sec.find_all(cls="card"):
                render_card_node(doc, width_in, card)
            for tbl in sec.find_all(tag="table"):
                add_html_table(doc, width_in, tbl)

    doc.add_page_break()

    # PART 2: 14-SLIDE PRESENTATION (presentation.html)
    doc.add_heading("Part 2: 14-Slide Architecture & Engineering Presentation", level=1)
    for idx, slide in enumerate(slides, 1):
        note_text = notes[idx - 1] if idx - 1 < len(notes) else ""
        has_svg = slide.find(tag="svg") is not None
        svg_png = next(pres_svg_iter) if has_svg else None
        _render_slide_section(
            doc,
            width_in,
            idx,
            slide,
            assets["slides"][idx - 1],
            note_text,
            pres_svg_png=svg_png,
            img_width_in=width_in,
        )
        if idx < len(slides):
            doc.add_page_break()

    doc.add_page_break()

    # PART 3: WORKFLOW GUIDE (workflows.html)
    doc.add_heading("Part 3: Architecture Workflows & Operational Runbooks", level=1)
    wf_hero = wf_dom.find(tag="section", cls="hero")
    if wf_hero is not None:
        eyebrow = wf_hero.find(cls="eyebrow")
        h1 = wf_hero.find(tag="h1")
        p = wf_hero.find(tag="p")
        pills = " · ".join(pill.text() for pill in wf_hero.find_all(cls="pill"))
        add_banner(
            doc,
            width_in,
            eyebrow=eyebrow.text() if eyebrow else "Workflow Guide",
            title=h1.text() if h1 else "Workflow Guide",
            subtitle=p.text() if p else "",
            pill=pills,
        )
        add_spacer(doc, 6)

    wf_sections = wf_dom.find_all(tag="section", cls="section-card")
    for s_idx, sec in enumerate(wf_sections):
        head = sec.find(cls="section-head")
        eyebrow = head.find(cls="eyebrow").text() if head and head.find(cls="eyebrow") else f"Section {s_idx + 1}"
        h2 = head.find(tag="h2").text() if head and head.find(tag="h2") else ""
        sub = head.find(cls="section-sub").text() if head and head.find(cls="section-sub") else ""
        doc.add_heading(h2, level=2)
        if sub:
            sp = doc.add_paragraph()
            sp.paragraph_format.keep_with_next = True
            r_sub = sp.add_run(f"{eyebrow} — {sub}")
            r_sub.italic = True
            r_sub.font.name = "Segoe UI"
            r_sub.font.size = Pt(9.2)
            r_sub.font.color.rgb = INK_MUTED

        if s_idx < len(assets["wf_svgs"]):
            cap_node = sec.find(cls="diagram-caption")
            add_picture_centered(
                doc,
                assets["wf_svgs"][s_idx],
                width_in,
                caption=cap_node.text() if cap_node else f"Figure {s_idx + 1}",
            )

        for child in sec.children:
            if not isinstance(child, Node):
                continue
            if child.has_class("section-head") or child.has_class("diagram-frame"):
                continue
            render_container_children(doc, width_in, Node("wrapper", children=[child]))

        if s_idx < len(wf_sections) - 1:
            add_spacer(doc, 6)

    out_path = EXPORTS_DIR / "etl-sqlmi-complete.docx"
    EXPORTS_DIR.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return out_path


def main() -> int:
    assets = resolve_assets()
    complete_path = build_complete_docx(assets)
    pres_path = build_presentation_docx(assets)
    print(f"Generated {complete_path} ({complete_path.stat().st_size:,} bytes)")
    print(f"Generated {pres_path} ({pres_path.stat().st_size:,} bytes)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
