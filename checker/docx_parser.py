"""把 Word 文件拆成有編號的區塊（段落 P#、表格 T#），並取出格式資訊。"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import IO

from docx import Document
from docx.document import Document as DocxDocument
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph


@dataclass
class Block:
    id: str                      # P12 / T3
    kind: str                    # "p" | "t"
    text: str
    style: str = ""
    fmt: dict = field(default_factory=dict)   # 段落格式（僅段落）
    rows: list[list[str]] = field(default_factory=list)  # 表格內容（僅表格）
    obj: object = None           # python-docx 物件（標註時使用）


def _style_chain(style):
    while style is not None:
        yield style
        style = style.base_style


def _east_asia_font(rpr) -> str | None:
    if rpr is None:
        return None
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        return None
    return rfonts.get(qn("w:eastAsia")) or rfonts.get(qn("w:ascii"))


def _effective_run_format(par: Paragraph) -> dict:
    """取段落中第一個有文字的 run 的有效字型／字級／粗體（run → 段落樣式鏈）。"""
    run = next((r for r in par.runs if r.text.strip()), None)
    font = size = bold = None
    if run is not None:
        font = _east_asia_font(run._element.rPr)
        size = run.font.size.pt if run.font.size else None
        bold = run.font.bold
    for st in _style_chain(par.style):
        if font is None:
            font = _east_asia_font(st.element.rPr) if st.element is not None else None
        if size is None and st.font.size:
            size = st.font.size.pt
        if bold is None and st.font.bold is not None:
            bold = st.font.bold
    return {"font": font, "size": size, "bold": bool(bold)}


def _effective_par_format(par: Paragraph) -> dict:
    align = first_indent = line_spacing = None
    pf = par.paragraph_format
    align = pf.alignment
    first_indent = pf.first_line_indent
    line_spacing = pf.line_spacing
    for st in _style_chain(par.style):
        spf = st.paragraph_format
        if align is None:
            align = spf.alignment
        if first_indent is None:
            first_indent = spf.first_line_indent
        if line_spacing is None:
            line_spacing = spf.line_spacing
    return {
        "align": str(align).split(".")[-1].split(" ")[0] if align is not None else "LEFT(預設)",
        "first_indent_pt": round(first_indent.pt, 1) if first_indent is not None else 0.0,
        "line_spacing": (round(line_spacing.pt, 1) if hasattr(line_spacing, "pt") else line_spacing),
    }


def parse_docx(file: IO[bytes] | str) -> tuple[DocxDocument, list[Block]]:
    doc = Document(file)
    blocks: list[Block] = []
    p_no = t_no = 0
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            par = Paragraph(child, doc)
            p_no += 1
            fmt = {}
            if par.text.strip():
                fmt = {**_effective_run_format(par), **_effective_par_format(par)}
            blocks.append(Block(
                id=f"P{p_no}", kind="p", text=par.text,
                style=par.style.name if par.style is not None else "",
                fmt=fmt, obj=par,
            ))
        elif child.tag == qn("w:tbl"):
            tbl = Table(child, doc)
            t_no += 1
            rows = []
            for row in tbl.rows:
                cells, prev = [], None
                for cell in row.cells:
                    # 合併儲存格在 python-docx 會重複出現，去掉連續重複
                    if cell._tc is prev:
                        continue
                    prev = cell._tc
                    cells.append(cell.text.strip().replace("\n", " "))
                rows.append(cells)
            blocks.append(Block(
                id=f"T{t_no}", kind="t",
                text="\n".join(" | ".join(r) for r in rows),
                rows=rows, obj=tbl,
            ))
    return doc, blocks


def blocks_to_prompt_text(blocks: list[Block]) -> str:
    """給 Claude 看的文件全文：每個區塊前面加 [ID]，表格以 | 分隔。"""
    out = []
    for b in blocks:
        if b.kind == "p":
            if b.text.strip():
                out.append(f"[{b.id}]（樣式：{b.style}）{b.text}")
        else:
            out.append(f"[{b.id}] <表格開始>\n{b.text}\n<表格結束>")
    return "\n".join(out)
