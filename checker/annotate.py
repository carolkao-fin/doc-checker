"""把檢查結果寫成 Word 註解，輸出標註後的 .docx。"""
from __future__ import annotations

import io

from docx.document import Document as DocxDocument
from docx.enum.text import WD_COLOR_INDEX

from .docx_parser import Block
from .rules import Issue


def _runs_for_quote(par, quote: str):
    """找出涵蓋 quote 的 runs；找不到就回傳整段的 runs。"""
    runs = [r for r in par.runs if r.text]
    if not runs:
        return []
    if quote:
        q = quote.strip()
        full, spans, pos = "", [], 0
        for r in runs:
            spans.append((pos, pos + len(r.text), r))
            full += r.text
            pos += len(r.text)
        idx = full.find(q)
        if idx >= 0:
            end = idx + len(q)
            hit = [r for s, e, r in spans if s < end and e > idx]
            if hit:
                return hit
    return runs


def annotate(doc: DocxDocument, blocks: list[Block], issues: list[Issue]) -> tuple[bytes, list[Issue]]:
    by_id = {b.id: b for b in blocks}
    not_placed = []
    for it in issues:
        b = by_id.get(it.location)
        if b is None:
            # 「全文」類問題掛在第一個有文字的段落
            b = next((x for x in blocks if x.kind == "p" and x.text.strip()), None)
        if b is None:
            not_placed.append(it)
            continue
        if b.kind == "t":
            par = next((p for row in b.obj.rows for c in row.cells for p in c.paragraphs if p.runs), None)
        else:
            par = b.obj
        runs = _runs_for_quote(par, it.quote) if par is not None else []
        if not runs:
            not_placed.append(it)
            continue
        text = f"[{it.severity}｜{it.category}｜{it.source}] {it.problem}"
        if it.suggestion:
            text += f"\n建議：{it.suggestion}"
        if it.evidence:
            text += f"\n依據：{it.evidence}"
        doc.add_comment(runs, text=text, author="格式檢查", initials="CK")
        if it.severity == "高":
            for r in runs:
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue(), not_placed
