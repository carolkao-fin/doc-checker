"""把 Excel 轉成給 Claude 比對用的純文字（保留工作表名與儲存格座標）。"""
from __future__ import annotations

import csv
import io
from typing import IO

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


def excel_to_text(file: IO[bytes], filename: str) -> str:
    if filename.lower().endswith(".csv"):
        raw = file.read()
        for enc in ("utf-8-sig", "cp950", "big5"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            text = raw.decode("utf-8", errors="replace")
        rows = list(csv.reader(io.StringIO(text)))
        return _rows_to_text(filename, "CSV", [(i + 1, r) for i, r in enumerate(rows)])

    # data_only=True 讀公式的計算結果（檔案需在 Excel 中存過檔才有快取值）
    wb = load_workbook(file, data_only=True, read_only=True)
    parts = []
    for ws in wb.worksheets:
        rows = []
        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            vals = ["" if v is None else _fmt(v) for v in row]
            if any(vals):
                rows.append((r_idx, vals))
        if rows:
            parts.append(_rows_to_text(filename, ws.title, rows))
    wb.close()
    return "\n\n".join(parts)


def _fmt(v) -> str:
    if isinstance(v, float):
        return f"{v:.6g}" if abs(v) < 1e6 else f"{v:,.2f}"
    return str(v).replace("\n", " ")


def _rows_to_text(filename: str, sheet: str, rows) -> str:
    width = max(len(r) for _, r in rows)
    header = "列\\欄 | " + " | ".join(get_column_letter(i + 1) for i in range(width))
    lines = [f"### 檔案：{filename}　工作表：{sheet}", header]
    for r_idx, vals in rows:
        lines.append(f"{r_idx} | " + " | ".join(vals))
    return "\n".join(lines)
