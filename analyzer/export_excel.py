"""분석 결과 → 엑셀 (요약 시트 + 결과별 시트 + 합산 데이터)."""
from __future__ import annotations

import io
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HDR = PatternFill("solid", fgColor="1F3864")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
PCT_HINT = re.compile(r"비중|비율|율|대비|share", re.I)


def _sheet_name(name: str, used: set[str]) -> str:
    n = re.sub(r"[\\/*?:\[\]]", "_", name)[:28]
    base, i = n, 2
    while n in used:
        n = f"{base[:25]}_{i}"
        i += 1
    used.add(n)
    return n


def _write(ws, df: pd.DataFrame, r0: int = 1) -> int:
    for j, c in enumerate(df.columns, 1):
        cell = ws.cell(r0, j, str(c))
        cell.fill, cell.font, cell.border = HDR, Font(bold=True, color="FFFFFF"), BORDER
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = max(10, min(48, len(str(c)) * 2 + 4))
    for i, row in enumerate(df.itertuples(index=False), r0 + 1):
        for j, v in enumerate(row, 1):
            if pd.isna(v) if not isinstance(v, (list, dict)) else False:
                v = None
            if hasattr(v, "item"):
                v = v.item()
            cell = ws.cell(i, j, v)
            cell.border = BORDER
            if isinstance(v, float) and PCT_HINT.search(str(df.columns[j - 1])) and abs(v) <= 1.5:
                cell.number_format = "0.0%"
            elif isinstance(v, (int, float)):
                cell.number_format = "#,##0" if float(v).is_integer() or abs(v) >= 100 else "#,##0.00"
    return r0


def build(results, data: pd.DataFrame, interp: dict, meta: dict) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "요약"
    ws["A1"] = "자동 데이터 분석 결과"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"데이터: {meta.get('format')} · 파일 {', '.join(meta.get('files', []))} · {meta.get('rows'):,}행"
    if meta.get("filter"):
        ws["A3"] = f"필터: {meta['filter']}"
    r = 5
    for res in results:
        t = interp.get(res.key + res.question, {})
        ws.cell(r, 1, f"Q. {res.question}").font = Font(bold=True, size=12, color="1F3864")
        r += 1
        for line in t.get("summary", res.summary):
            ws.cell(r, 1, f"· {line}")
            r += 1
        acts = t.get("actions", res.actions)
        if acts:
            ws.cell(r, 1, "할 일: " + " / ".join(acts)).font = Font(color="0F6E56")
            r += 1
        cau = t.get("caution", res.caution)
        if cau:
            ws.cell(r, 1, "주의: " + cau).font = Font(italic=True, color="7F7F7F")
            r += 1
        r += 1
    ws.column_dimensions["A"].width = 120

    used = {"요약"}
    for res in results:
        for name, df in res.sheets.items():
            w = wb.create_sheet(_sheet_name(name, used))
            _write(w, df.reset_index(drop=True))
            w.freeze_panes = "B2"
            if res.key == "R1" and name.startswith("TOP"):
                ch = BarChart()
                ch.type, ch.title, ch.legend = "bar", res.title, None
                vcol = 3
                ch.add_data(Reference(w, min_col=vcol, min_row=1, max_row=len(df) + 1), titles_from_data=True)
                ch.set_categories(Reference(w, min_col=2, min_row=2, max_row=len(df) + 1))
                ch.x_axis.scaling.orientation = "maxMin"
                ch.x_axis.delete = False
                ch.y_axis.delete = False
                ch.height, ch.width = 8, 18
                w.add_chart(ch, f"A{len(df) + 4}")
    w = wb.create_sheet(_sheet_name("분석데이터", used))
    _write(w, data.reset_index(drop=True))
    w.freeze_panes = "B2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
