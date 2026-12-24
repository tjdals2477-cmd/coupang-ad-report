"""분석 결과 → 엑셀 (요약 시트 + 결과별 시트 + 합산 데이터)."""
from __future__ import annotations

import io
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HDR = PatternFill("solid", fgColor="2E8FD8")
THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
PCT_HINT = re.compile(r"비중|비율|율|률|대비|share", re.I)


def _sheet_name(name: str, used: set[str]) -> str:
    n = re.sub(r"[\\/*?:\[\]]", "_", name)[:28]
    base, i = n, 2
    while n in used:
        n = f"{base[:25]}_{i}"
        i += 1
    used.add(n)
    return n


ID_COL = re.compile(r"ID")


def _id_text(v):
    """ID는 글자로: 쉼표·지수 표기 없이 쿠팡 검색창에 그대로 붙여 넣을 수 있게."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    try:
        return str(int(float(v)))
    except (TypeError, ValueError):
        return str(v)


def with_ids(df: pd.DataFrame, res) -> tuple[pd.DataFrame, int]:
    """상품(또는 옵션) 열 바로 뒤에 쿠팡 검색용 ID 칸을 끼워 넣는다. (끼운 칸 수 반환)"""
    ids = getattr(res, "ids", None) or {}
    key = next((c for c in (getattr(res, "group", ""), "상품") if c and c in df.columns), None)
    if not ids or key is None:
        return df, 0
    d = df.drop(columns=["쿠팡 검색 ID"], errors="ignore").copy()
    item, oids = getattr(res, "item", ""), getattr(res, "oids", None) or {}
    if item and item in d.columns and oids:  # 옵션 단위 시트: 그 옵션의 ID
        pos = d.columns.get_loc(item) + 1
        d.insert(pos, "옵션ID", [oids.get((g, o)) for g, o in zip(d[key], d[item])])
        d.insert(pos + 1, "등록상품ID", [ids.get(g, {}).get("pid") for g in d[key]])
        return d, 2
    pos = d.columns.get_loc(key) + 1
    d.insert(pos, "등록상품ID", [ids.get(g, {}).get("pid") for g in d[key]])
    d.insert(pos + 1, "주요 옵션ID", [ids.get(g, {}).get("oid") for g in d[key]])
    d.insert(pos + 2, "주요 옵션명", [(ids.get(g, {}).get("oname") or "").split(",", 1)[-1].strip() or None for g in d[key]])
    return d, 3


XL_FMT = {"p0": "0%", "p1": "0.0%", "p2": "0.00%", "r0": '#,##0"%"', "r1": '#,##0.0"%"', "r2": '0.00"%"', "s0": "+0%;-0%;0%", "pp": '+0.0"%p";-0.0"%p";0.0"%p"', "x1": '0.0"배"', "d2": "#,##0.00"}
HL = PatternFill("solid", fgColor="FBE3DC")


def _write(ws, df: pd.DataFrame, r0: int = 1, fmt: dict | None = None, hl: dict | None = None) -> int:
    """fmt = {열: 서식} (parts.fmt_value와 같은 이름), hl = {열: 강조할 행 번호}"""
    fmt = fmt or {}
    hot = {(i, c) for c, ix in (hl or {}).items() for i in ix}
    kinds = [fmt.get(c) for c in df.columns]
    is_id = [bool(ID_COL.search(str(c))) and "증감" not in str(c) for c in df.columns]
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
            if is_id[j - 1]:
                cell = ws.cell(i, j, _id_text(v))
                cell.border, cell.number_format = BORDER, "@"
                continue
            cell = ws.cell(i, j, v)
            cell.border = BORDER
            if (i - r0 - 1, df.columns[j - 1]) in hot:
                cell.fill = HL
            if kinds[j - 1] in XL_FMT and isinstance(v, (int, float)):
                cell.number_format = XL_FMT[kinds[j - 1]]
            elif fmt and isinstance(v, (int, float)):      # 서식을 정한 표에서 나머지 숫자는 원·개수
                cell.number_format = "#,##0"
            elif isinstance(v, float) and PCT_HINT.search(str(df.columns[j - 1])) and abs(v) <= 1.5:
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
        ws.cell(r, 1, f"Q. {res.question}").font = Font(bold=True, size=12, color="1E5F92")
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
            df, added = with_ids(df.reset_index(drop=True), res)
            same = df is res.table or list(df.columns) == list(res.table.columns)
            _write(w, df, fmt=getattr(res, "fmt", None) if same else None, hl=getattr(res, "hl", None) if same else None)
            nm = list(df.columns).index("상품명") + 2 if same and getattr(res, "fmt", None) and "상품명" in df.columns else 2
            w.freeze_panes = f"{get_column_letter(nm)}2"
            if res.key == "R1" and name.startswith("TOP"):
                ch = BarChart()
                ch.type, ch.title, ch.legend = "bar", res.title, None
                vcol = 3 + added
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
