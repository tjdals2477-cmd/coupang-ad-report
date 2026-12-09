"""여러 파일: 같은 양식이면 '기간' 열을 붙여 쌓는다."""
from __future__ import annotations

import re

import pandas as pd

from .loader import Sheet

PERIOD_COL = "기간"


def same_layout(a: pd.DataFrame, b: pd.DataFrame, thr: float = 0.9) -> bool:
    ca, cb = set(a.columns), set(b.columns)
    return len(ca & cb) / max(len(ca | cb), 1) >= thr


def period_label(file: str) -> str:
    name = re.sub(r"\.(xlsx|xlsm|xls|csv|tsv|txt)$", "", file, flags=re.I)
    short = re.sub(r"\(상품별\)|비즈니스|인사이트|광고\s*보고서", "", name)
    short = re.sub(r"\s+", " ", short).strip(" _-")
    return short or name


def group_sheets(sheets: list[Sheet]) -> list[list[Sheet]]:
    """같은 양식끼리 묶는다. 묶음마다 하나의 분석 데이터가 된다."""
    groups: list[list[Sheet]] = []
    for s in sheets:
        for g in groups:
            if same_layout(g[0].df, s.df):
                g.append(s)
                break
        else:
            groups.append([s])
    return groups


def stack(group: list[Sheet], labels: list[str] | None = None) -> tuple[pd.DataFrame, str | None]:
    """한 묶음을 쌓는다. 시트가 2개 이상이면 '기간' 열을 붙여 반환."""
    has_period = PERIOD_COL in group[0].df.columns  # 주문 내역처럼 파일 안에 월이 있는 경우
    if len(group) == 1:
        d = group[0].df.copy()
        return d, (PERIOD_COL if has_period and d[PERIOD_COL].nunique() >= 2 else None)
    labels = labels or [period_label(s.file) for s in group]
    parts = []
    for s, lab in zip(group, labels):
        d = s.df.copy()
        if not has_period:
            d.insert(0, PERIOD_COL, lab)
        parts.append(d)
    df = pd.concat(parts, ignore_index=True)
    if has_period:  # 여러 주문 파일: 같은 월·상품끼리 다시 합침
        keys = [c for c in df.columns if not pd.api.types.is_numeric_dtype(df[c])]
        df = df.groupby(keys, dropna=False, as_index=False).sum(numeric_only=True)
    return df, PERIOD_COL
