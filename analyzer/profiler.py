"""열 역할 추론과 진단 요약(=AI에 보내는 내용)."""
from __future__ import annotations

import re

import pandas as pd

ROLES = {
    "id": "ID",
    "group": "상품/이름",
    "item": "옵션/하위항목",
    "category": "범주",
    "date": "날짜",
    "amount": "금액",
    "quantity": "수량",
    "activity": "활동(조회·클릭)",
    "ratio": "비율",
    "number": "기타 숫자",
    "text": "기타 글자",
    "ignore": "사용 안 함",
}
ROLE_LABELS = {v: k for k, v in ROLES.items()}

KW = {
    "ratio": r"율|률|%|ratio|rate|roas|ctr|cvr|비율|비중",
    "amount": r"매출|금액|원\)|\(원|비용|원가|광고비|가격|단가|price|amount|revenue|sales|cost|정산|수수료|이익",
    "quantity": r"판매량|수량|판매수|주문|건수|개수|qty|quantity|units|orders|재고",
    "activity": r"조회|방문|클릭|노출|장바구니|view|click|impression|visit|cart",
    "date": r"날짜|일자|date|일시|기간|월|week|주차",
    "id": r"\bid\b|아이디|코드|code|번호|sku|바코드",
    "item": r"옵션|option|variant|규격",
    "group": r"상품명|품목명|제품명|상품|품목|product|item|name|캠페인|키워드",
    "category": r"카테고리|분류|방식|채널|브랜드|category|type|구분|유형|상태",
}


def _kw(col: str, role: str) -> bool:
    return re.search(KW[role], col, re.I) is not None


def infer_role(name: str, s: pd.Series) -> str:
    n = len(s)
    nonnull = s.dropna()
    nun = nonnull.nunique()
    if nonnull.empty:
        return "ignore"
    if pd.api.types.is_datetime64_any_dtype(s):
        return "date"
    if pd.api.types.is_numeric_dtype(s):
        if _kw(name, "id") and nun >= 0.8 * len(nonnull):
            return "id"
        if _kw(name, "ratio"):
            return "ratio"
        if _kw(name, "activity"):
            return "activity"
        if _kw(name, "quantity"):
            return "quantity"
        if _kw(name, "amount"):
            return "amount"
        if nun >= 0.95 * len(nonnull) and nonnull.min() > 10_000_000:
            return "id"
        if nonnull.between(0, 1).all() and nonnull.max() <= 1 and not (nonnull == nonnull.round()).all():
            return "ratio"
        return "number"
    # 글자
    if _kw(name, "date"):
        return "date" if pd.to_datetime(nonnull.astype(str), errors="coerce", format="mixed").notna().mean() > 0.8 else "category"
    if _kw(name, "id"):
        return "id"
    if _kw(name, "item"):
        return "item"
    if _kw(name, "category") or nun <= max(12, n * 0.02):
        return "category"
    if _kw(name, "group"):
        return "group"
    return "group" if nun > 12 else "category"


def profile(df: pd.DataFrame, overrides: dict[str, str] | None = None) -> list[dict]:
    cols = []
    for c in df.columns:
        s = df[c]
        role = (overrides or {}).get(c) or infer_role(c, s)
        info = {"name": c, "role": role, "dtype": str(s.dtype), "nulls": int(s.isna().sum()),
                "unique": int(s.nunique())}
        if pd.api.types.is_numeric_dtype(s) and role not in ("id",):
            v = pd.to_numeric(s, errors="coerce").dropna()
            if len(v):
                info.update(sum=float(v.sum()), min=float(v.min()), median=float(v.median()),
                            max=float(v.max()), zero_share=round(float((v == 0).mean()), 3))
        elif pd.api.types.is_datetime64_any_dtype(s):
            v = s.dropna()
            if len(v):
                info.update(min=str(v.min().date()), max=str(v.max().date()))
        elif role in ("category",):
            info["top_values"] = s.value_counts().head(6).to_dict()
        cols.append(info)
    return cols


def ai_summary(df: pd.DataFrame, cols: list[dict], fmt_label: str, files: list[str], top_table: pd.DataFrame | None) -> dict:
    """AI에 보내는 진단 요약. 원본 행은 넣지 않고 열 정보·통계·상위 10개 집계만."""
    def clean(d):
        return {k: (round(v, 4) if isinstance(v, float) else v) for k, v in d.items()}
    out = {
        "detected_format": fmt_label,
        "files": files,
        "rows": int(len(df)),
        "columns": [clean(c) for c in cols],
    }
    if top_table is not None and not top_table.empty:
        out["top10_by_main_metric"] = top_table.head(10).round(2).to_dict(orient="records")
    return out
