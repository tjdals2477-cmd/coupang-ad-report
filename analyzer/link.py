"""판매 인사이트(옵션별) + 쿠팡 광고 보고서 연결.

광고 노출·클릭·광고비는 '광고집행 옵션ID', 광고 매출은 '광고전환매출발생 옵션ID'로 판매 파일의 '옵션 ID'에 붙여
상품 × 기간 표를 만든다. 광고 매출은 총 전환매출액(14일) 기준(대시보드와 같음).
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, timedelta

import numpy as np
import pandas as pd

AD = dict(date="날짜", oid="광고집행 옵션ID", conv_oid="광고전환매출발생 옵션ID", place="광고 노출 지면",
          imp="노출수", clk="클릭수", cost="광고비", rev="총 전환매출액(14일)", ord="총 주문수(14일)")


def _col(df: pd.DataFrame, name: str) -> str | None:
    key = name.replace(" ", "")
    return next((c for c in df.columns if str(c).replace(" ", "") == key), None)


def is_ads(df: pd.DataFrame) -> bool:
    return all(_col(df, AD[k]) for k in ("oid", "imp", "clk", "cost"))


def option_col(df: pd.DataFrame) -> str | None:
    return next((c for c in df.columns if str(c).replace(" ", "") in ("옵션ID", "옵션id")), None)


def month_of(label: str) -> int | None:
    m = re.search(r"(\d{1,2})\s*월", str(label))
    return int(m.group(1)) if m and 1 <= int(m.group(1)) <= 12 else None


def _to_date(v) -> date | None:
    if pd.isna(v):
        return None
    s = str(int(v)) if isinstance(v, (int, np.integer, float)) and not isinstance(v, bool) else str(v)
    s = re.sub(r"[^0-9]", "", s)[:8]
    try:
        return date(int(s[:4]), int(s[4:6]), int(s[6:8])) if len(s) == 8 else None
    except ValueError:
        return None


def prepare_ads(ad: pd.DataFrame) -> pd.DataFrame:
    """광고 원본 → 표준 열(date, oid, conv_oid, search, imp, clk, cost, rev, ord)."""
    out = pd.DataFrame({
        "date": ad[_col(ad, AD["date"])].map(_to_date) if _col(ad, AD["date"]) else None,
        "oid": pd.to_numeric(ad[_col(ad, AD["oid"])], errors="coerce"),
        "conv_oid": pd.to_numeric(ad[_col(ad, AD["conv_oid"])], errors="coerce") if _col(ad, AD["conv_oid"]) else np.nan,
        "search": ad[_col(ad, AD["place"])].astype(str).str.startswith("검색") if _col(ad, AD["place"]) else False,
    })
    for k in ("imp", "clk", "cost", "rev", "ord"):
        c = _col(ad, AD[k])
        out[k] = pd.to_numeric(ad[c], errors="coerce").fillna(0) if c else 0.0
    if "기간" in ad.columns:  # 날짜가 없는 기간 합계 파일
        out["file_period"] = ad["기간"].values
    return out


def default_ranges(periods: list[str], ads: pd.DataFrame) -> dict[str, tuple[date, date]]:
    """판매 기간 이름에 'N월'이 있으면 광고 날짜 중 그 달, 없으면 광고 마지막 날부터 30일씩 거꾸로."""
    dates = ads["date"].dropna()
    if dates.empty:
        return {}
    lo, hi = min(dates), max(dates)
    months = [month_of(p) for p in periods]
    out = {}
    if all(months) and len(set(months)) == len(months):
        for p, m in zip(periods, months):
            yrs = sorted({d.year for d in dates if d.month == m}) or [hi.year]
            y = yrs[-1]
            start = date(y, m, 1)
            end = (date(y + (m == 12), m % 12 + 1, 1) - timedelta(days=1))
            out[p] = (start, end)
        return out
    end = hi
    for p in reversed(periods):
        start = max(lo, end - timedelta(days=29))
        out[p] = (start, end)
        end = start - timedelta(days=1)
    return out


@dataclass
class Linked:
    table: pd.DataFrame                 # 상품 × 기간
    ranges: dict
    match_imp: float                    # 광고 노출 중 판매 파일 옵션과 연결된 비율
    match_rev: float
    unmatched_top: list = field(default_factory=list)


def link(sales_all: pd.DataFrame, sales: pd.DataFrame, s, ads: pd.DataFrame,
         ranges: dict[str, tuple[date, date]]) -> Linked | None:
    """sales_all: 필터 전 판매(옵션→상품 매핑용), sales: 분석 대상(필터 후)."""
    ocol = option_col(sales_all)
    if not (ocol and s.group and s.period and s.views):
        return None
    omap = (sales_all.assign(_o=pd.to_numeric(sales_all[ocol], errors="coerce")).dropna(subset=["_o"])
            .drop_duplicates("_o").set_index("_o")[s.group])
    a = ads.copy()
    a["기간"] = None
    for p, (st_, en) in ranges.items():
        a.loc[a["date"].map(lambda d: d is not None and st_ <= d <= en), "기간"] = p
    a = a.dropna(subset=["기간"])
    if a.empty:
        return None
    match_imp = float(a.loc[a["oid"].isin(omap.index), "imp"].sum() / a["imp"].sum()) if a["imp"].sum() else 0.0
    match_rev = float(a.loc[a["conv_oid"].isin(omap.index), "rev"].sum() / a["rev"].sum()) if a["rev"].sum() else 0.0
    a["prod"] = a["oid"].map(omap)
    a["conv_prod"] = a["conv_oid"].map(omap)
    a["imp_s"] = a["imp"].where(a["search"], 0)
    expo = a.groupby(["prod", "기간"])[["imp", "imp_s", "clk", "cost"]].sum()
    conv = a.groupby(["conv_prod", "기간"])[["rev", "ord"]].sum()
    conv.index.names = ["prod", "기간"]
    targets = set(sales[s.group].dropna())
    # 판매 쪽
    vals = [c for c in (s.amount, s.views, s.orders, s.quantity) if c]
    g = sales.groupby([s.group, s.period])[vals].sum()
    win = next((c for c in sales.columns if "아이템위너" in str(c)), None)
    if win:
        w = sales.assign(_wv=sales[win].fillna(0) * sales[s.views]).groupby([s.group, s.period])[["_wv", s.views]].sum()
        g["아이템위너"] = w["_wv"] / w[s.views].where(w[s.views] > 0)
    g.index.names = ["prod", "기간"]
    t = g.join(expo, how="left").join(conv, how="left").fillna({"imp": 0, "imp_s": 0, "clk": 0, "cost": 0, "rev": 0, "ord": 0})
    t = t.reset_index()
    t = t[t["prod"].isin(targets)]
    t = t.rename(columns={"prod": s.group, "imp": "광고 노출", "imp_s": "검색 노출", "clk": "광고 클릭", "cost": "광고비",
                          "rev": "광고 매출", "ord": "광고 주문"})
    t["자연 조회"] = (t[s.views] - t["광고 클릭"]).clip(lower=0)
    if s.amount:
        t["자연 매출"] = t[s.amount] - t["광고 매출"]
        t["ROAS"] = (t["광고 매출"] / t["광고비"]).where(t["광고비"] > 0)
    um = (a[a["prod"].isna()].groupby("oid")["imp"].sum().sort_values(ascending=False).head(5))
    return Linked(t, ranges, match_imp, match_rev, [int(x) for x in um.index])
