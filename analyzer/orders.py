"""주문 내역(한 줄 = 주문 1건) 양식 자동 인식 → 상품·옵션·판매처·월별 합산표.

플레이오토·사방넷·스마트스토어·11번가·쿠팡 주문 엑셀처럼 열 이름은 달라도
'주문번호·주문일·상품명·옵션·수량·금액'은 거의 공통이라, 동의어 사전으로 찾는다.
개인정보(구매자·수령자·연락처·주소 등)는 합산표에 남기지 않는다.
"""
from __future__ import annotations

import re

import numpy as np
import pandas as pd

# 우선순위 순서. 앞의 패턴에 맞는 열이 먼저 뽑힌다.
FIELDS: dict[str, list[str]] = {
    "order_id": [r"^주문고유번호$", r"상품주문번호", r"^주문번호$", r"주문번호", r"order.?(id|no|number)"],
    "date": [r"^주문(일|일시|일자)$", r"^결제(일|일시|일자)$", r"주문일", r"결제일", r"order.?date", r"paid.?(at|date)"],
    "channel": [r"판매사이트명", r"^쇼핑몰(명)?$", r"판매처", r"마켓(명)?$", r"^채널", r"쇼핑몰", r"site|channel|mall|store"],
    "product": [r"^상품명$", r"^(판매)?상품명", r"품목명", r"제품명", r"상품명", r"product.?name|item.?name|^product$"],
    "option": [r"주문선택사항$", r"^옵션(명|정보|내용)?$", r"옵션", r"선택사항", r"option|variant"],
    "qty": [r"^(주문)?수량$", r"주문수량", r"구매수량", r"판매수량", r"수량", r"quantity|qty"],
    "amount": [r"결제금액", r"주문금액", r"판매금액", r"상품금액", r"^판매가$", r"판매가", r"매출", r"amount|sales|revenue|price"],
    "cost": [r"^원가$", r"매입가", r"원가", r"cost"],
    "status": [r"^(주문)?상태$", r"주문상태", r"클레임", r"status"],
}
SKIP = re.compile(r"묶음후|홍보|코드|ID$|아이디|사유|메세지|메시지")
PII = re.compile(r"구매자|주문자|수령자|수취인|받는\s*분|전화|휴대폰|연락처|핸드폰|주소|우편번호|배송\s*메|메모|이메일|e-?mail|송장|통관|생년|성명", re.I)
CANCEL = re.compile(r"취소|반품|환불|cancel|refund|return", re.I)


def _match(cols: list[str], field: str, used: set[str]) -> list[str]:
    out = []
    for pat in FIELDS[field]:
        for c in cols:
            if c in used or c in out or PII.search(c):
                continue
            if field not in ("order_id",) and SKIP.search(c) and not re.search(r"^(주문)?상태$", c):
                continue
            if re.search(pat, c, re.I):
                out.append(c)
    return out


def _num(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s.astype(str).str.replace(r"[,\s원₩]", "", regex=True), errors="coerce")


def parse_dates(s: pd.Series) -> pd.Series:
    """'2026-12-07 오후 1:00:42' 같은 한국어 오전/오후 표기까지 읽는다."""
    if pd.api.types.is_datetime64_any_dtype(s):
        return s
    t = s.astype(str).str.strip().str.replace("오전", "AM").str.replace("오후", "PM")
    for fmt in ("%Y-%m-%d %p %I:%M:%S", "%Y-%m-%d %p %I:%M", "%Y.%m.%d %p %I:%M:%S"):
        d = pd.to_datetime(t, format=fmt, errors="coerce")
        if d.notna().mean() > 0.9:
            return d
    return pd.to_datetime(t, errors="coerce", format="mixed")


def _order_level(v: pd.Series, oid: pd.Series | None) -> bool:
    """주문번호가 같은 여러 줄에 같은 값이 반복되면 '주문 합계'(줄 금액 아님)로 본다."""
    if oid is None:
        return False
    d = pd.DataFrame({"o": oid, "v": v}).dropna()
    multi = d[d.duplicated("o", keep=False)]
    if multi["o"].nunique() < 5:
        return False
    same = multi.groupby("o")["v"].nunique().eq(1).mean()
    return same > 0.9


def _is_unit_price(amt: pd.Series, qty: pd.Series, key: pd.Series, name: str) -> bool:
    """금액이 '개당 단가'인지 '줄 합계'인지: 같은 상품의 1개 주문 금액과 비교."""
    d = pd.DataFrame({"a": amt, "q": qty, "k": key}).dropna()
    d = d[(d.a > 0) & (d.q > 0)]
    single = d[d.q == 1].groupby("k")["a"].median()
    m = d[(d.q > 1) & d.k.isin(single.index)]
    if len(m) >= 5:
        r = m.a / m.k.map(single)
        to_total = (np.log(r.clip(lower=1e-6)) - np.log(m.q)).abs()
        to_unit = np.log(r.clip(lower=1e-6)).abs()
        return (to_unit < to_total).mean() > 0.5
    return bool(re.search(r"단가|unit", name, re.I))


def detect(df: pd.DataFrame) -> dict | None:
    cols = [str(c) for c in df.columns]
    used: set[str] = set()
    m: dict[str, list[str]] = {}
    for f in ("order_id", "date", "channel", "product", "option", "qty", "status", "cost", "amount"):
        m[f] = _match(cols, f, used)
        if m[f] and f not in ("amount", "qty", "cost"):
            used.add(m[f][0])
    if not m["product"] or not (m["qty"] or m["amount"]) or not (m["order_id"] or m["date"]):
        return None
    prod = m["product"][0]
    if df[prod].nunique() > len(df) * 0.7 and not m["order_id"]:  # 이미 상품별 합산표
        return None
    oid = df[m["order_id"][0]].astype(str) if m["order_id"] else None
    pick = {f: (v[0] if v else None) for f, v in m.items()}
    for f in ("amount", "qty", "cost"):  # 주문 합계가 반복되는 열은 건너뛴다
        cands = [c for c in m[f] if not _order_level(_num(df[c]), oid)] or m[f]
        pick[f] = cands[0] if cands else None
    if pick["cost"] == pick["amount"]:
        pick["cost"] = None
    return pick


def to_product_table(df: pd.DataFrame, pick: dict) -> tuple[pd.DataFrame, list[str]]:
    notes = []
    n0 = len(df)
    pii = [c for c in df.columns if PII.search(str(c))]
    d = pd.DataFrame(index=df.index)
    d["상품명"] = df[pick["product"]].astype(str).str.strip()
    opt = df[pick["option"]] if pick.get("option") else None
    d["옵션명"] = d["상품명"] + ", " + (opt.fillna("(옵션 없음)").astype(str).str.strip() if opt is not None else "(옵션 없음)")
    d["판매처"] = df[pick["channel"]].astype(str).str.strip() if pick.get("channel") else "전체"
    qty = _num(df[pick["qty"]]).fillna(1) if pick.get("qty") else pd.Series(1.0, index=df.index)
    d["판매량"] = qty
    key = d["옵션명"]
    if pick.get("amount"):
        a = _num(df[pick["amount"]])
        unit = _is_unit_price(a, qty, key, pick["amount"])
        d["매출"] = a * qty if unit else a
        notes.append(f"매출 = '{pick['amount']}'" + (" × 수량 (개당 단가로 판단)" if unit else " (줄 합계로 판단)"))
    if pick.get("cost"):
        c = _num(df[pick["cost"]])
        cu = _is_unit_price(c, qty, key, pick["cost"])
        d["원가"] = (c * qty if cu else c).where(lambda x: x > 0)
        share = d.loc[d["원가"].notna(), "매출"].sum() / max(d["매출"].sum(), 1) if "매출" in d else 0
        notes.append(f"원가 '{pick['cost']}' 입력된 매출 비중 {share:.0%} (0원은 미입력으로 봄)")
    d["_oid"] = df[pick["order_id"]].astype(str) if pick.get("order_id") else df.index.astype(str)
    if pick.get("status"):
        bad = df[pick["status"]].astype(str).str.contains(CANCEL)
        if bad.any():
            notes.append(f"취소·반품 {int(bad.sum()):,}줄 제외 ('{pick['status']}' 열)")
        d = d[~bad]
    if pick.get("date"):
        dt = parse_dates(df.loc[d.index, pick["date"]])
        d["_dt"] = dt
        d = d[dt.notna()]
        months = d["_dt"].dt.to_period("M")
        full = []
        for p in sorted(months.unique()):
            x = d.loc[months == p, "_dt"]
            if x.min().day <= 3 and x.max().day >= p.days_in_month - 2:
                full.append(p)
        part = [p for p in sorted(months.unique()) if p not in full]
        if len(full) >= 2 and part:
            notes.append("한 달이 다 차지 않은 " + ", ".join(f"{p.month}월({d.loc[months == p, '_dt'].min():%m/%d}~{d.loc[months == p, '_dt'].max():%m/%d})" for p in part)
                         + "은 기간 비교가 틀어지지 않게 제외")
            d = d[months.isin(full)]
            months = months[months.isin(full)]
        d["기간"] = months.map(lambda p: f"{p.year}년 {p.month:02d}월")
    keys = [k for k in ("기간", "판매처", "상품명", "옵션명") if k in d.columns]
    agg = {"판매량": ("판매량", "sum"), "주문": ("_oid", "nunique")}
    if "매출" in d:
        agg["매출"] = ("매출", "sum")
    if "원가" in d:
        agg["원가"] = ("원가", "sum")
    out = d.groupby(keys, dropna=False).agg(**agg).reset_index()
    cols = keys + [c for c in ("매출", "판매량", "주문", "원가") if c in out.columns]
    out = out[cols].sort_values(keys).reset_index(drop=True)
    out["판매량"] = out["판매량"].round().astype("Int64")
    notes.insert(0, f"주문 내역 {n0:,}줄 → 상품·옵션·판매처·월별 {len(out):,}줄로 합산 (주문 = 주문번호 수)")
    if pii:
        notes.append(f"개인정보 열 {len(pii)}개(구매자·수령자·연락처·주소 등)는 읽은 뒤 바로 버림 — 화면·AI 전송·내보내기에 안 남음")
    return out, notes


def convert(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]] | None:
    pick = detect(df)
    if not pick:
        return None
    return to_product_table(df, pick)
