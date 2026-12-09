"""알려진 양식 사전 + 분석 기본 열(Schema) 결정."""
from __future__ import annotations

from dataclasses import dataclass, field

import pandas as pd


@dataclass
class Schema:
    format_key: str = "generic"
    format_label: str = "일반 표"
    group: str | None = None      # 상품 단위 (예: 상품명)
    item: str | None = None       # 하위 항목 (예: 옵션명)
    amount: str | None = None     # 대표 금액 (예: 매출)
    quantity: str | None = None   # 대표 수량 (예: 판매량)
    views: str | None = None      # 조회
    orders: str | None = None     # 주문
    period: str | None = None     # 기간 열 (여러 파일 합산 시 '기간')
    channel: str | None = None    # 판매처·채널 (주문 내역·통합 판매 리포트)
    notes: list[str] = field(default_factory=list)

    def as_dict(self) -> dict:
        return {k: v for k, v in self.__dict__.items() if k != "notes"}


def _has(cols, *names) -> bool:
    return all(n in cols for n in names)


KNOWN = [
    {
        "key": "orders",
        "label": "주문 내역 → 상품별 합산",
        "match": lambda c: _has(c, "판매처", "상품명", "옵션명", "판매량", "주문"),
        "schema": dict(group="상품명", item="옵션명", amount="매출", quantity="판매량", orders="주문", channel="판매처"),
        "roles": {"판매처": "category", "상품명": "group", "옵션명": "item", "주문": "quantity", "원가": "amount"},
        "notes": [],
    },
    {
        "key": "coupang_wing_item",
        "label": "쿠팡 Wing 상품(옵션별) 인사이트",
        "match": lambda c: _has(c, "옵션 ID", "상품명", "매출(원)", "판매량") and ("총 매출(원)" in c or "조회" in c),
        "schema": dict(group="상품명", item="옵션명", amount="매출(원)", quantity="판매량", views="조회", orders="주문"),
        "roles": {"옵션 ID": "id", "등록상품ID": "id", "옵션명": "item", "상품명": "group",
                  "카테고리": "category", "판매방식": "category", "구매전환율": "ratio",
                  "아이템위너 비율(%)": "ratio"},
        "notes": ["매출·판매량은 취소를 뺀 순수치(매출(원)=총 매출−취소) 사용",
                  "같은 상품명의 판매자배송·로켓그로스는 한 상품으로 합침",
                  "구매전환율은 주문 ÷ 조회로 다시 계산"],
    },
    {
        "key": "coupang_ads",
        "label": "쿠팡 광고 보고서",
        "match": lambda c: any("캠페인" in x for x in c) and any("광고비" in x for x in c),
        "schema": {},
        "roles": {},
        "notes": ["광고 매출은 '총 전환매출액(14일)' 기준", "ROAS = 전환매출 ÷ 광고비로 다시 계산"],
    },
    {
        "key": "coupang_daily",
        "label": "쿠팡 비즈니스 인사이트(일별)",
        "match": lambda c: any(x in c for x in ("날짜", "일자")) and any("방문자" in x for x in c),
        "schema": {},
        "roles": {},
        "notes": ["마지막 총계 행 자동 제외", "당일(부분 집계) 행은 방문자 0으로 들어올 수 있음"],
    },
]


def detect(df: pd.DataFrame) -> dict | None:
    cols = list(df.columns)
    for k in KNOWN:
        try:
            if k["match"](cols):
                return k
        except Exception:
            continue
    return None


def _first(cols: list[dict], role: str, prefer: str | None = None) -> str | None:
    cands = [c["name"] for c in cols if c["role"] == role]
    if prefer:
        for c in cands:
            if prefer in c:
                return c
    return cands[0] if cands else None


def build_schema(df: pd.DataFrame, cols: list[dict], period: str | None) -> Schema:
    known = detect(df)
    s = Schema(period=period)
    if known:
        s.format_key, s.format_label = known["key"], known["label"]
        s.notes = list(known["notes"])
        for k, v in known["schema"].items():
            if v in df.columns:
                setattr(s, k, v)
    roles = {c["name"]: c["role"] for c in cols}
    s.group = s.group if s.group in roles and roles[s.group] != "ignore" else None
    s.group = s.group or _first(cols, "group")
    s.item = s.item if s.item in roles and roles[s.item] != "ignore" else _first(cols, "item")
    s.amount = s.amount or _first(cols, "amount", "매출")
    s.quantity = s.quantity or _first(cols, "quantity", "판매")
    s.views = s.views or _first(cols, "activity", "조회")
    s.orders = s.orders or next((c["name"] for c in cols if c["role"] == "quantity" and "주문" in c["name"]), None)
    if s.group is None:
        s.group = _first(cols, "category") or _first(cols, "id")
    if s.channel is None:
        import re
        s.channel = next((c["name"] for c in cols if c["role"] == "category"
                          and re.search(r"판매처|판매사이트|쇼핑몰|채널|마켓|channel|mall", c["name"], re.I)
                          and 2 <= df[c["name"]].nunique() <= 30), None)
    return s


def apply_known_roles(df: pd.DataFrame, cols: list[dict]) -> list[dict]:
    known = detect(df)
    if not known:
        return cols
    for c in cols:
        if c["name"] in known["roles"]:
            c["role"] = known["roles"][c["name"]]
    return cols
