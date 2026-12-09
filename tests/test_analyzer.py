"""자동 데이터 분석기: 데이온 수작업 분석(2026-12-09) 결과와 프로그램 결과가 같은지 확인.

원본 파일은 레포에 넣지 않는다. 다운로드 폴더에 없으면 건너뛴다.
"""
import os
import sys
from pathlib import Path

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd

from analyzer import combine, formats, loader, profiler, recipes

DL = Path(os.environ.get("ANALYZER_SAMPLES", Path.home() / "Downloads"))
FILES = ["지지난 30일 인사이트.xlsx", "최근 30일 인사이트.xlsx"]

pytestmark = pytest.mark.skipif(not all((DL / f).exists() for f in FILES), reason="샘플 파일 없음")


@pytest.fixture(scope="module")
def data():
    sheets = []
    for f in FILES:
        sheets += loader.load(f, (DL / f).read_bytes())
    groups = combine.group_sheets(sheets)
    assert len(groups) == 1 and len(groups[0]) == 2  # 같은 양식 → 한 묶음
    df, period = combine.stack(groups[0])
    cols = formats.apply_known_roles(df, profiler.profile(df))
    s = formats.build_schema(df, cols, period)
    day = df[df["상품명"].astype(str).str.contains("데이온")]
    return df, day, s


def test_load_totals(data):
    df, _, s = data
    assert s.format_key == "coupang_wing_item"
    assert s.group == "상품명" and s.amount == "매출(원)" and s.quantity == "판매량"
    assert df["매출(원)"].sum() == 187_543_830
    assert df["판매량"].sum() == 9_806


def test_top5(data):
    _, day, s = data
    q = recipes.r1_top(day, s, "quantity")
    assert q.table.iloc[0]["상품명"] == "데이온 LED 할로겐 MR16 8W 12V"
    assert int(q.table.iloc[0]["판매량"]) == 282
    r = recipes.r1_top(day, s, "amount")
    assert list(r.table["매출(원)"].astype(int)) == [6_594_990, 2_990_070, 2_606_000, 2_581_000, 2_473_530]


def test_spread(data):
    _, day, s = data
    r = recipes.r2_spread(day, s, "quantity")
    first = r.facts["products"][0]
    assert first["n"] == 6 and first["q1"] == 8 and first["median"] == 26.5
    assert round(first["main_share"], 2) == 0.79


def test_position_and_rank(data):
    _, day, s = data
    p = recipes.r3_position(day, s)
    assert p.ok and p.facts["median_quantity"] == 11 and p.facts["median_unit_price"] == 20000
    rk = recipes.r6_rankshift(day, s)
    row = next(x for x in rk.facts["rows"] if "M바" in x["상품명"])
    assert row["판매량 순위"] == 8 and row["매출 순위"] == 4


def test_period(data):
    _, day, s = data
    r = recipes.r4_period(day, s, "quantity")
    assert r.ok
    flat = next(x for x in r.facts["top_gains"] if "M바" in x["상품명"])
    assert (flat["이전"], flat["최근"]) == (17, 72)


def test_drop_cause(data):
    _, day, s = data
    r = recipes.r5_drop_cause(day, s)
    assert r.ok and r.facts["dropped_products"] == 43
    top = r.facts["top"][0]
    assert top["상품명"] == "데이온 LED 할로겐 MR16 8W 12V" and top["주원인"] == "유입(노출)"
    assert "아이템위너" in top["신호"]
    by = r.facts["drop_by_cause"]
    assert abs(sum(by.values()) - r.facts["total_drop"]) < 1  # 세 요인 합 = 감소액


def test_pdf(data):
    from analyzer import export_pdf
    _, day, s = data
    res = [recipes.run(k, day, s, kd) for k, kd in
           [("R5", None), ("R1", "amount"), ("R2", "quantity"), ("R3", None), ("R4", "quantity"), ("R6", None)]]
    b = export_pdf.build(res, {}, dict(format=s.format_label, files=["a", "b"], rows=len(day), filter=""))
    assert b[:5] == b"%PDF-" and len(b) > 50_000


MONTHLY = ["안트_10월 비즈니스 인사이트(상품별).xlsx", "안트_11월 비즈니스 인사이트(상품별).xlsx",
           "안트_10월 광고보고서.xlsx", "안트_11월 광고보고서.xlsx"]


@pytest.mark.skipif(not all((DL / f).exists() for f in MONTHLY), reason="월별 샘플 없음")
def test_sales_ads_link():
    from analyzer import export_pdf, link
    sheets = []
    for f in MONTHLY:
        sheets += loader.load(f, (DL / f).read_bytes())
    groups = combine.group_sheets(sheets)
    ad_g = [g for g in groups if link.is_ads(g[0].df)]
    sales_g = [g for g in groups if not link.is_ads(g[0].df)]
    assert len(ad_g) == 1 and len(sales_g) == 1
    sales, period = combine.stack(sales_g[0], ["10월", "11월"])
    cols = formats.apply_known_roles(sales, profiler.profile(sales))
    s = formats.build_schema(sales, cols, period)
    ads = link.prepare_ads(combine.stack(ad_g[0])[0])
    rng = link.default_ranges(["10월", "11월"], ads)
    assert str(rng["10월"][0]) == "2026-10-01" and str(rng["11월"][1]) == "2026-11-30"
    day = sales[sales["상품명"].astype(str).str.contains("데이온")]
    L = link.link(sales, day, s, ads, rng)
    assert L.match_imp > 0.99
    r = recipes.run("R7", day, s, linked=L)
    assert r.ok
    top = r.facts["top"][0]
    assert top["상품명"] == "데이온 LED 할로겐 MR16 8W 12V" and top["판정"] == "아이템위너 상실"
    row = next(x for x in r.facts["top"] if "WIFI" in x["상품명"])
    assert row["판정"] == "광고 노출 감소"
    # MR16 5W: 주문 수는 그대로, 주백색 10개의 대량 주문이 빠지고 취소가 늘어 매출 감소 → 대량 주문 판정
    mr5 = next(x for x in r.facts["top"] if "MR16 5W" in x["상품명"])
    assert mr5["판정"] == recipes.BULK
    d5 = r.diag[r.diag["상품명"].str.contains("MR16 5W")].iloc[0]
    assert "주백색, 10개" in d5["함께 볼 숫자"] and "1.8→1.0" in d5["함께 볼 숫자"]
    r5 = recipes.run("R5", day, s)
    assert r5.diag[r5.diag["상품명"].str.contains("MR16 5W")].iloc[0]["판정"] == recipes.BULK
    for x in r.facts["top"]:  # 조회 변화 = 광고 클릭 변화 + 자연 조회 변화
        assert abs(x["광고 클릭 증감"] + x["자연 조회 증감"] - x["조회 증감"]) < 1e-6
    b = export_pdf.build([r], {}, dict(format=s.format_label, files=MONTHLY, rows=len(day), filter=""))
    assert b[:5] == b"%PDF-"
    # 엑셀: 상품 시트마다 쿠팡 검색용 ID가 글자(쉼표 없음)로 들어간다
    import io
    import openpyxl
    from analyzer import export_excel
    r1 = recipes.run("R1", day, s)
    x = export_excel.build([r1, r], day, {}, dict(format=s.format_label, files=MONTHLY, rows=len(day), filter=""))
    wb = openpyxl.load_workbook(io.BytesIO(x))
    for name in ("TOP5_매출", "품목별_진단", "분석데이터"):
        ws = wb[name]
        hdr = [c.value for c in ws[1]]
        assert "등록상품ID" in hdr, name
        v = ws.cell(2, hdr.index("등록상품ID") + 1).value
        assert isinstance(v, str) and "," not in v.split(", ")[0] and v[:1].isdigit(), (name, v)
    hdr = [c.value for c in wb["품목별_진단"][1]]
    assert "쿠팡 검색 ID" not in hdr and wb["품목별_진단"].cell(2, hdr.index("주요 옵션ID") + 1).value == "89982812285"


# ---------- 주문 내역(플레이오토·사방넷·쇼핑몰 주문 엑셀) ----------
def _orders_df(unit_price: bool):
    import numpy as np
    rng = np.random.default_rng(0)
    rows = []
    days = pd.date_range("2026-09-20", "2026-12-05", freq="D")
    prods = [("LED 평판등 50W", 20000), ("LED 전구 10W", 3000), ("다운라이트 3인치", 5000)]
    for i in range(900):
        p, price = prods[i % 3]
        q = int(rng.choice([1, 1, 1, 2, 4]))
        d = days[i % len(days)]
        rows.append({
            "주문고유번호": str(202600000000000 + i),  # 15자리 주문번호
            "판매사이트명": ["쿠팡", "11번가", "스마트스토어"][i % 5 % 3],
            "주문일": d.strftime("%Y-%m-%d ") + ("오후 1:05:00" if i % 2 else "오전 9:30:00"),
            "상품명": p, "주문선택사항": ["주광색", "전구색"][i % 2],
            "판매가": price if unit_price else price * q, "주문수량": q,
            "총판매가(묶음후)": price * q * 3,
            "상태": "취소완료" if i % 50 == 0 else "배송완료",
            "구매자명": f"홍길동{i}", "수령자휴대폰번호": "010-0000-0000", "배송지주소": "서울시",
        })
    return pd.DataFrame(rows)


@pytest.mark.parametrize("unit_price", [False, True])
def test_order_list_rollup(unit_price):
    import io
    from analyzer import orders
    raw = _orders_df(unit_price)
    buf = io.BytesIO()
    raw.to_excel(buf, index=False)
    sh = loader.load("주문.xlsx", buf.getvalue())
    assert len(sh) == 1 and sh[0].kind == "orders"
    df = sh[0].df
    assert not any(orders.PII.search(c) for c in df.columns)          # 개인정보 없음
    assert set(df["기간"]) == {"2026년 10월", "2026년 11월"}             # 9월·12월(일부)은 제외
    kept = raw[~raw["상태"].str.contains("취소")].copy()
    kept["m"] = pd.to_datetime(kept["주문일"].str[:10]).dt.month
    kept = kept[kept.m.isin([10, 11])]
    line = kept["판매가"] * (kept["주문수량"] if unit_price else 1)   # 단가면 ×수량, 줄 합계면 그대로
    assert df["매출"].sum() == line.sum()
    assert df["판매량"].sum() == kept["주문수량"].sum()
    g = combine.group_sheets(sh)[0]
    d2, per = combine.stack(g)
    assert per == "기간"
    cols = formats.apply_known_roles(d2, profiler.profile(d2))
    s = formats.build_schema(d2, cols, per)
    assert (s.group, s.amount, s.quantity, s.channel) == ("상품명", "매출", "판매량", "판매처")
    keys = [q["recipe"] for q in recipes.suggest(d2, s)]
    assert "R8" in keys and "R4" in keys
    r = recipes.run("R8", d2, s)
    assert r.ok and abs(r.table["비중"].sum() - 1) < 1e-9


def test_xls_html_and_long_ids():
    html = ("<html><body><table><tr><th>주문번호</th><th>주문일</th><th>상품명</th><th>수량</th><th>결제금액</th><th>쇼핑몰</th></tr>"
            + "".join(f"<tr><td>2026112{i:010d}</td><td>2026-11-{1 + i % 28:02d}</td><td>상품{i % 4}</td><td>1</td><td>{1000 * (1 + i % 4)}</td><td>{'AB'[i % 2]}몰</td></tr>"
                      for i in range(40)) + "</table></body></html>").encode("utf-8")
    sh = loader.load("export.xls", html)
    assert sh and sh[0].kind == "orders"
    assert sh[0].df["매출"].sum() == sum(1000 * (1 + i % 4) for i in range(40))
    # 주문 내역이 아닌 표의 긴 번호 열은 숫자로 바꾸지 않는다
    t = pd.DataFrame({"상품명": [f"p{i}" for i in range(20)], "바코드번호": [f"{538009957402 + i}" for i in range(20)], "매출": range(20)})
    buf = __import__("io").BytesIO()
    t.astype(str).to_excel(buf, index=False)
    d = loader.load("t.xlsx", buf.getvalue())[0].df
    assert not pd.api.types.is_numeric_dtype(d["바코드번호"]) and d["바코드번호"].iloc[0] == "538009957402" and d["매출"].dtype.kind in "iuf"


def test_bulk_check_synthetic():
    from analyzer.formats import Schema
    rows = []
    for per, big in (("10월", True), ("11월", False)):
        # 주문 20건씩, 10월엔 '10개 묶음' 옵션에 한 번에 5개씩 사는 큰 주문 2건
        rows.append({"기간": per, "상품명": "A", "옵션명": "A, 1개", "매출": 20 * 1000, "주문": 20, "판매량": 20, "조회": 400})
        rows.append({"기간": per, "상품명": "A", "옵션명": "A, 10개", "매출": (12 if big else 2) * 9000,
                     "주문": 2, "판매량": 12 if big else 2, "조회": 50})
        # B: 주문 자체가 절반으로 → 대량 주문 판정 아님
        rows.append({"기간": per, "상품명": "B", "옵션명": "B, 1개", "매출": (40 if big else 20) * 1000,
                     "주문": 40 if big else 20, "판매량": 40 if big else 20, "조회": 800 if big else 400})
    df = pd.DataFrame(rows)
    s = Schema(group="상품명", item="옵션명", amount="매출", quantity="판매량", views="조회", orders="주문", period="기간")
    a = recipes.bulk_check(df, s, "A", "10월", "11월")
    assert a and a["bulk"] and a["option_short"] == "10개" and a["uo0"] == 6 and a["uo1"] == 1
    assert recipes.bulk_check(df, s, "B", "10월", "11월") is None
    r = recipes.run("R5", df, s)
    v = dict(zip(r.diag["상품명"], r.diag["판정"]))
    assert v["A"] == recipes.BULK and v["B"] != recipes.BULK
