"""자동 데이터 분석기: 데이온 수작업 분석(2026-12-09) 결과와 프로그램 결과가 같은지 확인.

원본 파일은 레포에 넣지 않는다. 다운로드 폴더에 없으면 건너뛴다.
"""
import os
import sys
from pathlib import Path

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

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
