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
