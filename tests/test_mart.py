"""분석 마트(DuckDB)·선택과 집중 테스트. 실제 패키지는 samples/ (로컬 전용)에 있을 때만."""
import glob
from pathlib import Path

import pytest

from analyzer import mart, portfolio, weekly

ROOT = Path(__file__).resolve().parents[1]
SAMPLES = sorted(glob.glob(str(ROOT / "samples" / "주간분석_*.xlsx")))


def test_streak():
    assert portfolio._streak([5, 4, 3, 3], 1) == 2
    assert portfolio._streak([1, 2, 3], -1) == 2
    assert portfolio._streak([3, 3], 1) == 0


@pytest.mark.skipif(not SAMPLES, reason="samples 패키지 없음")
def test_mart_roundtrip_and_portfolio():
    f = SAMPLES[0]
    p = weekly.load_pack(open(f, "rb").read())
    m = mart.build([(f, p)])
    s = m.summary()
    assert s["주수"] == p.n and s["행수"] > 0
    # 계정 합계와 상품 합계가 거의 같아야 함
    a = m.q("SELECT sum(gross_sales) FROM fact_account_week WHERE channel='전체'").iloc[0, 0]
    i = m.q("SELECT sum(gross_sales) FROM fact_item_week").iloc[0, 0]
    assert abs(a - i) / a < 0.01
    b = m.export_bytes()
    m.close()
    # 이력 + 같은 패키지 → 중복 없이 같은 행 수
    m2 = mart.build([(f, p)], [b])
    assert m2.summary()["행수"] == s["행수"]
    accts = s["계정"]
    r = portfolio.p1_portfolio(m2, m2.weeks()[-1], accts)
    m2.close()
    assert r.ok
    assert set(r.table["결정"]) <= set(portfolio.ORDER)
    assert len(r.plan) and r.plan["효과"].is_monotonic_decreasing


def test_extremes_small_shows_all_and_big_shows_ends():
    import pandas as pd
    from analyzer.recipes import extremes
    small = pd.DataFrame({"m": range(12)})
    out, cut = extremes(small, "m")
    assert len(out) == 12 and not cut
    big = pd.DataFrame({"m": range(100)})
    out, cut = extremes(big, "m", n=8)
    assert cut and len(out) == 16
    assert set(out.loc[out["_end"] == "상위", "m"]) == set(range(92, 100))
    assert set(out.loc[out["_end"] == "하위", "m"]) == set(range(8))
