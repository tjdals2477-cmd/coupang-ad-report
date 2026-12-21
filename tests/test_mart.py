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


@pytest.mark.skipif(not SAMPLES, reason="samples 패키지 없음")
def test_marketing_cost_reduces_item_profit():
    """02_상품 '마케팅비' 열 → 마트 mkt_spend, P1 이익에서 차감, '마케팅비 미회수' 문제."""
    import io
    import pandas as pd
    sh = pd.read_excel(SAMPLES[0], sheet_name=None, dtype=str)
    s = sh["02_상품"]
    s["마케팅비"] = 0
    top = pd.to_numeric(s["판매가매출"], errors="coerce").groupby(s["상품명"]).sum().idxmax()
    s.loc[s["상품명"] == top, "마케팅비"] = 10_000_000
    buf = io.BytesIO()
    with pd.ExcelWriter(buf) as w:
        for k, v in sh.items():
            v.to_excel(w, sheet_name=k, index=False)
    p = weekly.load_pack(buf.getvalue())
    m = mart.build([("x", p)], [])
    assert m.q("SELECT sum(mkt_spend) FROM fact_item_week").iloc[0, 0] > 0
    accts = m.q("SELECT DISTINCT account FROM fact_item_week")["account"].tolist()
    wk = m.q("SELECT max(week_start) FROM fact_item_week").iloc[0, 0]
    d = portfolio.p1_portfolio(m, wk, accts).data
    x = d[d["item_name"] == top].iloc[0]
    assert x["mk4"] > 0 and x["p4"] < 0
    assert any(q["p"] in ("마케팅비 미회수", "광고 후 적자", "팔수록 손해") for q in x["problems"])
    m.close()


@pytest.mark.skipif(not SAMPLES, reason="samples 패키지 없음")
def test_cost_master_excluded_bucket_dropped():
    """원가마스터 '관리 제외 옵션'(품목ID m:__ex)은 상품 분석·P1에서 빠지고 계정 합계는 그대로."""
    import io
    import pandas as pd
    sh = pd.read_excel(SAMPLES[0], sheet_name=None, dtype=str)
    for k in ("02_상품", "03_트래픽"):
        s = sh[k]
        top = pd.to_numeric(s.get("판매가매출", s.get("조회")), errors="coerce").groupby(s["상품명"]).sum().idxmax()
        s.loc[s["상품명"] == top, ["품목ID", "상품명"]] = [weekly.EXCLUDED_ITEM, "관리 제외 옵션 (원가마스터 · 원가 없음)"]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf) as w:
        for k, v in sh.items():
            v.to_excel(w, sheet_name=k, index=False)
    p = weekly.load_pack(buf.getvalue())
    assert not weekly.items(p)["key"].str.endswith("|" + weekly.EXCLUDED_ITEM).any()
    m = mart.build([("x", p)], [])
    accts = m.q("SELECT DISTINCT account FROM fact_item_week")["account"].tolist()
    wk = m.q("SELECT max(week_start) FROM fact_item_week").iloc[0, 0]
    d = portfolio.p1_portfolio(m, wk, accts).data
    assert not d["item_key"].str.endswith("|" + weekly.EXCLUDED_ITEM).any()
    m.close()
