"""광고 심층 분석(A1~A7): 작은 가짜 광고 데이터로 판정 규칙 확인 + 실제 ⑤ 보고서(있으면) 스모크."""
import os
import sys
from pathlib import Path

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd

from analyzer import ad_deep as A
from analyzer import combine, export_excel, link, loader


def _row(day, camp, place, kw, oid, coid, imp, clk, cost, ords, rev, rev1=None):
    return {"날짜": f"2026120{day}", "캠페인": camp, "광고그룹": "g", "광고 노출 지면": place, "키워드": kw,
            "광고집행 상품명": f"상품{oid}", "광고집행 옵션ID": oid, "광고전환매출발생 상품명": f"상품{coid}",
            "광고전환매출발생 옵션ID": coid, "노출수": imp, "클릭수": clk, "광고비": cost,
            "총 주문수(14일)": ords, "총 판매수량(14일)": ords, "총 전환매출액(14일)": rev,
            "직접 전환매출액(14일)": rev if oid == coid else 0, "총 전환매출액(1일)": rev if rev1 is None else rev1}


@pytest.fixture
def raw():
    rows = []
    for d in range(1, 8):
        rows += [
            _row(d, "좋은캠", "검색 영역", "led 방등", 1, 1, 1000, 100, 30000, 12, 240000, 200000),
            _row(d, "나쁜캠", "검색 영역", "전구", 2, 2, 1000, 50, 20000, 1, 20000),
            _row(d, "나쁜캠", "검색 영역", "새는키워드", 2, 2, 500, 5, 3000, 0, 0),
            _row(d, "좋은캠", "오디언스 플러스(외부 채널) - Product Ad", "-", 1, 3, 9000, 600, 6000, 1, 15000),
            _row(d, "좋은캠", "비검색 영역", "-", 1, 3, 2000, 40, 8000, 3, 60000),
        ]
    return pd.DataFrame(rows)


def test_prepare_reads_camp_column_without_명(raw):
    ad = A.prepare(raw)
    assert set(ad["camp"]) == {"좋은캠", "나쁜캠"}
    assert set(ad["place_s"]) == {"검색", "외부(오디언스)", "비검색"}
    assert ad["date"].nunique() == 7


def test_a1_verdict_against_breakeven(raw):
    r = A.a1_campaign(A.prepare(raw), be=400, min_clicks=10)
    v = dict(zip(r.table["캠페인"], r.table["판정"]))
    assert v["좋은캠"] == "증액"          # 315000/44000 = 716% ≥ 400×1.3
    assert v["나쁜캠"] == "중단 검토"      # 140000/161000 = 87%
    # 추정 손익 = 매출/4 − 광고비
    bad = r.table.set_index("캠페인").loc["나쁜캠"]
    assert bad["추정 광고 손익"] == pytest.approx(140000 / 4 - 161000)


def test_a1_ratio_is_sum_over_sum(raw):
    r = A.a1_campaign(A.prepare(raw), be=400)
    good = r.table.set_index("캠페인").loc["좋은캠"]
    assert good["ROAS(%)"] == pytest.approx(7 * 315000 / (7 * 44000) * 100)
    assert good["전환율"] == pytest.approx(7 * 16 / (7 * 740))


def test_a2_flags_audience(raw):
    r = A.a2_placement(A.prepare(raw), be=400)
    flags = dict(zip(r.table["지면"], r.table["점검"]))
    assert "저품질" in flags["외부(오디언스)"]
    assert flags["검색"] == "정상"  # 검색 ROAS 260000/53000 = 490%
    assert set(r.sheets) == {"A2_지면_효율", "A2_캠페인x지면"}


def test_a3_leak_and_exclusion(raw):
    r = A.a3_keywords(A.prepare(raw), be=400, min_clicks=10)
    g = dict(zip(r.table["키워드"], r.table["등급"]))
    assert g["새는키워드"] == "누수 (제외 후보)"     # 클릭 35, 주문 0
    assert g["led 방등"] == "효자 (유지·상향)"
    assert g["전구"] == "적자 (입찰 하향)"
    ex = r.sheets["A3_제외키워드"]
    assert list(ex["키워드"]) == ["새는키워드"]
    assert 0 < ex["우연 0건 확률"].iloc[0] < 1


def test_a4_cross_share(raw):
    r = A.a4_cross(A.prepare(raw), be=400)
    assert r.facts["cross_share"] == pytest.approx(7 * 75000 / (7 * (240000 + 20000 + 75000)), abs=1e-3)


def test_a6_lag(raw):
    r = A.a6_lag(A.prepare(raw), be=400)
    assert r.ok and r.facts["lag_ratio_total"] > 1


def test_run_all_and_excel(raw):
    ad = A.prepare(raw)
    res = A.run_all(ad, list(A.CATALOG), 400, 10)
    assert [r.key for r in res] == ["A1", "A2", "A3", "A4", "A5", "A6", "A7"]
    assert all(r.ok for r in res)
    assert res[-1].table.iloc[0]["대상"] == "나쁜캠"  # 가장 큰 손실이 1순위
    xls = export_excel.build(res, ad.head(5), {}, dict(format="t", files=["x"], rows=5))
    assert xls[:2] == b"PK"


def test_missing_columns_fail_gracefully():
    ad = A.prepare(pd.DataFrame({"광고집행 옵션ID": [1], "노출수": [1], "클릭수": [0], "광고비": [0]}))
    res = A.run_all(ad, list(A.CATALOG), 400, 10)
    assert len(res) == 7 and not any(r.ok for r in res)  # 예외 없이 모두 '분석할 수 없음'으로 끝난다


XLSM = Path(os.environ.get("ANALYZER_SAMPLES", Path.home() / "Downloads")) / "쿠팡_광고보고서_20261203-20261216.xlsm"


@pytest.mark.skipif(not XLSM.exists(), reason="⑤ 보고서 샘플 없음")
def test_real_report_totals():
    sheets = loader.load(XLSM.name, XLSM.read_bytes())
    ads = [g for g in combine.group_sheets(sheets) if link.is_ads(g[0].df)]
    assert len(ads) == 1
    ad = A.prepare(combine.stack(ads[0])[0])
    ov = A.overview(ad)
    assert ov["cost"] == 4372183 and ov["revenue"] == 24390640 and ov["orders"] == 1197
    res = A.run_all(ad, list(A.CATALOG), 400, 10)
    assert all(r.ok for r in res)
    a1 = res[0].table.set_index("캠페인")
    assert a1.loc["데이온_M바_1285*320", "판정"] == "중단 검토"


def test_ai_interpret_ads_shapes_output(raw, monkeypatch):
    from analyzer import ai
    ad = A.prepare(raw)
    res = A.run_all(ad, list(A.CATALOG), 400, 10)
    facts = {r.key: r.facts for r in res if r.ok and r.key != "A7"}
    seen = {}

    def fake_call(user, schema, max_tokens=4000, system=ai.SYSTEM):
        seen.update(user=user, system=system, schema=schema)
        return {"headline": "h", "budget_shift": "b",
                "sections": [{"key": "A1", "summary": ["1", "2", "3", "4"], "actions": ["a"], "caution": ""}],
                "priorities": [{"action": "중단", "target": "나쁜캠", "why": "ROAS 87%", "impact": "16만"}] * 7}

    monkeypatch.setattr(ai, "_call", fake_call)
    out = ai.interpret_ads(A.overview(ad), facts, 400)
    assert seen["system"] is ai.AD_SYSTEM and "손익분기 ROAS: 400%" in seen["user"]
    assert "나쁜캠" in seen["user"] and "<analysis_results>" in seen["user"]
    assert out["sections"]["A1"]["summary"] == ["1", "2", "3"]
    assert len(out["priorities"]) == 5
    # 원본 행(키워드 전체 목록)은 보내지 않는다: 상위 일부만
    assert seen["user"].count("새는키워드") <= 2


def test_ai_interpret_ads_none_when_unavailable(monkeypatch):
    from analyzer import ai
    monkeypatch.setattr(ai, "_call", lambda *a, **k: None)
    assert ai.interpret_ads({}, {}, 400) is None
