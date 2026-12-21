"""주간 심층 분석(W1~W4): 요인 분해 합 검증 + 실제 패키지(samples/에 있으면) 스모크."""
import glob
import os
import sys

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from analyzer import weekly as W


def test_shapley_sums_to_change():
    ev, ec, ea = W.shapley3(1000, 0.05, 20000, 800, 0.07, 18000)
    assert abs((ev + ec + ea) - (800 * 0.07 * 18000 - 1000 * 0.05 * 20000)) < 1e-6
    assert ev < 0 and ec > 0 and ea < 0


def test_main_cause_follows_direction():
    assert W._main_cause((-300, 450, -200), -50) == "유입"
    assert W._main_cause((-300, 450, -200), 50) == "전환"


def test_not_a_pack():
    assert not W.is_pack(b"not an excel file")


PACKS = glob.glob(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "samples", "주간분석_*.xlsx"))


@pytest.mark.skipif(not PACKS, reason="samples/에 주간 분석 패키지가 없음")
def test_real_pack_smoke():
    data = open(PACKS[0], "rb").read()
    assert W.is_pack(data)
    p = W.load_pack(data)
    rs = W.run_all(p)
    assert [r.key for r in rs] == ["W1", "W2", "W3", "W4"]
    assert all(r.ok for r in rs), [r.summary for r in rs if not r.ok]
    f = rs[2].facts
    assert abs(f["유입효과"] + f["전환효과"] + f["주문당 결제액효과"] - f["매출변화"]) <= max(5, abs(f["매출변화"]) * 0.01)
