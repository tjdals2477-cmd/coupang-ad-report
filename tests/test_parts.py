"""고정 질문 15개: 자료 부족·섞임·판정 규칙·합계 검증 (만든 자료) + 실제 파일(samples/에 있으면) 스모크."""
import glob
import io
import os
import sys

import pandas as pd
import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from analyzer import export_excel, export_pdf
from analyzer import parts as P

WK = {-3: ("2026-11-16", "11월 3주차"), -2: ("2026-11-23", "11월 4주차"), -1: ("2026-11-30", "12월 1주차"), 0: ("2026-12-07", "12월 2주차")}
IDS = ["등록상품ID", "옵션ID", "SKU ID", "이카운트 코드", "품목ID"]
P_COL = ["판매가매출", "순매출", "판매량", "판매수량(낱개)", "주문수", "원가", "판매수수료", "물류비", "기타비용", "공헌이익", "광고비", "광고직접전환", "광고전환매출", "광고후이익", "원가연결률(%)", "마케팅비"]


def _pid(i):
    return [f"1000{i}", "", "", f"C{i}", f"1000{i}-1"]


def _prow(ago, i, units, ad, direct=0.0, price=10000, ok=100, acct="안트", ch="그로스"):
    ns = units * price
    cost, fee, ship, etc = units * 4000, ns * 0.1, units * 1500, units * 100
    cm = ns - cost - fee - ship - etc
    return [WK[ago][0], WK[ago][1], ago, acct, ch, *_pid(i), f"안트 상품{i}", ns, ns, units, units, units, cost, fee, ship, etc, cm, ad, direct, direct, cm - ad, ok, 0]


def _trow(ago, i, views, orders, cart=None, acct="안트", ch="그로스", units=None):
    ns = orders * 10000
    return [WK[ago][0], WK[ago][1], ago, acct, ch, *_pid(i), f"안트 상품{i}", views, views, views, cart if cart is not None else orders * 2, orders, orders, ns, ns, ns * .3, ns * .2, 100, 100, views * 5, views // 4, "Y", ""]


HP = ["주차시작", "주차", "주차순번", "계정", "채널", *IDS, "상품명", *P_COL]
HT = ["주차시작", "주차", "주차순번", "계정", "채널", *IDS, "상품명", "방문자", "조회", "장바구니기준방문자", "장바구니", "주문", "판매량", "판매가매출", "순매출", "공헌이익", "광고후이익",
      "원가연결률(%)", "아이템위너(%)", "광고노출", "광고클릭", "유입자료", "유입추정"]
HO = ["시작일", "종료일", "주수", "계정", "채널", *IDS, "상품명", "판매옵션ID", "옵션명", "구성수량", "판매량", "판매수량(낱개)", "순매출", "원가", "판매수수료", "물류비", "나눈비용", "공헌이익", "원가연결률(%)"]
HL = ["시작일", "상태", "계정", "유형", *IDS, "상품명", "변경 전", "변경 후", "이유", "비교일수", "후 일수", "전 매출/일", "후 매출/일", "전 광고후이익/일", "후 광고후이익/일", "전 방문자/일", "후 방문자/일",
      "전 전환율(%)", "후 전환율(%)", "전 광고비/일", "후 광고비/일", "대조 전 매출/일", "대조 후 매출/일", "겹친 조치", "판단", "결과 메모"]
HA = ["시작일", "종료일", "주수", "계정", "채널", *IDS, "상품명", "광고비", "노출", "클릭", "CTR(%)", "CPC", "주문", "전환율(%)", "주문당전환매출", "전환매출", "직접전환매출", "공헌이익률(%)", "ROAS(%)", "손익분기ROAS(%)",
      "최대허용CPC", "광고이익", "손익미확인광고비", "비검색비중(%)", "집계중비중(%)", "원인", "참고", "원인설명", "직접비중(%)", "유입비중(%)", "자연비중(%)", "광고없이유지(%)", "유출비중(%)", "인사이트포함(%)", "감액후보", "캠페인별 광고비"]
HC = ["시작일", "종료일", "주수", "계정", "채널", "캠페인ID", "캠페인", *IDS, "상품명", "광고비", "클릭", "전환매출", "ROAS(%)", "손익분기ROAS(%)", "광고이익", "손익미확인광고비", "집계중비중(%)"]
HK = ["시작일", "종료일", "주수", "계정", "채널", "캠페인ID", "캠페인", "키워드", "광고비", "클릭", "CPC", "주문", "전환매출", "ROAS(%)", "손익분기ROAS(%)", "광고이익", "집계중비중(%)", "제외후보", "중복캠페인수"]


def _ad(i, spend, prof, roas, cause="정상", clicks=100, cut="", acct="안트", ch="그로스"):
    return ["2026-11-16", "2026-12-13", 4, acct, ch, *_pid(i), f"안트 상품{i}", spend, 9999, clicks, 1, spend / clicks, 5, 5, 10000, spend * roas / 100, spend * roas / 200, 30, roas, 300, 200, prof, 0, 10, 5,
            cause, "", "설명", 20, 10, 70, 80, 10, 100, cut, "캠A 1000"]


def make(kind, acct="안트", start="2026-12-07", n=4, cov=None, made="2026-12-14T01:00:00Z", ch="전체", tweak=None):
    """운영 성과 관리가 만드는 것과 같은 모양의 파일."""
    weeks = range(-n + 1, 1)
    c = {"판매일수": 7, "광고일수": 7, "유입자료": "Y", "유입추정": ""}
    cv = pd.DataFrame([[WK[a][0], WK[a][1], a, acct, "그로스", *[(cov or {}).get(a, {}).get(k, v) for k, v in c.items()], 1, 1] for a in weeks],
                      columns=["주차시작", "주차", "주차순번", "계정", "채널", *c, "판매가매출", "광고비"])
    s = {}
    if kind == "상품 손익":
        rows = []
        for a in weeks:
            new = a >= -1
            rows += [_prow(a, 1, 60 if new else 50, 60000 if new else 30000, 100000, acct=acct),      # 늘린 광고비 → 이익 증가
                     _prow(a, 2, 30 if new else 40, 90000 if new else 40000, 250000 if new else 100000, acct=acct),  # 늘린 광고비 → 이익 감소, 의존 커짐
                     _prow(a, 3, 20, 5000, acct=acct)]
        s["P_상품주차"] = pd.DataFrame(rows, columns=HP)
        o = []
        for q, cnt, cm in ((1, 40, 1000), (2, 20, 2600), (3, 5, 1500)):
            o.append(["2026-11-16", "2026-12-13", n, acct, "그로스", *_pid(1), "안트 상품1", f"9{q}", f"{q}개", q, cnt, cnt * q, cnt * q * 9000, 1, 1, 1, 0, cnt * cm, 100])
        s["P_옵션손익"] = pd.DataFrame(o, columns=HO)
    elif kind == "트래픽 분석":
        rows = []
        for a in weeks:
            rows += [_trow(a, 1, {-3: 1000, -2: 1000, -1: 500, 0: 400}[a], {-3: 50, -2: 50, -1: 25, 0: 20}[a], acct=acct),    # 유입 급감
                     _trow(a, 2, 1000, 50 if a < -1 else 20, 100, acct=acct),                                             # 담고도 안 삼
                     _trow(a, 3, 60, 9, acct=acct),                                                                       # 조회 적고 전환 높음
                     _trow(a, 4, 900, 45, acct=acct), _trow(a, 5, 800, 40, acct=acct), _trow(a, 6, 3000, 30, 60, acct=acct)]          # 6 = 누수
        s["T_상품주차"] = pd.DataFrame(rows, columns=HT)
        L = [["2026-11-25", "완료", acct, "가격 인하", *_pid(1), "안트 상품1", "", "9,900원", "", 14, 14, 1000, 1500, 100, 150, 1, 1, 1, 1, 1, 1, 10000, 10000, 0, "", ""],
             ["2026-12-10", "진행", acct, "썸네일", *_pid(2), "안트 상품2", "", "", "", 14, 3, 1000, 500, 100, 50, 1, 1, 1, 1, 1, 1, 10000, 10000, 0, "", ""],
             ["2026-11-25", "완료", acct, "광고 증액", *_pid(3), "안트 상품3", "", "", "", 14, 14, 1000, 1000, 100, 20, 1, 1, 1, 1, 1, 1, 10000, 15000, 1, "", ""]]
        s["T_조치"] = pd.DataFrame(L, columns=HL)
    else:
        s["A_계정평균"] = pd.DataFrame([["2026-11-16", "2026-12-13", n, acct]], columns=["시작일", "종료일", "주수", "계정"])
        s["A_상품"] = pd.DataFrame([_ad(1, 180000, 200000, 900, acct=acct), _ad(2, 260000, -80000, 150, "CPC 과다", acct=acct), _ad(3, 20000, 100, 310, cut="Y", acct=acct)], columns=HA)
        s["A_캠페인상품"] = pd.DataFrame([["2026-11-16", "2026-12-13", n, acct, "그로스", "77", "캠A", *_pid(i), f"안트 상품{i}", sp, 100, sp * r / 100, r, 300, p, 0, 5]
                                    for i, sp, r, p in ((1, 180000, 900, 200000), (2, 60000, 150, -30000))], columns=HC)
        s["A_키워드"] = pd.DataFrame([["2026-11-16", "2026-12-13", n, acct, "그로스", "77", "캠A", "센서등", 30000, 40, 750, 0, 0, 0, 300, -30000, 0, "Y", 1],
                                   ["2026-11-16", "2026-12-13", n, acct, "그로스", "77", "캠A", "방등", 30000, 40, 750, 9, 300000, 1000, 300, 60000, 0, "", 1]], columns=HK)
    s["자료상태"] = cv
    if tweak:
        tweak(s)
    info = [("양식", P.PART_FORMAT), ("파트", kind), ("생성 시각", made), ("계정", acct), ("선택 채널", ch), ("기준 주", "12월 2주차 (2026-12-07~2026-12-13)"), ("기준 주 시작", start), ("주수", n),
            ("키워드 전체 광고비", 100000)]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf) as w:
        pd.DataFrame(info, columns=["항목", "값"]).to_excel(w, sheet_name="00_정보", index=False)
        for k, v in s.items():
            v.to_excel(w, sheet_name=k, index=False)
    return buf.getvalue()


@pytest.fixture(scope="module")
def full():
    b = P.merge([P.load_part(make(k), k) for k in P.KINDS])
    assert len(b) == 1
    return b[0], *P.run_all(b[0])


def test_detect():
    assert P.is_part(make("트래픽 분석"))
    assert not P.is_part(b"nope")
    buf = io.BytesIO()
    with pd.ExcelWriter(buf) as w:
        for n in ("상품별", "옵션별 판매"):
            pd.DataFrame({"a": [1]}).to_excel(w, sheet_name=n, index=False)
    assert P.view_only_kind(buf.getvalue()) == "상품 손익" and not P.is_part(buf.getvalue())


def test_all_15_answered(full):
    b, res, _ = full
    assert list(res) == list(P.QUESTIONS)
    assert all(r.ok for r in res.values()), {k: r.summary for k, r in res.items() if not r.ok}


def test_ad_spend_vs_profit(full):
    t = full[1]["S2"].table.set_index("상품명")["판정"]
    assert t["안트 상품1"] == "증액 유지" and t["안트 상품2"] == "증액 되돌리기"
    assert "안트 상품3" not in t.index


def test_profit_change_adds_up(full):
    t = full[1]["S4"].table
    parts_ = t[["판매량", "개당 판매가", "원가", "수수료·물류비", "쿠폰·반품 등", "광고비"]].sum(axis=1)
    assert (parts_ - t["이익 변화"]).abs().max() < 3
    assert t["쿠폰·반품 등"].abs().max() < 1          # 단가가 그대로면 나머지 원인에 새지 않는다


def test_bundle_pick_and_trap(full):
    t = full[1]["S5"].table.set_index("구성수량")["판정"]
    assert t[2] == "밀 묶음" and "덜 남음" in t[3]


def test_stage(full):
    m = full[1]["T1"].marks
    s = {k: v["막힌단계"] for k, v in m.items()}
    assert "유입" in s.values() and "결제" in s.values()
    t3 = full[1]["T3"].table
    assert t3["상품명"].tolist()[0] == "안트 상품6"


def test_hero_and_streak_and_actions(full):
    assert full[1]["T2"].table["상품명"].tolist() == ["안트 상품3"]
    assert "안트 상품1" in full[1]["T4"].table["상품명"].tolist()
    t = full[1]["T5"].table.set_index("상품명")["판정"]
    assert t["안트 상품1"] == "유지·확대" and t["안트 상품2"] == "관찰 중" and t["안트 상품3"] == "되돌리기 검토"


def test_budget_shift_is_balanced(full):
    t = full[1]["D2"].table
    assert abs(t["주 광고비 조정"].sum()) < 1
    assert t["주 광고비 조정"].max() <= 180000 * P.MAX_UP / 4 + 1


def test_increase_that_failed_is_not_given_more():
    """S2에서 되돌리라고 한 상품에 D2가 예산을 더 주지 않는다."""
    def tw(s):
        if "A_상품" in s:
            s["A_상품"] = pd.DataFrame([_ad(2, 180000, 200000, 900), _ad(1, 260000, -80000, 150, "CPC 과다")], columns=HA)
    b = P.merge([P.load_part(make(k, tweak=tw), k) for k in P.KINDS])[0]
    d2 = P.run_all(b)[0]["D2"]
    assert not len(d2.table) or "안트 상품2" not in d2.table.loc[d2.table["방향"] == "늘리기", "상품명"].tolist()


def test_leaky_item_gets_no_more_budget():
    """T3에서 유입 대비 안 팔린다고 한 상품에 D2가 예산을 더 주지 않는다."""
    def tw(s):
        if "A_상품" in s:
            s["A_상품"] = pd.DataFrame([_ad(6, 180000, 200000, 900), _ad(1, 180000, 200000, 900), _ad(2, 260000, -80000, 150, "CPC 과다")], columns=HA)
    res = P.run_all(P.merge([P.load_part(make(k, tweak=tw), k) for k in P.KINDS])[0])[0]
    up = res["D2"].table.loc[res["D2"].table["방향"] == "늘리기", "상품명"].tolist()
    assert "안트 상품6" in res["T3"].table["상품명"].tolist() and up == ["안트 상품1"]


def test_board_one_action_each(full):
    b, res, p1 = full
    t, why = P.board(b, res, p1)
    assert not why and len(t) and t["상품명"].is_unique
    assert (t["다음 주 할 일"] != "").all()


def test_missing_days_are_reported_not_estimated():
    b = P.load_part(make("상품 손익", cov={-1: {"판매일수": 1}}))
    res, p1 = P.run_all(b)
    for k in ("S1", "S2", "S3", "S4"):
        assert not res[k].ok and "자료 부족" in res[k].summary[0]
    b = P.load_part(make("상품 손익", cov={-1: {"광고일수": 3}}))
    r = P.run_all(b)[0]
    assert r["S1"].ok and not r["S2"].ok and "광고 3/7일" in r["S2"].summary[0]


def test_estimated_traffic_not_used_for_weekly_change():
    b = P.load_part(make("트래픽 분석", cov={a: {"유입추정": "Y"} for a in WK}))
    r = P.run_all(b)[0]
    assert not r["T4"].ok
    assert "유입" not in {v["막힌단계"] for v in r["T1"].marks.values()}


def test_broken_traffic_week_does_not_make_actions():
    fs = [P.load_part(make(k, cov={0: {"유입자료": ""}}), k) for k in P.KINDS]
    b = P.merge(fs)[0]
    res, p1 = P.run_all(b)
    t, _ = P.board(b, res, p1)
    assert not res["T1"].ok
    assert not len(t) or not t["다음 주 할 일"].str.match(r"(조회|전환율) ").any()
    assert not len(t) or set(t["막힌 단계"]) == {"유입 자료 부족"}


def test_no_mixing():
    a, g = P.load_part(make("상품 손익"), "a"), P.load_part(make("트래픽 분석", acct="고네오"), "g")
    w = P.load_part(make("광고 점검", start="2026-11-30"), "w")
    assert len(P.merge([a, g, w])) == 3


def test_same_part_twice_uses_newest():
    old, new = P.load_part(make("상품 손익", made="2026-12-14T01:00:00Z"), "old"), P.load_part(make("상품 손익", made="2026-12-14T09:00:00Z"), "new")
    b = P.merge([new, old])
    assert len(b) == 1 and b[0].made["상품 손익"].startswith("2026-12-14T09") and b[0].notes


def test_channel_follows_the_tab_choice():
    fs = [P.load_part(make("상품 손익", ch="그로스")), P.load_part(make("광고 점검"))]
    assert P.merge(fs)[0].channel == "그로스"


def test_rocket_keyword_message():
    def tw(s):
        s["A_키워드"] = s["A_키워드"].iloc[:0]
        s["A_상품"]["채널"] = "로켓배송"
    r = P.run_all(P.load_part(make("광고 점검", tweak=tw)))[0]["D3"]
    assert r.ok and "로켓배송" in r.summary[0]


def test_empty_sheets_do_not_crash():
    for k in P.KINDS:
        b = P.load_part(make(k, tweak=lambda s: s.update({n: d.iloc[:0] for n, d in s.items() if n != "자료상태"})))
        for r in P.run_all(b)[0].values():
            assert "오류" not in r.summary[0], (r.key, r.summary)


def test_two_week_file():
    for k in P.KINDS:
        for r in P.run_all(P.load_part(make(k, n=2)))[0].values():
            assert "오류" not in r.summary[0], (r.key, r.summary)


def test_edited_file_is_refused():
    def tw(s):
        s.pop("P_옵션손익")
    with pytest.raises(ValueError, match="시트가 없습니다"):
        P.load_part(make("상품 손익", tweak=tw))


def test_wilson():
    lo, hi = P.wilson(5, 100)
    assert 0.02 < lo < 0.05 < hi < 0.1


def test_exports(full):
    b, res, _ = full
    meta = dict(format="고정 질문", files=["a.xlsx"], rows=1, filter="")
    assert export_excel.build(list(res.values()), b.sheets["자료상태"], {}, meta)[:2] == b"PK"
    assert export_pdf.build(list(res.values()), {}, meta)[:4] == b"%PDF"


REAL = glob.glob(os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "samples", "분석기용_*.xlsx"))


@pytest.mark.skipif(not REAL, reason="samples/에 분석기용 파일이 없음")
def test_real_files():
    for b in P.merge([P.load_part(open(f, "rb").read(), f) for f in REAL]):
        for ch in P.channels(b):
            for r in P.run_all(b, ch)[0].values():
                assert "오류" not in r.summary[0], (b.key, ch, r.key, r.summary)


# ---------- 유입 · 장바구니 · 결제 ----------
def _one(kind, tw):
    return P.load_part(make(kind, tweak=tw), kind)


def test_stage_table_shows_every_step(full):
    r = full[1]["T1"]
    for c in ("조회(최근 2주)", "장바구니 담은 수", "장바구니율", "담은 뒤 결제율", "주문", "구매 전환율", "비교 기준"):
        assert c in r.table and pd.api.types.is_numeric_dtype(r.table[c]) == (c != "비교 기준"), c
    assert [c["t"][:1] for c in r.panels.cols][:3] == ["①", "②", "③"]
    q = r.table.set_index("상품명").loc["안트 상품2"]
    assert q["장바구니율"] == pytest.approx(.1) and q["담은 뒤 결제율"] == pytest.approx(.2)
    assert len(r.weekly[r.weekly["상품명"] == "안트 상품2"]) == 4


def test_rocket_has_no_cart():
    """로켓배송은 장바구니 자료가 없다: 0%로 보이지 않고, 단계도 '전환'으로만 판정한다."""
    def tw(s):
        d = s["T_상품주차"]
        d["채널"], d["장바구니"], d["장바구니기준방문자"] = "로켓배송", 0, 0
        s["자료상태"]["채널"] = "로켓배송"
    r = P.run_all(_one("트래픽 분석", tw))[0]["T1"]
    assert "장바구니율" not in r.table and "로켓배송" in r.caution
    assert not {"장바구니", "결제"} & set(r.table["막힌 단계"])


def test_pay_rate_ignores_channels_without_cart():
    """로켓 주문이 그로스 장바구니의 결제율을 부풀리지 않는다."""
    def tw(s):
        d = s["T_상품주차"]
        k = d[d["상품명"] == "안트 상품2"].copy()
        k["채널"], k["장바구니"], k["장바구니기준방문자"], k["주문"] = "로켓배송", 0, 0, 500
        s["T_상품주차"] = pd.concat([d, k])
        s["자료상태"] = pd.concat([s["자료상태"], s["자료상태"].assign(채널="로켓배송")])
    t = P.run_all(_one("트래픽 분석", tw))[0]["T1"].stage.set_index("상품명")
    assert t.loc["안트 상품2", "pay"] == pytest.approx(.2)


def test_bench_uses_similar_price():
    x = pd.DataFrame([{"acct": "안트", "조회": 1000, "cvr": c, "cart": .1, "pay": .5, "aov": a} for a, c in [(10000, .08)] * 6 + [(100000, .02)] * 6 + [(400000, .01)]])
    y = P._bench(x)
    assert y.loc[0, "cvr_m"] == pytest.approx(.08) and y.loc[7, "cvr_m"] == pytest.approx(.02)
    assert y.loc[12, "cvr_m"] == pytest.approx(.02) and "가장 가까운" in y.loc[12, "ref"]


# ---------- 광고 이익 쏠림 ----------
def test_unlinked_cost_is_not_a_loss():
    """전환매출은 있는데 원가를 모르는 상품을 손해로 부르지 않는다. 공헌이익률을 알면 다시 계산한다."""
    def tw(s):
        a, b_, c = _ad(1, 100000, -80000, 600, "CPC 과다"), _ad(2, 100000, -60000, 700, "전환율 낮음"), _ad(3, 100000, -50000, 100, "전환율 낮음")
        for q in (a, b_):
            q[HA.index("손익미확인광고비")] = 5000
        a[HA.index("공헌이익률(%)")] = a[HA.index("손익분기ROAS(%)")] = None
        s["A_상품"] = pd.DataFrame([a, b_, c], columns=HA)
    r = P.run_all(_one("광고 점검", tw))[0]
    assert r["D1"].table["상품명"].tolist() == ["안트 상품3"]
    assert r["D1"].extra[1]["상품명"].tolist() == ["안트 상품1"]
    m = {k: v["광고원인"] for k, v in r["D1"].marks.items()}
    assert sorted(m.values()) == sorted(["원가·매출 없음", "정상", "전환율 낮음"])
    assert "안트 상품1" not in r["D2"].table.get("상품명", pd.Series(dtype=str)).tolist()


def test_formats():
    f = P.fmt_value
    assert (f(.1234, "p1"), f(480, "r0"), f(-.2, "s0"), f(None), f(1234.4), f(-.2)) == ("12.3%", "480%", "-20%", "-", "1,234", "0")


def test_excel_keeps_numbers(full):
    import openpyxl
    b, res, _ = full
    wb = openpyxl.load_workbook(io.BytesIO(export_excel.build(list(res.values()), b.sheets["자료상태"], {}, dict(format="x", files=["a"], rows=1, filter=""))))
    ws = next(w for w in wb if w.title.startswith("T1"))
    h = [c.value for c in ws[1]]
    c = ws.cell(2, h.index("장바구니율") + 1)
    assert isinstance(c.value, (int, float)) and c.number_format == "0.0%"
