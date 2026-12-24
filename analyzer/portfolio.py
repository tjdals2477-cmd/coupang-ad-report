"""선택과 집중 — 마트(DuckDB)에서 상품마다 결정·문제·다음 주 할 일을 만든다.

결정(포트폴리오)
  히어로 지키기 · 히어로 경보 · 육성 · 발굴 · 개선 · 축소·정리 · 유지
문제(진단) — 금액 영향(원/주) 순
  광고 후 적자 · 광고 손실 · 전환 하락 · 유입 감소 · 위너 낮음 · 마진 얇음 · 광고 의존 · 판매 연속 하락 · 원가 미연결
판정은 전부 규칙. 같은 함수를 지난주 기준으로 다시 돌려 승격·강등을 찾는다.
"""
from __future__ import annotations

import math

import numpy as np
import pandas as pd
import plotly.graph_objects as go

from .mart import Mart
from .weekly import _short, is_excluded
from .recipes import C_BAD, C_GOOD, C_LIGHT, C_MAIN, C_MID, C_WARN, Result, _fail, _layout, _man, extremes, rank_bars, text_pos

QUESTION = "이번 주 어느 상품에 집중하고, 어느 상품을 손보거나 정리하나?"

# 판정 기준 (바꾸기 쉽게 한곳에)
HERO_SHARE = 0.5          # 최근 4주 매출 누적 50% 안 = 히어로
GROW_RATE = 0.3           # 육성: 이전 대비 +30% 이상
GROW_MARGIN = 0.05        # 육성·발굴: 광고 후 이익률 5% 이상
GROW_MIN_SHARE = 0.003    # 육성: 4주 매출 비중 0.3% 이상
RISE_UNITS, RISE_ADD, RISE_RATIO = 5, 3, 1.5   # 발굴(급상승)
CUT_MIN_LOSS = 10000      # 축소·정리: 4주 손실 1만원 이상 (또는 비중 0.3% 이상)
GEM_CVR_X = 1.5           # 숨은 상품: 전환율이 계정 중앙값의 1.5배 이상
FIX_MIN_SHARE = 0.005     # 개선 대상: 4주 매출 비중 0.5% 이상
MIN_VIEWS = 100           # 전환·유입 판정 최소 조회

ORDER = ["히어로 경보", "축소·정리", "육성", "발굴", "개선", "히어로 지키기", "유지"]
COLOR = {"히어로 지키기": C_MAIN, "히어로 경보": C_BAD, "육성": C_GOOD, "발굴": "#7F77DD", "개선": C_WARN,
         "축소·정리": "#8a2d2d", "유지": C_LIGHT}
RANK = {"유지": 0, "발굴": 1, "개선": 1, "육성": 2, "히어로 지키기": 3, "히어로 경보": 3, "축소·정리": -1}

FEATURE_SQL = """
WITH wk AS (
  SELECT week_start, row_number() OVER (ORDER BY week_start DESC) - 1 AS ago
  FROM (SELECT DISTINCT week_start FROM fact_item_week
        WHERE week_start <= ?::DATE AND account IN (SELECT unnest(?)))
), f AS (
  SELECT i.*, wk.ago FROM fact_item_week i JOIN wk USING (week_start)
  WHERE wk.ago < 8 AND i.account IN (SELECT unnest(?))
), ad AS (
  SELECT a.item_key, sum(a.ad_spend) AS ad_spend4_detail, sum(a.ad_profit) AS ad_profit4,
         sum(a.ad_sales) AS ad_sales4, avg(a.breakeven_roas) AS be_roas, any_value(a.campaigns) AS campaigns
  FROM fact_ad_item_week a JOIN wk USING (week_start)
  WHERE wk.ago < 4 AND a.account IN (SELECT unnest(?))
  GROUP BY 1
)
SELECT f.item_key,
  any_value(f.account) AS account,
  arg_max(f.item_name, f.week_start) AS item_name,
  max(f.product_id) AS product_id, max(f.sku_id) AS sku_id, max(f.ecount_code) AS ecount_code,
  -- 기준 주
  coalesce(sum(gross_sales) FILTER (WHERE ago = 0), 0) AS s0,
  coalesce(sum(units)       FILTER (WHERE ago = 0), 0) AS u0,
  coalesce(sum(views)       FILTER (WHERE ago = 0), 0) AS v0,
  coalesce(sum(insight_orders) FILTER (WHERE ago = 0), 0) AS o0,
  coalesce(sum(profit_after_ad - coalesce(mkt_spend, 0)) FILTER (WHERE ago = 0), 0) AS p0,
  coalesce(sum(net_sales)   FILTER (WHERE ago = 0), 0) AS n0,
  coalesce(sum(ad_spend)    FILTER (WHERE ago = 0), 0) AS ad0,
  avg(winner_pct)           FILTER (WHERE ago = 0) AS win0,
  -- 이전 1~4주 합 (주 수로 나누는 건 파이썬에서)
  coalesce(sum(gross_sales) FILTER (WHERE ago BETWEEN 1 AND 4), 0) AS s_p,
  coalesce(sum(units)       FILTER (WHERE ago BETWEEN 1 AND 4), 0) AS u_p,
  coalesce(sum(views)       FILTER (WHERE ago BETWEEN 1 AND 4), 0) AS v_p,
  coalesce(sum(insight_orders) FILTER (WHERE ago BETWEEN 1 AND 4), 0) AS o_p,
  coalesce(sum(profit_after_ad - coalesce(mkt_spend, 0)) FILTER (WHERE ago BETWEEN 1 AND 4), 0) AS p_p,
  avg(winner_pct)           FILTER (WHERE ago BETWEEN 1 AND 4) AS win_p,
  -- 최근 4주(0~3) 합
  coalesce(sum(gross_sales) FILTER (WHERE ago < 4), 0) AS s4,
  coalesce(sum(net_sales)   FILTER (WHERE ago < 4), 0) AS n4,
  coalesce(sum(units)       FILTER (WHERE ago < 4), 0) AS u4,
  coalesce(sum(views)       FILTER (WHERE ago < 4), 0) AS v4,
  coalesce(sum(insight_orders) FILTER (WHERE ago < 4), 0) AS o4,
  coalesce(sum(contribution) FILTER (WHERE ago < 4), 0) AS c4,
  coalesce(sum(profit_after_ad - coalesce(mkt_spend, 0)) FILTER (WHERE ago < 4), 0) AS p4,
  coalesce(sum(ad_spend)    FILTER (WHERE ago < 4), 0) AS ad4,
  coalesce(sum(mkt_spend)   FILTER (WHERE ago < 4), 0) AS mk4,
  coalesce(sum(cogs)        FILTER (WHERE ago < 4), 0) AS cogs4,
  count(*) FILTER (WHERE ago < 4 AND gross_sales > 0 AND profit_after_ad - coalesce(mkt_spend, 0) < 0) AS neg_weeks4,
  count(*) FILTER (WHERE ago < 4 AND gross_sales > 0) AS sale_weeks4,
  -- 그 전 4주(4~7) 매출
  coalesce(sum(gross_sales) FILTER (WHERE ago BETWEEN 4 AND 7), 0) AS s4b,
  -- 주별 판매량 (최근 → 과거)
  list(units ORDER BY ago) AS units_seq, list(ago ORDER BY ago) AS ago_seq,
  any_value(ad.ad_profit4) AS ad_profit4, any_value(ad.ad_sales4) AS ad_sales4,
  any_value(ad.be_roas) AS be_roas, any_value(ad.campaigns) AS campaigns
FROM f LEFT JOIN ad USING (item_key)
GROUP BY f.item_key
"""


LABELS = {"히어로 경보": 3, "축소·정리": 2, "육성": 2, "히어로 지키기": 0, "발굴": 1, "개선": 1, "유지": 0}


def features(m: Mart, as_of, accounts: list[str], ad4: pd.DataFrame | None = None) -> tuple[pd.DataFrame, int]:
    """ad4: 상품별 최근 4주 광고 손익(분석기용 파일 A_상품). 있으면 기준 주 한 주치 광고 손익 대신 쓴다."""
    d = m.q(FEATURE_SQL, [str(as_of), accounts, accounts, accounts])
    if ad4 is not None and len(ad4):
        cols = [c for c in ad4.columns if c != "item_key"]
        x = ad4.set_index("item_key")[cols].reindex(d["item_key"])
        for c in cols:
            d[c] = x[c].to_numpy()
    d = d[~is_excluded(d["item_key"])].reset_index(drop=True)  # 원가마스터 관리 제외 옵션
    nw = len([w for w in m.weeks(accounts) if w <= pd.to_datetime(as_of).date()])
    nprev = max(min(nw - 1, 4), 1)
    n4 = min(nw, 4)
    for c in ("s_p", "u_p", "v_p", "o_p", "p_p"):
        d[c + "_avg"] = d[c] / nprev
    d["n4w"] = n4
    d["nweeks"] = nw

    # 판매량 순서열 (빠진 주 = 0) → 연속 증가/감소
    def seq(r):
        s = dict(zip(r["ago_seq"], r["units_seq"]))
        return [float(s.get(i, 0) or 0) for i in range(min(nw, 8))]
    sq = d.apply(seq, axis=1)
    d["up_streak"] = sq.map(lambda s: _streak(s, 1))
    d["down_streak"] = sq.map(lambda s: _streak(s, -1))
    d["trend"] = sq.map(lambda s: list(reversed(s)))  # 오래된 주 → 기준 주 판매량
    d = d.drop(columns=["units_seq", "ago_seq"])

    tot4 = d["s4"].clip(lower=0).sum()
    d["share4"] = d["s4"] / tot4 if tot4 else 0
    d = d.sort_values("s4", ascending=False).reset_index(drop=True)
    d["cum_before"] = d["share4"].cumsum() - d["share4"]
    d["cost_known"] = d["cogs4"] > 0
    d["margin4"] = np.where(d["cost_known"] & (d["n4"] > 0), d["p4"] / d["n4"].replace(0, np.nan), np.nan)
    d["cm4"] = np.where(d["cost_known"] & (d["n4"] > 0), d["c4"] / d["n4"].replace(0, np.nan), np.nan)
    d["adr4"] = d["ad4"] / d["s4"].replace(0, np.nan)
    d["growth"] = np.where(d["s_p_avg"] > 0, d["s0"] / d["s_p_avg"].replace(0, np.nan) - 1, np.nan)
    d["growth4"] = np.where((nw >= 8) & (d["s4b"] > 0), d["s4"] / d["s4b"].replace(0, np.nan) - 1, d["growth"])
    d["cvr0"] = d["o0"] / d["v0"].replace(0, np.nan)
    d["cvr_p"] = d["o_p"] / d["v_p"].replace(0, np.nan)
    d["cvr4"] = d["o4"] / d["v4"].replace(0, np.nan)
    d["aov"] = (d["s4"] / d["o4"].replace(0, np.nan)).fillna(d["s4"] / d["u4"].replace(0, np.nan))
    d["unit_profit"] = d["p4"] / d["u4"].replace(0, np.nan)
    return d, nw


def _streak(s: list[float], sign: int) -> int:
    """s[0]=기준 주, s[1]=1주 전 … 기준 주부터 거꾸로 연속 증가(1)/감소(-1) 주 수."""
    k = 0
    for i in range(len(s) - 1):
        if (s[i] - s[i + 1]) * sign > 0:
            k += 1
        else:
            break
    return k


def _f(x) -> bool:
    return x is not None and not (isinstance(x, float) and math.isnan(x))


def problems(r, cvr_med: float) -> list[dict]:
    """상품 하나의 문제 목록. impact = 원/주 (매출 영향은 공헌이익률을 곱해 이익으로 환산)."""
    out = []
    cm = r["cm4"] if _f(r["cm4"]) and r["cm4"] > 0 else 0.2
    n4w = max(r["n4w"], 1)
    if not r["cost_known"] and r["s4"] > 0:
        out.append(dict(p="원가 미연결", impact=0, fix="원가마스터 '옵션 원가'에 옵션 추가(원가 키·대표 코드·구성 수량) → 운영 성과 관리에 다시 올리기 · 안 파는 옵션은 '관리 제외 옵션' 시트로", check="원가 연결 후 이익 판정"))
    mk = r.get("mk4", 0) or 0
    if r["cost_known"] and r["p4"] < 0:
        loss = -r["p4"] / n4w
        if mk > 0 and r["p4"] + mk >= 0:
            out.append(dict(p="마케팅비 미회수", impact=loss,
                            fix=f"광고까지는 남지만 외부 마케팅비(4주 {_man(mk)})를 못 벌어들임 → 운영 성과 관리 '마케팅비' 탭에서 유형별 효율 확인, 효율 낮은 집행 중단",
                            check="마케팅 후 이익 0원 이상"))
        elif r["ad4"] > 0 and r["c4"] > 0:
            out.append(dict(p="광고 후 적자", impact=loss, fix=f"광고비가 공헌이익보다 큼 → 손해 캠페인·키워드 감액 (4주 광고비 {_man(r['ad4'])})",
                            check="광고 후 이익 0원 이상"))
        else:
            out.append(dict(p="팔수록 손해", impact=loss, fix="공헌이익부터 적자 → 판매가·원가·쿠폰·물류비 확인", check="공헌이익률 0% 이상"))
    if _f(r["ad_profit4"]) and r["ad_profit4"] < -10000 and not any(x["p"] == "광고 후 적자" for x in out):
        be = f" (손익분기 ROAS {r['be_roas']:,.0f}%)" if _f(r["be_roas"]) else ""
        out.append(dict(p="광고 손실", impact=-r["ad_profit4"] / n4w, fix=f"광고 자체가 손해{be} → 목표ROAS 올리기·제외 키워드",
                        check="광고이익 0원 이상"))
    if r["v0"] >= MIN_VIEWS and _f(r["cvr0"]) and _f(r["cvr_p"]) and r["cvr0"] < r["cvr_p"] * 0.8 and _f(r["aov"]):
        imp = (r["cvr_p"] - r["cvr0"]) * r["v0"] * r["aov"] * cm
        win = " · 아이템위너 확인" if _f(r["win0"]) and r["win0"] < 90 else ""
        out.append(dict(p="전환 하락", impact=imp, fix=f"전환율 {r['cvr_p']*100:.1f}% → {r['cvr0']*100:.1f}% → 가격·쿠폰·리뷰·품절 확인{win}",
                        check=f"전환율 {r['cvr_p']*100:.1f}% 회복"))
    if r["v_p_avg"] >= MIN_VIEWS and r["v0"] < r["v_p_avg"] * 0.75 and _f(r["aov"]):
        c = r["cvr_p"] if _f(r["cvr_p"]) else (r["cvr4"] if _f(r["cvr4"]) else 0)
        imp = (r["v_p_avg"] - r["v0"]) * c * r["aov"] * cm
        out.append(dict(p="유입 감소", impact=imp, fix=f"조회 {r['v_p_avg']:,.0f} → {r['v0']:,.0f} → 광고 노출·검색 순위·품절 확인",
                        check=f"조회 {r['v_p_avg']:,.0f} 회복"))
    if _f(r["win0"]) and r["win0"] < 80 and r["s4"] > 0:
        out.append(dict(p="위너 낮음", impact=r["s0"] * (1 - r["win0"] / 100) * cm, fix=f"아이템위너 {r['win0']:.0f}% → 경쟁 판매자 가격 확인",
                        check="아이템위너 90% 이상"))
    if r["cost_known"] and _f(r["cm4"]) and 0 <= r["cm4"] < 0.1 and r["s4"] > 0:
        out.append(dict(p="마진 얇음", impact=0, fix=f"공헌이익률 {r['cm4']*100:.1f}% → 판매가·원가 재검토", check="공헌이익률 10% 이상"))
    if _f(r["adr4"]) and r["adr4"] >= 0.25 and r["s4"] > 0 and (not _f(r["margin4"]) or r["margin4"] < 0.1):
        out.append(dict(p="광고 의존", impact=0, fix=f"광고비율 {r['adr4']*100:.0f}% → 자연 유입(검색 순위·리뷰) 키우기", check="광고비율 20% 이하"))
    if r["down_streak"] >= 2 and r["u_p_avg"] >= 5:
        out.append(dict(p="판매 연속 하락", impact=0, fix=f"{r['down_streak']}주 연속 판매량 감소 → 원인(유입·전환) 확인",
                        check="판매량 반등"))
    return sorted(out, key=lambda x: -x["impact"])


def decide(d: pd.DataFrame) -> pd.DataFrame:
    d = d.copy()
    has = d[(d["v4"] >= MIN_VIEWS) & d["cvr4"].notna()]
    cvr_med = float(has["cvr4"].median()) if len(has) else np.nan
    v_med = float(d.loc[d["v4"] > 0, "v4"].median()) if (d["v4"] > 0).any() else 0
    dec, why, probs = [], [], []
    for _, r in d.iterrows():
        pr = problems(r, cvr_med)
        names = [x["p"] for x in pr]
        hero = r["cum_before"] < HERO_SHARE and r["share4"] >= 0.02 and r["s0"] > 0
        loss_ok = _f(r["margin4"])
        rise = (r["u0"] >= RISE_UNITS and r["u0"] - r["u_p_avg"] >= RISE_ADD
                and (r["u_p_avg"] == 0 or r["u0"] >= r["u_p_avg"] * RISE_RATIO))
        gem = (r["v4"] >= 30 and _f(cvr_med) and _f(r["cvr4"]) and r["cvr4"] >= cvr_med * GEM_CVR_X
               and r["v4"] <= v_med and r["o4"] >= 3 and (not loss_ok or r["margin4"] >= GROW_MARGIN))
        g = r["growth4"] if _f(r["growth4"]) else r["growth"]
        if hero:
            bad = (loss_ok and r["margin4"] < 0) or (r["down_streak"] >= 2 and _f(r["growth"]) and r["growth"] <= -0.15) \
                  or (_f(r["growth"]) and r["growth"] <= -0.25)
            if bad:
                dec.append("히어로 경보")
                why.append(f"매출 상위 · 전주 평균 대비 {_sg(r['growth'])}" + (f" · {r['down_streak']}주 연속 감소" if r["down_streak"] >= 2 else "")
                           + (" · 광고 후 적자" if loss_ok and r["margin4"] < 0 else ""))
            else:
                dec.append("히어로 지키기")
                why.append(f"4주 매출 비중 {r['share4']*100:.1f}% · 광고 후 이익률 {_pc(r['margin4'])}")
        elif loss_ok and r["margin4"] < 0 and r["neg_weeks4"] >= 3 and not (_f(g) and g >= GROW_RATE) \
                and (-r["p4"] >= CUT_MIN_LOSS or r["share4"] >= GROW_MIN_SHARE):
            dec.append("축소·정리")
            why.append(f"최근 4주 중 {r['neg_weeks4']}주 광고 후 적자 · 4주 손실 {_man(-r['p4'])}")
        elif _f(g) and g >= GROW_RATE and r["up_streak"] >= 1 and loss_ok and r["margin4"] >= GROW_MARGIN \
                and r["share4"] >= GROW_MIN_SHARE:
            dec.append("육성")
            why.append(f"매출 {_sg(g)} · {r['up_streak']}주 연속 증가 · 광고 후 이익률 {_pc(r['margin4'])}")
        elif (rise or gem) and (not loss_ok or r["margin4"] >= 0.03):
            dec.append("발굴")
            if rise:
                why.append(f"판매량 {r['u_p_avg']:,.1f} → {r['u0']:,.0f}개 급상승")
            else:
                why.append(f"전환율 {_pc(r['cvr4'])} (중앙값 {_pc(cvr_med)}의 {r['cvr4']/cvr_med:.1f}배)인데 조회 {r['v4']:,.0f}로 적음 → 숨은 상품")
        elif r["share4"] >= FIX_MIN_SHARE and any(x["impact"] > 0 or x["p"] in ("마진 얇음", "광고 의존", "판매 연속 하락") for x in pr
                                                  if x["p"] != "원가 미연결"):
            dec.append("개선")
            why.append(" · ".join(names[:2]))
        else:
            dec.append("유지")
            why.append("")
        probs.append(pr)
    d["decision"] = dec
    d["why"] = why
    d["problems"] = probs
    d.attrs["cvr_med"] = cvr_med
    return d


def _sg(x) -> str:
    return "-" if not _f(x) else f"{'+' if x >= 0 else '−'}{abs(x)*100:.0f}%"


def _pc(x, k=1) -> str:
    return "-" if not _f(x) else f"{x*100:.{k}f}%"


def plan(d: pd.DataFrame) -> pd.DataFrame:
    """결정별 다음 주 할 일. effect = 원/주 추정 (가정은 근거에 적는다)."""
    rows = []
    for _, r in d.iterrows():
        dc, pr = r["decision"], r["problems"]
        top = next((x for x in pr if x["impact"] > 0), pr[0] if pr else None)
        nm = r["item_name"]
        if dc == "히어로 경보":
            if top:
                rows.append(dict(결정=dc, 상품명=nm, 할일=top["fix"], 근거=r["why"], 효과=top["impact"], 확인=top["check"]))
            else:
                gap = max(r["s_p_avg"] - r["s0"], 0) * (r["cm4"] if _f(r["cm4"]) else 0.2)
                rows.append(dict(결정=dc, 상품명=nm, 할일="매출 감소 원인 점검: 재고·가격·위너·광고 노출", 근거=r["why"], 효과=gap,
                                 확인=f"매출 {_man(r['s_p_avg'])} 회복"))
        elif dc == "축소·정리":
            save = -r["p4"] / max(r["n4w"], 1)
            mk = r.get("mk4", 0) or 0
            if mk > 0 and r["p4"] + mk >= 0:
                act, chk = f"외부 마케팅 중단·축소 (4주 {_man(mk)}) · 효율 좋은 유형만 남기기", "마케팅 후 이익 0원 이상"
            else:
                act = "광고 중단 또는 목표ROAS 상향" if r["ad4"] > 0 and r["c4"] > 0 else "가격 인상 검토 · 안 되면 재고 소진 후 정리"
                chk = "광고 후 이익 0원 이상"
            rows.append(dict(결정=dc, 상품명=nm, 할일=act, 근거=r["why"], 효과=save, 확인=chk))
        elif dc == "육성":
            tgt = math.ceil(r["u0"] * 1.3)
            up = (tgt - r["u0"]) * (r["unit_profit"] if _f(r["unit_profit"]) and r["unit_profit"] > 0 else 0)
            rows.append(dict(결정=dc, 상품명=nm, 할일=f"재고 확보 · 예산 단계 증액 · 키워드 확장 → 주 {r['u0']:,.0f} → {tgt:,}개 목표",
                             근거=r["why"], 효과=up, 확인=f"판매량 {tgt:,}개 · 광고 후 이익률 {GROW_MARGIN*100:.0f}% 이상"))
        elif dc == "발굴":
            unit = r["unit_profit"] if _f(r["unit_profit"]) and r["unit_profit"] > 0 else 0
            add = max(r["u0"], r["u4"] / max(r["n4w"], 1)) * 0.5
            rows.append(dict(결정=dc, 상품명=nm, 할일="유입 테스트 2주: 전용 캠페인 또는 키워드 추가 · 썸네일 점검",
                             근거=r["why"], 효과=add * unit, 확인="조회 +50% 이상 · 전환율 유지"))
        elif dc == "개선" and top:
            rows.append(dict(결정=dc, 상품명=nm, 할일=top["fix"], 근거=r["why"], 효과=top["impact"], 확인=top["check"]))
        elif dc == "히어로 지키기" and top and top["impact"] > 0:
            rows.append(dict(결정=dc, 상품명=nm, 할일=top["fix"], 근거=f"{r['why']} · {top['p']}", 효과=top["impact"], 확인=top["check"]))
        if rows and rows[-1]["상품명"] == nm:
            rows[-1].update(계정=r["account"], item_key=r["item_key"], 추세=r["trend"],
                            ID=" · ".join(f"{k} {v}" for k, v in (("등록상품ID", r["product_id"]), ("SKU", r["sku_id"]),
                                                                  ("이카운트", r["ecount_code"])) if v))
    p = pd.DataFrame(rows)
    if p.empty:
        return p
    p = p.sort_values("효과", ascending=False).reset_index(drop=True)
    p.insert(0, "순위", range(1, len(p) + 1))
    return p


def transitions(now: pd.DataFrame, before: pd.DataFrame | None) -> pd.DataFrame:
    if before is None or before.empty:
        return pd.DataFrame()
    b = before.set_index("item_key")["decision"]
    rows = []
    for _, r in now.iterrows():
        o = b.get(r["item_key"])
        n = r["decision"]
        if o is None or o == n:
            continue
        if n in ("히어로 경보", "축소·정리") or RANK.get(n, 0) < RANK.get(o, 0):
            arrow = "▼"
        elif RANK.get(n, 0) > RANK.get(o, 0):
            arrow = "▲"
        else:
            continue
        if {o, n} <= {"유지", "개선"} or (n == "유지" and o in ("발굴", "개선")):
            continue
        rows.append({"": arrow, "상품명": r["item_name"], "계정": r["account"], "지난주": o, "이번 주": n, "근거": r["why"],
                     "_s": r["s4"]})
    t = pd.DataFrame(rows)
    if t.empty:
        return t
    return t.sort_values(["", "_s"], ascending=[False, False]).drop(columns="_s").reset_index(drop=True)


def _flow_fig(tr: pd.DataFrame) -> go.Figure | None:
    """지난주 단계 → 이번 주 단계 이동 (바뀐 상품만)."""
    if tr is None or tr.empty:
        return None
    g = tr.groupby(["지난주", "이번 주"]).size().reset_index(name="n")
    left = [k for k in ORDER if k in set(g["지난주"])]
    right = [k for k in ORDER if k in set(g["이번 주"])]
    labels = [f"{k}" for k in left] + [f"{k} " for k in right]  # 뒤 공백으로 좌우 구분
    li = {k: i for i, k in enumerate(left)}
    ri = {k: len(left) + i for i, k in enumerate(right)}

    def rgba(h, a):
        h = h.lstrip("#")
        return f"rgba({int(h[0:2], 16)},{int(h[2:4], 16)},{int(h[4:6], 16)},{a})"
    up = {(o, n) for o, n, a in zip(tr["지난주"], tr["이번 주"], tr[""]) if a == "▲"}
    fig = go.Figure(go.Sankey(
        arrangement="snap",
        node=dict(label=[f"{k.strip()} {int(g.loc[g['지난주'] == k, 'n'].sum())}" for k in left]
                  + [f"{k} {int(g.loc[g['이번 주'] == k, 'n'].sum())}" for k in right],
                  color=[COLOR[k] for k in left] + [COLOR[k] for k in right], pad=18, thickness=16,
                  line=dict(color="#fff", width=1)),
        link=dict(source=[li[o] for o in g["지난주"]], target=[ri[n] for n in g["이번 주"]], value=list(g["n"]),
                  color=[rgba("#0F8A5F" if (o, n) in up else "#C0392B", .28) for o, n in zip(g["지난주"], g["이번 주"])],
                  hovertemplate="%{source.label} → %{target.label}: %{value}개<extra></extra>")))
    _layout(fig, max(260, 46 * max(len(left), len(right)) + 80))
    fig.update_layout(margin=dict(l=10, r=10, t=36, b=10),
                      annotations=[dict(text="지난주", x=0, y=1.08, xref="paper", yref="paper", showarrow=False, font=dict(color=C_MID)),
                                   dict(text="이번 주", x=1, y=1.08, xref="paper", yref="paper", showarrow=False, xanchor="right",
                                        font=dict(color=C_MID))])
    return fig


def _p1_fig(v: pd.DataFrame, d: pd.DataFrame, label_all: bool) -> go.Figure:
    fig = go.Figure()
    mx = max(v["s4"].max(), 1) if len(v) else 1
    for dc in ORDER:
        x = v[v["decision"] == dc]
        if x.empty:
            continue
        nlab = len(x) if label_all else LABELS.get(dc, 0)
        lab = [_short(a) if i < nlab else "" for i, a in enumerate(x["item_name"])]
        fig.add_trace(go.Scatter(
            x=x["gx"], y=x["my"], mode="markers+text", name=f"{dc} {len(d[d['decision'] == dc])}", text=lab,
            textposition=text_pos(x["gx"]) if label_all else "top center", textfont=dict(size=11 if label_all else 10),
            marker=dict(size=np.sqrt(x["s4"].clip(lower=0) / mx) * 40 + 9, color=COLOR[dc], opacity=.85,
                        line=dict(color="#fff", width=1)),
            customdata=np.stack([x["item_name"], x["s4"], x["why"]], axis=-1),
            hovertemplate="%{customdata[0]}<br>4주 매출 %{customdata[1]:,.0f}원<br>%{customdata[2]}<extra></extra>"))
    fig.add_hline(y=0, line=dict(color=C_MID, dash="dot"))
    fig.add_vline(x=0, line=dict(color=C_MID, dash="dot"))
    _layout(fig, 480, xaxis=dict(title="매출 성장률(%) — 이전 대비"), yaxis=dict(title="광고 후 이익률(%) — 최근 4주"))
    fig.update_layout(legend=dict(orientation="h", y=-0.16), margin=dict(t=20, b=80))
    return fig


def p1_portfolio(m: Mart, as_of, accounts: list[str], scope: str = "", ad4: pd.DataFrame | None = None) -> Result:
    d, nw = features(m, as_of, accounts, ad4)
    if d.empty or d["s4"].sum() <= 0:
        return _fail("P1", QUESTION, "상품 매출 자료가 없습니다.")
    d = decide(d)
    weeks = [w for w in m.weeks(accounts) if w <= pd.to_datetime(as_of).date()]
    before = None
    if len(weeks) >= 3:
        bd, _ = features(m, weeks[-2], accounts)
        before = decide(bd) if len(bd) else None
    tr = transitions(d, before)
    pl = plan(d)

    # 차트: 성장 × 광고 후 이익률. 상품이 많으면 효율(광고 후 이익률) 상위·하위만
    v = d[d["s4"] > 0].copy()
    v["gx"] = (v["growth4"].where(v["growth4"].notna(), v["growth"]).clip(-1, 2) * 100).fillna(0)
    v["my"] = (v["margin4"] * 100).clip(-60, 60)
    focus, cut = extremes(v, "margin4", eligible=v["share4"] >= FIX_MIN_SHARE)
    if cut:
        f = focus[focus["margin4"].notna()]
        fig = rank_bars([_short(x, 18) for x in f["item_name"]], f["margin4"] * 100, [COLOR[x] for x in f["decision"]],
                        [f"{m*100:.1f}% · {_man(s4)} · {dc}" for m, s4, dc in zip(f["margin4"], f["s4"], f["decision"])],
                        [f"{n}<br>{w}" for n, w in zip(f["item_name"], f["why"])],
                        title=f"효율(광고 후 이익률, 최근 4주) 상위 {(f['_end'] == '상위').sum()} · 하위 {(f['_end'] == '하위').sum()}"
                              f"<br>매출 비중 {FIX_MIN_SHARE*100:.1f}% 이상 {int((v['share4'] >= FIX_MIN_SHARE).sum())}개 중 · 막대 옆: 이익률 · 4주 매출 · 결정",
                        xtitle="광고 후 이익률")
    else:
        fig = _p1_fig(focus, d, label_all=True)

    cnt = d["decision"].value_counts()
    share = d.groupby("decision")["s4"].sum() / d["s4"].clip(lower=0).sum()
    summary = []
    line = " · ".join(f"{k} {cnt[k]}" for k in ORDER if cnt.get(k) and k != "유지")
    summary.append(f"{len(d)}개 상품 중 {line} (나머지 유지 {cnt.get('유지', 0)})")
    if cnt.get("히어로 지키기", 0) + cnt.get("히어로 경보", 0):
        hs = share.get("히어로 지키기", 0) + share.get("히어로 경보", 0)
        summary.append(f"히어로 {cnt.get('히어로 지키기', 0) + cnt.get('히어로 경보', 0)}개가 4주 매출의 {hs*100:.0f}%")
    if len(pl):
        tot = pl["효과"].sum()
        summary.append(f"다음 주 할 일 {len(pl)}개 · 추정 효과 합 주 {_man(tot)} (이익 기준)")
    if len(tr):
        up_, dn_ = (tr[""] == "▲").sum(), (tr[""] == "▼").sum()
        summary.append(f"지난주 대비 승격 {up_} · 강등 {dn_}")
    actions = [f"{r['상품명'][:28]}: {r['할일']}" for _, r in pl.head(3).iterrows()]

    tbl = d[d["decision"] != "유지"].copy()
    tbl["_o"] = tbl["decision"].map({k: i for i, k in enumerate(ORDER)})
    tbl = tbl.sort_values(["_o", "s4"], ascending=[True, False])
    board = pd.DataFrame({
        "결정": tbl["decision"], "계정": tbl["account"], "상품명": tbl["item_name"],
        "ID": [" · ".join(f"{k} {v}" for k, v in (("등록상품ID", a), ("SKU", b), ("이카운트", c)) if v)
               for a, b, c in zip(tbl["product_id"], tbl["sku_id"], tbl["ecount_code"])],
        "근거": tbl["why"],
        "문제": tbl["problems"].map(lambda ps: " · ".join(x["p"] for x in ps[:3])),
        "4주 매출": tbl["s4"], "비중": tbl["share4"].map(_pc), "성장": tbl["growth"].map(_sg),
        "광고 후 이익률": tbl["margin4"].map(_pc), "광고비율": tbl["adr4"].map(lambda x: _pc(x, 0)),
        "마케팅비(4주)": tbl["mk4"],
        "전환율": tbl["cvr0"].map(lambda x: _pc(x, 2)), "판매량": tbl["u0"], "판매량 추세": tbl["trend"], "아이템위너": tbl["win0"].map(lambda x: "-" if not _f(x) else f"{x:.0f}%"),
    }).reset_index(drop=True)
    if not board["마케팅비(4주)"].fillna(0).any():
        board = board.drop(columns=["마케팅비(4주)"])

    facts = {"상품수": len(d), "판정수": cnt.to_dict(), "주수": nw, "전환율중앙값": round(d.attrs["cvr_med"], 4) if _f(d.attrs["cvr_med"]) else None,
             "액션플랜": pl.drop(columns=["item_key", "추세"], errors="ignore").head(10).round(0).to_dict("records") if len(pl) else [],
             "승격강등": tr.head(10).to_dict("records") if len(tr) else []}
    caution = (f"이력 {nw}주 기준. 히어로 = 4주 매출 누적 {HERO_SHARE*100:.0f}% 안 · 비중 2% 이상. "
               f"육성 = 성장 +{GROW_RATE*100:.0f}% 이상 · 증가 중 · 광고 후 이익률 {GROW_MARGIN*100:.0f}% 이상. "
               "축소·정리 = 4주 중 3주 이상 광고 후 적자. 효과는 매출 영향 × 공헌이익률로 낸 추정치입니다.")
    if d["mk4"].sum() > 0:
        caution += " 운영 성과 관리 '마케팅비' 탭에 입력한 외부 마케팅비(트래픽·체험단 등)가 있는 상품은 '광고 후 이익'에서 그 비용까지 뺀 값으로 판정합니다."
    if nw < 4:
        caution = f"이력이 {nw}주뿐이라 판정이 흔들릴 수 있습니다. " + caution
    def _txt(df: pd.DataFrame) -> pd.DataFrame:  # 엑셀용: 추세 목록 → 글자
        df = df.copy()
        for c in ("추세", "판매량 추세"):
            if c in df:
                df[c] = df[c].map(lambda v: " → ".join(f"{x:,.0f}" for x in v) if isinstance(v, list) else v)
        return df
    sheets = {"P1_액션플랜": _txt(pl.drop(columns=["item_key"], errors="ignore")), "P1_선택과집중": _txt(board)}
    if len(tr):
        sheets["P1_승격강등"] = tr
    r = Result("P1", QUESTION, f"{scope or '전체'} 선택과 집중", fig, board, facts, summary, actions, caution, sheets=sheets)
    r.plan, r.trans, r.data = pl, tr, d
    r.fig_flow = _flow_fig(tr)
    # 결정별 요약 (카드·구성 막대용)
    tot = d["s4"].clip(lower=0).sum() or 1
    prevc = before["decision"].value_counts() if before is not None else None
    st_ = []
    for k in ORDER:
        x = d[d["decision"] == k]
        if x.empty and (prevc is None or not prevc.get(k)):
            continue
        st_.append({"결정": k, "상품수": len(x), "매출비중": x["s4"].clip(lower=0).sum() / tot,
                    "4주매출": x["s4"].sum(), "4주광고후이익": x["p4"].sum(),
                    "지난주상품수": int(prevc.get(k, 0)) if prevc is not None else None,
                    "할일수": int((pl["결정"] == k).sum()) if len(pl) else 0,
                    "효과합": float(pl.loc[pl["결정"] == k, "효과"].sum()) if len(pl) else 0.0})
    r.stats = pd.DataFrame(st_)
    r.fig_all = _p1_fig(v[(v["decision"] != "유지") | (v.index < 25)], d, label_all=False) if cut else None
    return r
