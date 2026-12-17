"""광고 심층 분석 (A1~A7) — 쿠팡 광고 보고서(Wing 원본 또는 ⑤ 광고보고서 .xlsm의 raw 시트) 전용.

판단 기준(CLAUDE.md §2와 같음)
- 비율 지표는 모두 합계 ÷ 합계. CVR = 총 주문수(14일) ÷ 클릭, ROAS = 총 전환매출액(14일) ÷ 광고비.
- 손익 판정은 사용자가 넣은 손익분기 ROAS 하나로 한다(be, % 단위. 예: 400).
  추정 광고 손익 = 광고 매출 ÷ 손익분기 ROAS − 광고비  (손익분기 ROAS = 1 ÷ 광고 전 이익률)
- 클릭 min_clicks(기본 10) 미만은 표본 부족으로 판정하지 않는다.
계산·차트는 규칙으로 만들고, AI는 이 결과(facts)만 받아 해석한다.
"""
from __future__ import annotations

import numpy as np
import pandas as pd
import plotly.graph_objects as go

from .link import _col, _to_date
from .recipes import C_BAD, C_GOOD, C_LIGHT, C_MAIN, C_MID, C_WARN, Result, _fail, _layout, _man, short_names

COLS = dict(date="날짜", camp=("캠페인명", "캠페인"), adgroup="광고그룹", place="광고 노출 지면", kw="키워드",
            oid="광고집행 옵션ID", oname="광고집행 상품명", coid="광고전환매출발생 옵션ID", cname="광고전환매출발생 상품명",
            imp="노출수", clk="클릭수", cost="광고비", ord="총 주문수(14일)", qty="총 판매수량(14일)",
            rev="총 전환매출액(14일)", drev="직접 전환매출액(14일)", rev1="총 전환매출액(1일)", ord1="총 주문수(1일)")
CVR_TARGET = 0.06   # 상품·캠페인 최저 전환율 목표 (CLAUDE.md §2)
NUM = ("imp", "clk", "cost", "ord", "qty", "rev", "drev", "rev1", "ord1")

CATALOG = {
    "A1": "캠페인 손익 판정",
    "A2": "지면(검색·비검색·외부) 효율",
    "A3": "키워드 등급 · 누수 키워드",
    "A4": "교차 전환 (광고가 실제로 판 상품)",
    "A5": "일자별 이상치",
    "A6": "전환 지연 (1일 vs 14일)",
    "A7": "종합 액션 리스트",
}
QUESTIONS = {
    "A1": "어느 캠페인이 돈을 벌고, 어느 캠페인이 잃고 있나?",
    "A2": "검색·비검색·외부 지면 중 어디서 광고비가 새나?",
    "A3": "끊어야 할 키워드와 키워야 할 키워드는?",
    "A4": "광고한 상품이 실제로 무엇을 팔아 주고 있나?",
    "A5": "언제 효율이 무너졌나?",
    "A6": "최근 성과를 지금 판단해도 되나?",
    "A7": "그래서 이번 주에 무엇부터 해야 하나?",
}


def _first_col(df: pd.DataFrame, names) -> str | None:
    for n in (names if isinstance(names, tuple) else (names,)):
        c = _col(df, n)
        if c:
            return c
    return None


def prepare(raw: pd.DataFrame) -> pd.DataFrame:
    """광고 원본 → 표준 열. 없는 열은 0/빈칸."""
    out = pd.DataFrame(index=raw.index)
    for k, names in COLS.items():
        c = _first_col(raw, names)
        if k in NUM:
            out[k] = pd.to_numeric(raw[c], errors="coerce").fillna(0) if c else 0.0
        elif k == "date":
            out[k] = pd.to_datetime(raw[c].map(_to_date), errors="coerce") if c else pd.NaT
        elif k in ("oid", "coid"):
            out[k] = pd.to_numeric(raw[c], errors="coerce") if c else np.nan
        else:
            out[k] = raw[c].fillna("-").astype(str).str.strip() if c else "-"
    out["place_s"] = out["place"].map(_place)
    return out.reset_index(drop=True)


def _place(p: str) -> str:
    p = str(p)
    if p.startswith("검색"):
        return "검색"
    if p.startswith("비검색"):
        return "비검색"
    if "오디언스" in p or "외부" in p:
        return "외부(오디언스)"
    return p or "-"


def _agg(df: pd.DataFrame, keys) -> pd.DataFrame:
    g = df.groupby(keys, sort=False)[list(NUM)].sum()
    g["ROAS(%)"] = np.where(g["cost"] > 0, g["rev"] / g["cost"] * 100, np.nan)
    g["전환율"] = np.where(g["clk"] > 0, g["ord"] / g["clk"], np.nan)
    g["CPC"] = np.where(g["clk"] > 0, g["cost"] / g["clk"], np.nan)
    g["클릭률"] = np.where(g["imp"] > 0, g["clk"] / g["imp"], np.nan)
    return g


def _profit(rev, cost, be: float):
    return rev / (be / 100) - cost


RENAME = {"imp": "노출", "clk": "클릭", "cost": "광고비", "ord": "주문", "qty": "판매수량", "rev": "광고 매출",
          "drev": "직접 전환매출", "rev1": "1일 전환매출", "ord1": "1일 주문"}


def _pct(x) -> str:
    return "-" if x is None or pd.isna(x) else f"{x:.0f}%"


def _r(x, n=0):
    return None if x is None or (isinstance(x, float) and np.isnan(x)) else round(float(x), n)


# ---------- A1 캠페인 손익 판정 ----------
def verdict(roas, clk, ords, be: float, min_clicks: int) -> str:
    if clk < max(min_clicks * 10, 100) and ords < 5:
        return "표본 부족"
    if pd.isna(roas):
        return "표본 부족"
    if roas >= be * 1.3:
        return "증액"
    if roas >= be:
        return "유지"
    if roas >= be * 0.7:
        return "효율 개선"
    return "중단 검토"


V_COLOR = {"증액": C_GOOD, "유지": C_MAIN, "효율 개선": C_WARN, "중단 검토": C_BAD, "표본 부족": C_MID}
V_ACT = {"증액": "예산·입찰 10~20% 올려 물량 확대", "유지": "현 설정 유지, 주 1회 점검",
         "효율 개선": "누수 키워드 제외·입찰 하향으로 ROAS 회복", "중단 검토": "예산 축소 또는 일시 중지 후 상품·가격 점검",
         "표본 부족": "판단 보류 — 데이터 더 쌓이면 재확인"}


def a1_campaign(ad: pd.DataFrame, be: float, min_clicks: int = 10) -> Result:
    q = QUESTIONS["A1"]
    g = _agg(ad, "camp").sort_values("cost", ascending=False)
    if g.empty or g["cost"].sum() <= 0:
        return _fail("A1", q, "광고비가 있는 캠페인이 없습니다.")
    g["판정"] = [verdict(r["ROAS(%)"], r["clk"], r["ord"], be, min_clicks) for _, r in g.iterrows()]
    g["추정 광고 손익"] = _profit(g["rev"], g["cost"], be)
    g["직접 전환 비중"] = np.where(g["rev"] > 0, g["drev"] / g["rev"], np.nan)
    g["할 일"] = g["판정"].map(V_ACT)
    t = g.reset_index().rename(columns={"camp": "캠페인", **RENAME})
    table = t[["캠페인", "판정", "광고비", "광고 매출", "ROAS(%)", "추정 광고 손익", "클릭", "주문", "전환율", "CPC",
               "직접 전환 비중", "할 일"]]
    sn = short_names(table["캠페인"].tolist(), 24)
    fig = go.Figure(go.Bar(x=table["ROAS(%)"], y=[sn[x] for x in table["캠페인"]], orientation="h",
                           marker=dict(color=[V_COLOR[v] for v in table["판정"]], cornerradius=8),
                           text=[f"{_pct(v)} · {j}" for v, j in zip(table["ROAS(%)"], table["판정"])], textposition="outside",
                           hovertext=[f"{c}<br>광고비 {_man(a)} · 매출 {_man(b)}" for c, a, b in zip(table["캠페인"], table["광고비"], table["광고 매출"])],
                           hovertemplate="%{hovertext}<extra></extra>"))
    fig.add_vline(x=be, line_dash="dash", line_color=C_BAD, annotation_text=f"손익분기 {be:.0f}%", annotation_position="top")
    _layout(fig, 90 + 42 * len(table))
    fig.update_yaxes(autorange="reversed")
    fig.update_xaxes(range=[0, max(be * 1.4, float(np.nanmax(table["ROAS(%)"].fillna(0))) * 1.3)])
    tot_cost, tot_rev = g["cost"].sum(), g["rev"].sum()
    loss = table[table["판정"].isin(["효율 개선", "중단 검토"])]
    facts = {"breakeven_roas_pct": be, "total_cost": _r(tot_cost), "total_revenue": _r(tot_rev),
             "total_roas_pct": _r(tot_rev / tot_cost * 100), "est_profit_total": _r(_profit(tot_rev, tot_cost, be)),
             "campaigns": [{"name": r["캠페인"], "verdict": r["판정"], "cost": _r(r["광고비"]), "revenue": _r(r["광고 매출"]),
                            "roas_pct": _r(r["ROAS(%)"]), "est_profit": _r(r["추정 광고 손익"]), "clicks": _r(r["클릭"]),
                            "orders": _r(r["주문"]), "cvr": _r(r["전환율"], 4), "cpc": _r(r["CPC"])} for _, r in table.iterrows()]}
    summary = [f"전체 ROAS {tot_rev / tot_cost * 100:.0f}% (손익분기 {be:.0f}%) · 추정 광고 손익 {_man(_profit(tot_rev, tot_cost, be))}",
               f"캠페인 {len(table)}개 중 증액 {sum(table['판정'] == '증액')} · 유지 {sum(table['판정'] == '유지')} · "
               f"개선 {sum(table['판정'] == '효율 개선')} · 중단 검토 {sum(table['판정'] == '중단 검토')}"]
    if not loss.empty:
        w = loss.sort_values("추정 광고 손익").iloc[0]
        summary.append(f"가장 큰 손실: {w['캠페인']} (ROAS {_pct(w['ROAS(%)'])}, 추정 {_man(w['추정 광고 손익'])})")
    actions = [f"{r['캠페인']}: {r['할 일']}" for _, r in table[table["판정"].isin(["중단 검토", "효율 개선", "증액"])]
               .sort_values("추정 광고 손익").head(3).iterrows()]
    caution = "추정 광고 손익은 손익분기 ROAS 하나로 모든 상품 마진을 같다고 본 값입니다. 상품별 마진 차이가 크면 참고용으로만 보세요."
    return Result("A1", q, CATALOG["A1"], fig, table, facts, summary, actions, caution, {"A1_캠페인_손익": table})


# ---------- A2 지면 효율 ----------
def a2_placement(ad: pd.DataFrame, be: float, min_clicks: int = 10) -> Result:
    q = QUESTIONS["A2"]
    g = _agg(ad, "place_s")
    if g.empty or g["cost"].sum() <= 0:
        return _fail("A2", q, "지면 정보가 없습니다.")
    for k, n in (("clk", "클릭 비중"), ("cost", "광고비 비중"), ("rev", "매출 비중")):
        g[n] = g[k] / g[k].sum() if g[k].sum() else 0
    g["추정 광고 손익"] = _profit(g["rev"], g["cost"], be)
    order = [p for p in ("검색", "비검색", "외부(오디언스)") if p in g.index] + [p for p in g.index if p not in ("검색", "비검색", "외부(오디언스)")]
    g = g.loc[order]
    flags = []
    for p, r in g.iterrows():
        f = []
        if r["clk"] >= min_clicks and r["전환율"] < 0.01:
            f.append("전환율 1% 미만")
        if r["clk"] >= min_clicks and r["CPC"] < 50 and r["클릭 비중"] > 0.3:
            f.append("초저가 클릭 대량 — 저품질 유입 의심")
        if r["ROAS(%)"] < be:
            f.append("손익분기 미달")
        flags.append(" · ".join(f) or "정상")
    g["점검"] = flags
    t = g.reset_index().rename(columns={"place_s": "지면", **RENAME})
    table = t[["지면", "광고비", "광고 매출", "ROAS(%)", "추정 광고 손익", "클릭", "주문", "전환율", "CPC",
               "클릭 비중", "광고비 비중", "매출 비중", "점검"]]
    cp = _agg(ad, ["camp", "place_s"]).reset_index()
    matrix = cp.pivot_table(index="camp", columns="place_s", values="ROAS(%)").reindex(columns=order)
    matrix.columns = [f"{c} ROAS(%)" for c in matrix.columns]
    cost_m = cp.pivot_table(index="camp", columns="place_s", values="cost").reindex(columns=order)
    cost_m.columns = [f"{c} 광고비" for c in cost_m.columns]
    cross = pd.concat([cost_m, matrix], axis=1).reset_index().rename(columns={"camp": "캠페인"})
    fig = go.Figure()
    for col, color in (("클릭 비중", C_LIGHT), ("광고비 비중", C_MAIN), ("매출 비중", C_GOOD)):
        fig.add_bar(name=col, x=table["지면"], y=table[col], marker=dict(color=color, cornerradius=6),
                    text=[f"{v:.0%}" for v in table[col]], textposition="outside")
    _layout(fig, 340, showlegend=True, barmode="group", legend=dict(orientation="h", y=1.12))
    fig.update_yaxes(tickformat=".0%")
    facts = {"breakeven_roas_pct": be, "placements": [
        {"placement": r["지면"], "cost": _r(r["광고비"]), "revenue": _r(r["광고 매출"]), "roas_pct": _r(r["ROAS(%)"]),
         "clicks": _r(r["클릭"]), "orders": _r(r["주문"]), "cvr": _r(r["전환율"], 4), "cpc": _r(r["CPC"]),
         "click_share": _r(r["클릭 비중"], 3), "cost_share": _r(r["광고비 비중"], 3), "revenue_share": _r(r["매출 비중"], 3),
         "flags": r["점검"]} for _, r in table.iterrows()],
        "worst_campaign_placements": [
            {"campaign": r["camp"], "placement": r["place_s"], "cost": _r(r["cost"]), "roas_pct": _r(r["ROAS(%)"])}
            for _, r in cp[cp["cost"] > 0].sort_values("ROAS(%)").head(5).iterrows()]}
    summary = [f"{r['지면']}: 광고비 {r['광고비 비중']:.0%} → 매출 {r['매출 비중']:.0%} (ROAS {_pct(r['ROAS(%)'])}, 전환율 {r['전환율']:.1%})"
               for _, r in table.iterrows()][:3]
    actions = []
    for _, r in table.iterrows():
        if "저품질" in r["점검"] or "1% 미만" in r["점검"]:
            actions.append(f"{r['지면']} 지면 노출 축소 검토 — 클릭 {r['클릭 비중']:.0%}를 쓰고 주문은 {r['주문']:,.0f}건")
        elif r["ROAS(%)"] < be:
            actions.append(f"{r['지면']} 지면 ROAS {_pct(r['ROAS(%)'])} — 손익분기 미달, 입찰·예산 하향")
    return Result("A2", q, CATALOG["A2"], fig, table, facts, summary, actions[:3],
                  "쿠팡 매출 최적화 광고는 지면을 직접 끌 수 없는 경우가 많습니다. 캠페인 단위 조정과 함께 보세요.",
                  {"A2_지면_효율": table, "A2_캠페인x지면": cross})


# ---------- A3 키워드 ----------
def kw_grade(clk, ords, roas, be, min_clicks) -> str:
    if clk < min_clicks:
        return "표본 부족"
    if ords == 0:
        return "누수 (제외 후보)"
    if roas >= be and ords >= 3:
        return "효자 (유지·상향)"
    if roas >= be:
        return "양호"
    return "적자 (입찰 하향)"


def a3_keywords(ad: pd.DataFrame, be: float, min_clicks: int = 10) -> Result:
    q = QUESTIONS["A3"]
    s = ad[(ad["place_s"] == "검색") & ~ad["kw"].isin(["-", "", "nan"])]
    if s.empty:
        return _fail("A3", q, "검색 영역 키워드 데이터가 없습니다(비검색·외부 지면은 키워드가 '-').")
    g = _agg(s, ["camp", "kw"])
    g["등급"] = [kw_grade(r["clk"], r["ord"], r["ROAS(%)"], be, min_clicks) for _, r in g.iterrows()]
    base_cvr = s["ord"].sum() / s["clk"].sum() if s["clk"].sum() else 0
    # 검색 평균 전환율이라면 이 클릭 수에서 주문 0건이 우연히 나올 확률 — 낮을수록 '진짜 안 팔리는' 키워드
    g["우연 0건 확률"] = np.where(g["ord"] == 0, (1 - base_cvr) ** g["clk"], np.nan)
    g["전환율 6% 미달"] = (g["clk"] >= min_clicks) & (g["전환율"] < CVR_TARGET)
    t = g.reset_index().rename(columns={"camp": "캠페인", "kw": "키워드", **RENAME})
    t = t[["캠페인", "키워드", "등급", "광고비", "광고 매출", "ROAS(%)", "클릭", "주문", "전환율", "CPC", "우연 0건 확률",
           "전환율 6% 미달"]].sort_values("광고비", ascending=False)
    cnt = t["등급"].value_counts()
    leak = t[t["등급"] == "누수 (제외 후보)"]
    red = t[t["등급"] == "적자 (입찰 하향)"]
    star = t[t["등급"] == "효자 (유지·상향)"].sort_values("광고 매출", ascending=False)
    top_leak = leak.head(10)
    fig = None
    if not top_leak.empty:
        lab = [f"{k} · {c[:10]}" for k, c in zip(top_leak["키워드"], top_leak["캠페인"])]
        fig = go.Figure(go.Bar(x=top_leak["광고비"], y=lab, orientation="h", marker=dict(color=C_BAD, cornerradius=8),
                               text=[f"{_man(v)} · 클릭 {c:,.0f}" for v, c in zip(top_leak["광고비"], top_leak["클릭"])], textposition="outside"))
        _layout(fig, 90 + 36 * len(top_leak))
        fig.update_yaxes(autorange="reversed")
        fig.update_xaxes(range=[0, top_leak["광고비"].max() * 1.8])
    search_cost = t["광고비"].sum()
    low_cvr = t[t["전환율 6% 미달"] & (t["주문"] > 0)]
    facts = {"breakeven_roas_pct": be, "min_clicks": min_clicks, "keywords": int(len(t)),
             "search_avg_cvr": _r(base_cvr, 4), "cvr_target": CVR_TARGET,
             "low_cvr_kw": int(len(low_cvr)), "low_cvr_kw_cost": _r(low_cvr["광고비"].sum()),
             "grade_counts": {k: int(v) for k, v in cnt.items()},
             "leak_cost": _r(leak["광고비"].sum()), "leak_share_of_search_cost": _r(leak["광고비"].sum() / search_cost, 3) if search_cost else None,
             "loss_kw_cost": _r(red["광고비"].sum()), "under_sample_cost": _r(t.loc[t["등급"] == "표본 부족", "광고비"].sum()),
             "top_leaks": [{"keyword": r["키워드"], "campaign": r["캠페인"], "cost": _r(r["광고비"]), "clicks": _r(r["클릭"]),
                            "chance_zero_by_luck": _r(r["우연 0건 확률"], 3)} for _, r in leak.head(8).iterrows()],
             "top_loss": [{"keyword": r["키워드"], "campaign": r["캠페인"], "cost": _r(r["광고비"]), "roas_pct": _r(r["ROAS(%)"])} for _, r in red.head(5).iterrows()],
             "top_stars": [{"keyword": r["키워드"], "campaign": r["캠페인"], "revenue": _r(r["광고 매출"]), "roas_pct": _r(r["ROAS(%)"]), "cvr": _r(r["전환율"], 4)} for _, r in star.head(5).iterrows()]}
    summary = [f"검색 키워드 {len(t):,}개 · 누수 {len(leak)}개(광고비 {_man(leak['광고비'].sum())}) · 적자 {len(red)}개(광고비 {_man(red['광고비'].sum())})",
               f"효자 키워드 {len(star)}개가 매출 {_man(star['광고 매출'].sum())}를 냈습니다."]
    if not leak.empty:
        x = leak.iloc[0]
        summary.append(f"가장 큰 누수: '{x['키워드']}' {_man(x['광고비'])}, 클릭 {x['클릭']:,.0f}회·주문 0 "
                       f"(평균 전환율 {base_cvr:.1%}면 우연히 0건일 확률 {x['우연 0건 확률']:.0%})")
    actions = []
    if not leak.empty:
        actions.append(f"누수 키워드 {len(leak)}개를 '제외 키워드'로 등록 (엑셀 A3_제외키워드 시트)")
    if not red.empty:
        actions.append(f"적자 키워드 {len(red)}개 입찰 하향 — ROAS가 손익분기 {be:.0f}% 아래")
    if not star.empty:
        actions.append(f"효자 키워드 상위 {min(5, len(star))}개는 수동 캠페인으로 분리해 입찰 확보 검토")
    if len(low_cvr):
        actions.append(f"주문은 있지만 전환율 6% 미달 키워드 {len(low_cvr)}개(광고비 {_man(low_cvr['광고비'].sum())}) — 상세페이지·가격·리뷰 점검")
    excl = leak[["캠페인", "키워드", "광고비", "클릭", "우연 0건 확률"]]
    return Result("A3", q, CATALOG["A3"], fig, t.head(200), facts, summary, actions,
                  f"클릭 {min_clicks}회 미만 키워드는 '표본 부족'으로 판정하지 않았습니다. 14일 전환이 덜 잡힌 최근 키워드는 며칠 뒤 다시 보세요.",
                  {"A3_키워드_등급": t, "A3_제외키워드": excl})


# ---------- A4 교차 전환 ----------
def a4_cross(ad: pd.DataFrame, be: float, min_clicks: int = 10) -> Result:
    q = QUESTIONS["A4"]
    conv = ad[(ad["rev"] > 0) & ad["coid"].notna()]
    if conv.empty:
        return _fail("A4", q, "전환 상품(광고전환매출발생 옵션ID) 정보가 없습니다.")
    conv = conv.assign(same=conv["oid"] == conv["coid"])
    own = conv[conv["same"]].groupby("oname")["rev"].sum()
    other = conv[~conv["same"]].groupby("oname")["rev"].sum()
    spend = ad.groupby("oname")["cost"].sum()
    t = pd.DataFrame({"광고비": spend, "자기 상품 매출": own, "다른 상품 매출": other}).fillna(0)
    t = t[t["광고비"] > 0]
    t["광고 매출"] = t["자기 상품 매출"] + t["다른 상품 매출"]
    t["다른 상품 비중"] = np.where(t["광고 매출"] > 0, t["다른 상품 매출"] / t["광고 매출"], np.nan)
    t["ROAS(%)"] = np.where(t["광고비"] > 0, t["광고 매출"] / t["광고비"] * 100, np.nan)
    t["자기 상품 ROAS(%)"] = np.where(t["광고비"] > 0, t["자기 상품 매출"] / t["광고비"] * 100, np.nan)
    t = t.sort_values("광고비", ascending=False).reset_index().rename(columns={"oname": "광고 상품"})
    recv = conv[~conv["same"]].groupby("cname")["rev"].sum().sort_values(ascending=False)
    pairs = (conv[~conv["same"]].groupby(["oname", "cname"])["rev"].sum().sort_values(ascending=False)
             .reset_index().rename(columns={"oname": "광고 상품", "cname": "실제 팔린 상품", "rev": "매출"}))
    top = t.head(10)
    sn = short_names(top["광고 상품"].tolist(), 22)
    fig = go.Figure()
    fig.add_bar(name="자기 상품", y=[sn[x] for x in top["광고 상품"]], x=top["자기 상품 매출"], orientation="h", marker=dict(color=C_MAIN))
    fig.add_bar(name="다른 상품", y=[sn[x] for x in top["광고 상품"]], x=top["다른 상품 매출"], orientation="h", marker=dict(color=C_WARN))
    _layout(fig, 100 + 40 * len(top), showlegend=True, barmode="stack", legend=dict(orientation="h", y=1.08))
    fig.update_yaxes(autorange="reversed")
    tot = conv["rev"].sum()
    oth = conv.loc[~conv["same"], "rev"].sum()
    bait = t[(t["다른 상품 비중"] >= 0.5) & (t["광고 매출"] > 0)]
    fake = t[(t["ROAS(%)"] >= be) & (t["자기 상품 ROAS(%)"] < be)]
    facts = {"breakeven_roas_pct": be, "total_revenue": _r(tot), "cross_revenue": _r(oth), "cross_share": _r(oth / tot, 3) if tot else None,
             "bait_products": [{"ad_product": r["광고 상품"], "cost": _r(r["광고비"]), "other_share": _r(r["다른 상품 비중"], 3),
                                "roas_pct": _r(r["ROAS(%)"]), "own_roas_pct": _r(r["자기 상품 ROAS(%)"])} for _, r in bait.head(6).iterrows()],
             "own_below_breakeven_but_total_above": [r["광고 상품"] for _, r in fake.head(6).iterrows()],
             "top_receivers": [{"product": k, "revenue": _r(v)} for k, v in recv.head(5).items()],
             "top_pairs": [{"ad": r["광고 상품"], "sold": r["실제 팔린 상품"], "revenue": _r(r["매출"])} for _, r in pairs.head(6).iterrows()]}
    summary = [f"광고 매출의 {oth / tot:.0%}({_man(oth)})는 광고한 상품이 아닌 다른 상품에서 났습니다." if tot else "전환 매출이 없습니다.",
               f"다른 상품 매출이 절반 이상인 '미끼형' 광고 상품 {len(bait)}개"]
    if len(recv):
        summary.append(f"다른 광고 덕을 가장 많이 본 상품: {recv.index[0]} ({_man(recv.iloc[0])})")
    actions = []
    if len(fake):
        actions.append(f"자기 상품만 보면 손익분기 미달인 광고 상품 {len(fake)}개 — 다른 상품 매출 덕에 버티는 중, 끄기 전 연관 상품 매출 확인")
    if len(recv):
        actions.append(f"'{recv.index[0]}'은 직접 광고 없이도 팔리는 수혜 상품 — 직접 광고 테스트 후보")
    return Result("A4", q, CATALOG["A4"], fig, t, facts, summary, actions,
                  "다른 상품 전환은 같은 고객이 14일 안에 산 다른 상품까지 포함합니다. 광고 효과로 다 볼 수는 없습니다.",
                  {"A4_광고상품별": t, "A4_광고→판매_연결": pairs})


# ---------- A5 일자 이상치 ----------
def a5_daily(ad: pd.DataFrame, be: float, min_clicks: int = 10) -> Result:
    q = QUESTIONS["A5"]
    d = ad.dropna(subset=["date"])
    if d.empty or d["date"].nunique() < 3:
        return _fail("A5", q, "날짜가 3일 이상 있어야 일자 분석을 할 수 있습니다(Wing에서 '일별'로 받은 보고서).")
    g = _agg(d, "date").sort_index()
    med = g[["ROAS(%)", "CPC", "전환율"]].median()
    marks = []
    for dt, r in g.iterrows():
        m = []
        if r["ROAS(%)"] < med["ROAS(%)"] * 0.6:
            m.append("ROAS 급락")
        if r["CPC"] > med["CPC"] * 1.4:
            m.append("CPC 급등")
        if r["전환율"] < med["전환율"] * 0.6:
            m.append("전환율 급락")
        if r["ROAS(%)"] > med["ROAS(%)"] * 1.6:
            m.append("ROAS 급등")
        marks.append(" · ".join(m))
    g["이상 신호"] = marks
    t = g.reset_index().rename(columns={"date": "날짜", **RENAME})
    t["날짜"] = t["날짜"].dt.date
    table = t[["날짜", "광고비", "광고 매출", "ROAS(%)", "클릭", "주문", "전환율", "CPC", "이상 신호"]]
    fig = go.Figure()
    fig.add_bar(x=table["날짜"], y=table["광고비"], name="광고비", marker=dict(color=C_LIGHT, cornerradius=4), yaxis="y2")
    fig.add_scatter(x=table["날짜"], y=table["ROAS(%)"], name="ROAS(%)", mode="lines+markers", line=dict(color=C_MAIN, width=3),
                    marker=dict(size=9, color=[C_BAD if "급락" in m else C_MAIN for m in table["이상 신호"]]))
    fig.add_hline(y=be, line_dash="dash", line_color=C_BAD, annotation_text=f"손익분기 {be:.0f}%")
    _layout(fig, 360, showlegend=True, legend=dict(orientation="h", y=1.12),
            yaxis2=dict(overlaying="y", side="right", showgrid=False, title="광고비"))
    fig.update_xaxes(tickformat="%m/%d", dtick=86400000)
    bad = table[table["이상 신호"].str.contains("급락|급등", na=False) & ~table["이상 신호"].eq("ROAS 급등")]
    below = int((table["ROAS(%)"] < be).sum())
    first, last = table.head(len(table) // 2), table.tail(len(table) - len(table) // 2)
    r1 = first["광고 매출"].sum() / first["광고비"].sum() * 100 if first["광고비"].sum() else np.nan
    r2 = last["광고 매출"].sum() / last["광고비"].sum() * 100 if last["광고비"].sum() else np.nan
    facts = {"breakeven_roas_pct": be, "days": int(len(table)), "days_below_breakeven": below,
             "median_roas_pct": _r(med["ROAS(%)"]), "median_cpc": _r(med["CPC"]), "median_cvr": _r(med["전환율"], 4),
             "first_half_roas_pct": _r(r1), "second_half_roas_pct": _r(r2),
             "anomalies": [{"date": str(r["날짜"]), "signal": r["이상 신호"], "roas_pct": _r(r["ROAS(%)"]), "cpc": _r(r["CPC"]),
                            "cost": _r(r["광고비"])} for _, r in table[table["이상 신호"] != ""].iterrows()][:10]}
    summary = [f"{len(table)}일 중 {below}일이 손익분기 미달 · 일 ROAS 중앙값 {_pct(med['ROAS(%)'])}",
               f"앞 절반 ROAS {_pct(r1)} → 뒤 절반 {_pct(r2)}"]
    if not bad.empty:
        summary.append("이상일: " + ", ".join(f"{r['날짜']:%m/%d}({r['이상 신호']})" for _, r in bad.head(3).iterrows()))
    actions = []
    if not bad.empty:
        actions.append("이상일에 바꾼 설정(입찰·예산·가격·품절)이 있었는지 변경 기록과 대조")
    if pd.notna(r1) and pd.notna(r2) and r2 < r1 * 0.85:
        actions.append(f"후반 ROAS가 {(1 - r2 / r1):.0%} 하락 — 최근 입찰 상향·신규 캠페인 영향 점검")
    return Result("A5", q, CATALOG["A5"], fig, table, facts, summary, actions,
                  "마지막 며칠은 14일 전환이 아직 다 잡히지 않아 ROAS가 낮게 보일 수 있습니다(A6 참고).", {"A5_일자별": table})


# ---------- A6 전환 지연 ----------
def a6_lag(ad: pd.DataFrame, be: float, min_clicks: int = 10) -> Result:
    q = QUESTIONS["A6"]
    if ad["rev1"].sum() <= 0:
        return _fail("A6", q, "1일 전환매출 열이 없어 전환 지연을 계산할 수 없습니다.")
    tot1, tot14 = ad["rev1"].sum(), ad["rev"].sum()
    lag = tot14 / tot1 if tot1 else np.nan
    by = _agg(ad, "camp")
    by["14일÷1일"] = np.where(by["rev1"] > 0, by["rev"] / by["rev1"], np.nan)
    t = by.reset_index().rename(columns={"camp": "캠페인", **RENAME})
    t = t[["캠페인", "광고비", "1일 전환매출", "광고 매출", "14일÷1일"]].sort_values("광고비", ascending=False)
    t = t.rename(columns={"광고 매출": "14일 전환매출"})
    d = ad.dropna(subset=["date"])
    recent = None
    if d["date"].nunique() >= 7:
        dd = d.groupby("date")[["rev1", "rev"]].sum().sort_index()
        early = dd.iloc[:-3]
        last3 = dd.iloc[-3:]
        e = early["rev"].sum() / early["rev1"].sum() if early["rev1"].sum() else np.nan
        l3 = last3["rev"].sum() / last3["rev1"].sum() if last3["rev1"].sum() else np.nan
        recent = {"early_ratio": _r(e, 3), "last3_ratio": _r(l3, 3), "last_date": str(dd.index[-1].date())}
    sn6 = short_names(t["캠페인"].tolist(), 24)
    fig = go.Figure(go.Bar(x=t["14일÷1일"], y=[sn6[x] for x in t["캠페인"]], orientation="h",
                           marker=dict(color=C_MAIN, cornerradius=8), text=[f"×{v:.2f}" if pd.notna(v) else "-" for v in t["14일÷1일"]],
                           textposition="outside"))
    _layout(fig, 90 + 38 * len(t))
    fig.update_yaxes(autorange="reversed")
    facts = {"lag_ratio_total": _r(lag, 3), "recent": recent,
             "campaigns": [{"campaign": r["캠페인"], "ratio": _r(r["14일÷1일"], 3), "cost": _r(r["광고비"])} for _, r in t.head(10).iterrows()]}
    summary = [f"14일 전환매출은 1일 전환의 {lag:.2f}배 — 하루 뒤 판단하면 매출의 {1 - 1 / lag:.0%}를 놓칩니다."]
    if recent and recent["early_ratio"] and recent["last3_ratio"] and recent["last3_ratio"] < recent["early_ratio"] * 0.95:
        summary.append(f"마지막 3일은 아직 전환이 덜 잡힘(×{recent['last3_ratio']:.2f} vs 평소 ×{recent['early_ratio']:.2f}) — 최근 ROAS는 과소 평가")
    hi = t[t["14일÷1일"] >= lag * 1.15]
    if len(hi):
        summary.append(f"지연이 큰 캠페인: {', '.join(hi['캠페인'].head(3))} — 고민 구매 상품, 판단 기간을 길게")
    actions = ["캠페인 증감 판단은 최근 3일을 빼고, 전환이 다 잡힌 기간으로 하세요."]
    return Result("A6", q, CATALOG["A6"], fig, t, facts, summary, actions, "", {"A6_전환지연": t})


# ---------- A7 종합 ----------
def a7_actions(results: list[Result], be: float) -> Result:
    """A1~A6 규칙 결과에서 할 일을 모아 우선순위(금액 영향)로 정렬. AI 해석은 화면에서 덧붙인다."""
    q = QUESTIONS["A7"]
    rows = []
    by = {r.key: r for r in results if r.ok}
    if "A1" in by:
        for _, r in by["A1"].table.iterrows():
            if r["판정"] in ("중단 검토", "효율 개선"):
                rows.append(("캠페인", r["캠페인"], r["판정"], -r["추정 광고 손익"] if r["추정 광고 손익"] < 0 else r["광고비"] * 0.1, r["할 일"]))
            elif r["판정"] == "증액":
                rows.append(("캠페인", r["캠페인"], "증액", max(r["추정 광고 손익"], 0) * 0.2, r["할 일"]))
    if "A3" in by:
        f = by["A3"].facts
        if f.get("leak_cost"):
            rows.append(("키워드", f"누수 키워드 {f['grade_counts'].get('누수 (제외 후보)', 0)}개", "제외", f["leak_cost"], "제외 키워드 등록 (A3_제외키워드 시트)"))
        if f.get("loss_kw_cost"):
            rows.append(("키워드", f"적자 키워드 {f['grade_counts'].get('적자 (입찰 하향)', 0)}개", "입찰 하향", f["loss_kw_cost"] * 0.3, "입찰 20~30% 하향"))
    if "A2" in by:
        for _, r in by["A2"].table.iterrows():
            if r["점검"] != "정상":
                rows.append(("지면", r["지면"], "점검", r["광고비"] * 0.2 if r["ROAS(%)"] < be else r["광고비"] * 0.05, r["점검"]))
    if not rows:
        return _fail("A7", q, "모을 할 일이 없습니다(앞 분석 결과 없음).")
    t = pd.DataFrame(rows, columns=["구분", "대상", "조치", "예상 영향(원)", "근거·방법"]).sort_values("예상 영향(원)", ascending=False)
    t.insert(0, "우선순위", range(1, len(t) + 1))
    facts = {"breakeven_roas_pct": be, "actions": t.head(10).to_dict("records")}
    summary = [f"할 일 {len(t)}건을 예상 영향 금액 순으로 정리했습니다.",
               f"1순위: {t.iloc[0]['대상']} — {t.iloc[0]['조치']} ({_man(t.iloc[0]['예상 영향(원)'])} 규모)"]
    actions = [f"{r['대상']}: {r['조치']}" for _, r in t.head(3).iterrows()]
    return Result("A7", q, CATALOG["A7"], None, t, facts, summary, actions,
                  "예상 영향은 판단 우선순위를 위한 대략치입니다(손실 캠페인 = 추정 손실, 누수 = 광고비 전액, 증액 = 이익의 20%).",
                  {"A7_액션리스트": t})


FNS = {"A1": a1_campaign, "A2": a2_placement, "A3": a3_keywords, "A4": a4_cross, "A5": a5_daily, "A6": a6_lag}


def run_all(ad: pd.DataFrame, keys: list[str], be: float, min_clicks: int = 10) -> list[Result]:
    out = []
    for k in keys:
        if k in FNS:
            try:
                out.append(FNS[k](ad, be, min_clicks))
            except Exception as e:  # 한 분석이 실패해도 나머지는 보여 준다
                out.append(_fail(k, QUESTIONS[k], f"계산 중 오류: {e}"))
    if "A7" in keys:
        out.append(a7_actions(out, be))
    return out


def overview(ad: pd.DataFrame) -> dict:
    d = ad["date"].dropna()
    cost, rev, clk, ords = ad["cost"].sum(), ad["rev"].sum(), ad["clk"].sum(), ad["ord"].sum()
    return {"from": str(d.min().date()) if len(d) else None, "to": str(d.max().date()) if len(d) else None,
            "campaigns": int(ad["camp"].nunique()), "cost": float(cost), "revenue": float(rev),
            "roas_pct": rev / cost * 100 if cost else 0, "clicks": float(clk), "orders": float(ords),
            "cvr": ords / clk if clk else 0, "cpc": cost / clk if clk else 0}
