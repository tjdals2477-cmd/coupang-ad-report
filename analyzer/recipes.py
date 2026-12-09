"""분석 레시피 카탈로그. AI는 여기 있는 레시피 안에서만 고른다.

각 레시피는 Result(차트·표·사실·기본 해석)를 돌려준다. 계산과 차트는 항상 규칙으로 만든다.
"""
from __future__ import annotations

from dataclasses import dataclass, field

import numpy as np
import pandas as pd
import plotly.graph_objects as go

from .formats import Schema

# 하늘색 기본 + 부드러운 신호색 (주력=민트, 점검=코랄)
C_MAIN, C_GOOD, C_MID, C_BAD, C_WARN, C_LIGHT = "#3A9EE4", "#2BB39A", "#9AA9BC", "#EE8B78", "#F2A65A", "#BFD9EE"
GRID = "#E6F1FA"
FONT = dict(family="Pretendard, Malgun Gothic, Apple SD Gothic Neo, sans-serif", size=13, color="#1E3A52")


@dataclass
class Result:
    key: str
    question: str
    title: str
    fig: go.Figure | None
    table: pd.DataFrame
    facts: dict
    summary: list[str] = field(default_factory=list)
    actions: list[str] = field(default_factory=list)
    caution: str = ""
    sheets: dict[str, pd.DataFrame] = field(default_factory=dict)
    ok: bool = True


# ---------- 공통 ----------
def metric_col(s: Schema, kind: str) -> str | None:
    return s.amount if kind == "amount" else s.quantity


def metric_name(s: Schema, kind: str) -> str:
    return "매출" if kind == "amount" else "판매량"


def unit(kind: str) -> str:
    return "원" if kind == "amount" else "개"


def fmt(x: float, kind: str) -> str:
    if kind == "amount":
        return f"{x / 10000:,.0f}만원" if abs(x) >= 100000 else f"{x:,.0f}원"
    return f"{x:,.0f}개"


def short_names(names: list[str], width: int = 20) -> dict[str, str]:
    """공통 첫 단어(브랜드)를 떼고 짧게."""
    first = {n.split(" ")[0] for n in names if isinstance(n, str) and " " in n}
    strip = first.pop() if len(first) == 1 and len(names) > 1 else None
    out, used = {}, set()
    for n in names:
        t = str(n)
        if strip and t.startswith(strip + " "):
            t = t[len(strip) + 1:]
        t = t if len(t) <= width else t[: width - 1] + "…"
        while t in used:
            t += " "
        used.add(t)
        out[n] = t
    return out


def group_totals(df: pd.DataFrame, s: Schema) -> pd.DataFrame:
    cols = [c for c in {s.amount, s.quantity, s.views, s.orders} if c]
    g = df.groupby(s.group, dropna=True)[cols].sum(numeric_only=True)
    if s.item:
        g["옵션수"] = df.groupby(s.group)[s.item].nunique()
        if s.quantity:
            sold = df[df[s.quantity] > 0]
            g["판매옵션수"] = sold.groupby(s.group)[s.item].nunique().reindex(g.index).fillna(0).astype(int)
    if s.amount and s.quantity:
        g["개당 매출"] = (g[s.amount] / g[s.quantity]).where(g[s.quantity] > 0)
    if s.views and s.orders:
        g["구매전환율"] = (g[s.orders] / g[s.views]).where(g[s.views] > 0)
    return g.reset_index()


def _layout(fig: go.Figure, height: int, **kw) -> go.Figure:
    fig.update_layout(height=height, font=FONT, margin=dict(l=10, r=20, t=30, b=40),
                      plot_bgcolor="rgba(0,0,0,0)", paper_bgcolor="rgba(0,0,0,0)", showlegend=kw.pop("showlegend", False), **kw)
    fig.update_xaxes(gridcolor=GRID, zeroline=False)
    fig.update_yaxes(gridcolor=GRID, zeroline=False)
    return fig


def _fail(key: str, question: str, why: str) -> Result:
    return Result(key, question, question, None, pd.DataFrame(), {"error": why}, [why], ok=False)


# ---------- R1 순위 TOP N ----------
def r1_top(df: pd.DataFrame, s: Schema, kind: str = "amount", n: int = 5) -> Result:
    col = metric_col(s, kind)
    q = f"{metric_name(s, kind)} TOP{n} {s.group}은(는)?"
    if not (s.group and col):
        return _fail("R1", q, f"{metric_name(s, kind)} 열이나 상품 열을 찾지 못했어요.")
    g = group_totals(df, s).sort_values(col, ascending=False)
    total = g[col].sum()
    top = g.head(n).copy()
    top.insert(0, "순위", range(1, len(top) + 1))
    top["전체 대비"] = top[col] / total if total else 0
    other = [c for c in (s.amount, s.quantity) if c and c != col]
    sn = short_names(top[s.group].tolist(), 26)
    fig = go.Figure(go.Bar(x=top[col], y=[sn[x] for x in top[s.group]], orientation="h", marker=dict(color=C_MAIN, cornerradius=8),
                           text=[fmt(v, kind) for v in top[col]], textposition="outside",
                           hovertext=top[s.group], hovertemplate="%{hovertext}<br>%{x:,.0f}<extra></extra>"))
    _layout(fig, 70 + 48 * len(top))
    fig.update_yaxes(autorange="reversed")
    fig.update_xaxes(range=[0, top[col].max() * 1.25])
    share = top[col].sum() / total if total else 0
    facts = {
        "metric": metric_name(s, kind), "group_column": s.group, "groups_total": int(len(g)),
        "metric_total": float(total), "top_share": round(float(share), 4),
        "top": [{"rank": int(r.순위), "name": r[s.group], "value": float(r[col]),
                 **({o: float(r[o]) for o in other}),
                 **({"unit_price": round(float(r["개당 매출"]), 0)} if "개당 매출" in top and pd.notna(r["개당 매출"]) else {})}
                for _, r in top.iterrows()],
    }
    first = top.iloc[0]
    summary = [
        f"1위는 {first[s.group]}({fmt(first[col], kind)})입니다.",
        f"TOP{len(top)}이 전체 {len(g)}개 중 {metric_name(s, kind)}의 {share:.0%}를 차지합니다.",
    ]
    if len(top) > 1:
        gap = first[col] / top.iloc[1][col] if top.iloc[1][col] else np.nan
        if gap >= 1.5:
            summary.append(f"1위가 2위보다 {gap:.1f}배 많아 1위 의존도가 높습니다.")
    show_cols = ["순위", s.group, col] + other + [c for c in ("개당 매출", "판매옵션수") if c in top] + ["전체 대비"]
    table = top[show_cols]
    return Result("R1", q, f"{metric_name(s, kind)} TOP{n}", fig, table, facts, summary,
                  ["TOP 상품 재고를 먼저 확인하세요."], "", {f"TOP{n}_{metric_name(s, kind)}": table, "전체_집계": g})


# ---------- R2 분포·쏠림 (박스차트 + 신호등) ----------
def _quart(v: pd.Series) -> dict:
    q1, med, q3 = v.quantile([0.25, 0.5, 0.75])
    return dict(n=int(len(v)), min=float(v.min()), q1=float(q1), median=float(med), q3=float(q3),
                max=float(v.max()), mean=float(v.mean()))


def r2_spread(df: pd.DataFrame, s: Schema, kind: str = "quantity", n: int = 5) -> Result:
    col = metric_col(s, kind)
    q = f"{metric_name(s, kind)} TOP{n} 상품은 옵션이 고르게 팔리나, 한쪽에 몰렸나?"
    if not (s.group and s.item and col):
        return _fail("R2", q, "상품 열과 옵션(하위 항목) 열이 둘 다 있어야 해요.")
    items = df.groupby([s.group, s.item], dropna=True)[col].sum().reset_index()
    tot = items.groupby(s.group)[col].sum().sort_values(ascending=False)
    groups = tot.head(n).index.tolist()
    sn = short_names(groups, 22)
    rows, stats, fig = [], [], go.Figure()
    color = {"주력": C_GOOD, "보통": C_MID, "점검": C_BAD, "단품": C_MID}
    for rank, gname in enumerate(groups, 1):
        v = items[(items[s.group] == gname) & (items[col] > 0)].sort_values(col, ascending=False)
        st = _quart(v[col])
        for _, r in v.iterrows():
            x = r[col]
            grade = "단품" if st["n"] < 2 else "주력" if x >= st["q3"] else "점검" if x <= st["q1"] else "보통"
            rows.append({"순위": rank, s.group: gname, s.item: r[s.item], col: x,
                         "상품 내 비중": x / tot[gname] if tot[gname] else 0, "등급": grade})
        main = sum(r[col] for r in rows if r[s.group] == gname and r["등급"] == "주력")
        st.update(rank=rank, name=gname, main_share=round(main / tot[gname], 4) if tot[gname] else 0,
                  skewed=bool(st["mean"] > st["median"] * 1.3), few_items=bool(st["n"] <= 4))
        stats.append(st)
        label = sn[gname]
        if st["n"] >= 2:
            fig.add_trace(go.Box(y=[label], q1=[st["q1"]], median=[st["median"]], q3=[st["q3"]],
                                 lowerfence=[st["min"]], upperfence=[st["max"]], orientation="h",
                                 fillcolor="rgba(58,158,228,0.14)", line=dict(color=C_MAIN, width=1.5),
                                 hoverinfo="skip", width=0.55))
        gr = [r for r in rows if r[s.group] == gname]
        fig.add_trace(go.Scatter(x=[r[col] for r in gr], y=[label] * len(gr), mode="markers",
                                 marker=dict(size=10, color=[color[r["등급"]] for r in gr], line=dict(color="white", width=1)),
                                 hovertext=[f"{r[s.item]}<br>{r[col]:,.0f} · {r['등급']}" for r in gr],
                                 hoverinfo="text"))
    _layout(fig, 90 + 70 * len(groups))
    fig.update_yaxes(categoryorder="array", categoryarray=[sn[g] for g in groups][::-1])
    fig.update_xaxes(title=f"옵션별 {metric_name(s, kind)}")
    table = pd.DataFrame(rows)
    stat_df = pd.DataFrame([{**{"순위": x["rank"], "상품": x["name"], "옵션수": x["n"]},
                             **{k: x[k] for k in ("min", "q1", "median", "q3", "max", "mean")},
                             "주력 비중": x["main_share"]} for x in stats]).rename(
        columns={"min": "최소", "q1": "Q1", "median": "중앙값", "q3": "Q3", "max": "최대", "mean": "평균"})
    multi = [x for x in stats if x["n"] >= 2]
    summary = []
    if multi:
        hi = max(multi, key=lambda x: x["main_share"])
        lo = min(multi, key=lambda x: x["main_share"])
        summary.append(f"{hi['name']}은(는) 주력 옵션이 {metric_name(s, kind)}의 {hi['main_share']:.0%}로 가장 쏠려 있습니다.")
        if lo is not hi:
            summary.append(f"{lo['name']}은(는) 주력 비중 {lo['main_share']:.0%}로 가장 고르게 팔립니다.")
        sk = [x["name"] for x in multi if x["skewed"]]
        if sk:
            summary.append(f"평균이 중앙값보다 크게 높은(소수 옵션 의존) 상품: {', '.join(sk[:3])}")
    singles = [x["name"] for x in stats if x["n"] < 2]
    caution = "옵션이 3~4개뿐인 상품은 Q1·Q3가 불안정하니 점(실제 값)도 함께 보세요." if any(x["few_items"] for x in stats) else ""
    if singles:
        caution += f" 팔린 옵션이 1개인 상품({', '.join(singles)})은 상자를 그릴 수 없어 포지션·기간 비교를 권합니다."
    facts = {"metric": metric_name(s, kind), "rule": "주력=Q3 이상, 점검=Q1 이하 (판매 발생 옵션만)",
             "products": [{k: (round(v, 2) if isinstance(v, float) else v) for k, v in x.items()} for x in stats]}
    return Result("R2", q, f"옵션 쏠림 — {metric_name(s, kind)} TOP{n}", fig, stat_df, facts, summary,
                  ["초록(주력) 옵션 재고·광고 우선", "주황(점검) 옵션은 노출·가격·옵션명 점검"], caution.strip(),
                  {f"쏠림_통계_{metric_name(s, kind)}": stat_df, f"옵션등급_{metric_name(s, kind)}": table})


# ---------- R3 포지션 4칸 ----------
QUAD = {(True, True): "① 핵심(많이·비싸게)", (True, False): "② 박리다매(많이·싸게)",
        (False, True): "③ 고단가 잠재(적게·비싸게)", (False, False): "④ 점검(적게·싸게)"}
QUAD_COLOR = {"①": C_GOOD, "②": C_MAIN, "③": C_WARN, "④": C_BAD}
QUAD_ACTION = {"①": "재고·광고 최우선 유지", "②": "묶음 옵션으로 개당 매출 올리기",
               "③": "노출·광고를 늘려 판매량 키우기", "④": "상세페이지·가격 점검, 정리 후보"}


def r3_position(df: pd.DataFrame, s: Schema) -> Result:
    q = f"어떤 {s.group}이(가) 많이 팔리고, 어떤 것이 비싸게 팔리나? (4칸 지도)"
    if not (s.group and s.amount and s.quantity):
        return _fail("R3", q, "금액 열과 수량 열이 둘 다 있어야 해요.")
    g = group_totals(df, s)
    g = g[(g[s.quantity] > 0) & (g[s.amount] > 0)].copy()
    if len(g) < 4:
        return _fail("R3", q, "판매가 있는 항목이 4개 미만이라 4칸으로 나누기 어려워요.")
    mq, mp = g[s.quantity].median(), g["개당 매출"].median()
    g["구역"] = [QUAD[(a >= mq, b >= mp)] for a, b in zip(g[s.quantity], g["개당 매출"])]
    total = g[s.amount].sum()
    fig = go.Figure()
    for qn in QUAD.values():
        d = g[g["구역"] == qn]
        fig.add_trace(go.Scatter(x=d[s.quantity], y=d["개당 매출"], mode="markers", name=qn,
                                 marker=dict(size=np.clip(np.sqrt(d[s.amount] / total) * 120, 7, 40),
                                             color=QUAD_COLOR[qn[0]], opacity=0.8, line=dict(color="white", width=1)),
                                 hovertext=d[s.group], hovertemplate="%{hovertext}<br>판매량 %{x:,.0f} · 개당 %{y:,.0f}원<extra></extra>"))
    fig.add_vline(x=mq, line_dash="dash", line_color=C_MID)
    fig.add_hline(y=mp, line_dash="dash", line_color=C_MID)
    _layout(fig, 480, showlegend=True, legend=dict(orientation="h", y=-0.18))
    fig.update_xaxes(type="log", title=f"{s.quantity} (로그 눈금)")
    fig.update_yaxes(title="개당 매출(원)")
    single = "판매옵션수" in g
    summ = g.groupby("구역").agg(상품수=(s.group, "size"), 매출합계=(s.amount, "sum"),
                               **({"단품수": ("판매옵션수", lambda x: int((x == 1).sum()))} if single else {})).reindex(QUAD.values()).fillna(0).reset_index()
    summ["매출비중"] = summ["매출합계"] / total
    summ["권장 행동"] = summ["구역"].map(lambda x: QUAD_ACTION[x[0]])
    ex = {qn: g[g["구역"] == qn].nlargest(3, s.amount)[s.group].tolist() for qn in QUAD.values()}
    facts = {"median_quantity": float(mq), "median_unit_price": round(float(mp), 0),
             "quadrants": summ.round(4).to_dict(orient="records"), "examples_top3_by_amount": ex}
    core = summ.iloc[0]
    summary = [f"기준선은 중앙값(판매량 {mq:,.0f}개, 개당 {mp:,.0f}원)입니다.",
               f"① 핵심 {int(core['상품수'])}개가 매출의 {core['매출비중']:.0%}를 만듭니다."]
    gem = summ.iloc[2]
    if gem["상품수"]:
        summary.append(f"③ 고단가 잠재 {int(gem['상품수'])}개(예: {', '.join(ex[QUAD[(False, True)]][:2])})는 광고 시험 후보입니다.")
    table = g.sort_values(["구역", s.amount], ascending=[True, False])
    return Result("R3", q, "포지션 4칸 지도", fig, summ, facts, summary,
                  [f"{k} {v}" for k, v in QUAD_ACTION.items()], "점 크기는 매출 크기. 개당 매출은 할인·묶음이 섞인 평균입니다.",
                  {"포지션_요약": summ, "포지션_상품별": table})


# ---------- R4 기간 비교 ----------
def r4_period(df: pd.DataFrame, s: Schema, kind: str = "quantity", n: int = 15) -> Result:
    col = metric_col(s, kind)
    q = f"지난 기간보다 {metric_name(s, kind)}이(가) 늘어난/줄어든 {s.group}은(는)?"
    if not (s.period and col and s.group):
        return _fail("R4", q, "기간이 2개 이상이어야 해요. 같은 양식 파일을 2개 이상 올려 주세요.")
    periods = list(pd.unique(df[s.period]))
    if len(periods) < 2:
        return _fail("R4", q, "기간이 1개뿐이에요.")
    a, b = periods[0], periods[-1]
    p = df.pivot_table(index=s.group, columns=s.period, values=col, aggfunc="sum", fill_value=0)
    p = p[[a, b]].rename(columns={a: "이전", b: "최근"})
    p["증감"] = p["최근"] - p["이전"]
    p["증감률"] = (p["증감"] / p["이전"]).where(p["이전"] > 0)

    def status(r):
        if r["이전"] == 0 and r["최근"] > 0:
            return "신규"
        if r["이전"] > 0 and r["최근"] == 0:
            return "중단(0)"
        if pd.isna(r["증감률"]):
            return "-"
        return "성장" if r["증감률"] >= 0.2 else "하락" if r["증감률"] <= -0.2 else "유지"
    p["상태"] = p.apply(status, axis=1)
    p = p[(p["이전"] > 0) | (p["최근"] > 0)]
    p["합계"] = p["이전"] + p["최근"]
    top = p.sort_values("합계", ascending=False).head(n).reset_index()
    sn = short_names(top[s.group].tolist(), 24)
    fig = go.Figure()
    for _, r in top.iterrows():
        up = r["최근"] >= r["이전"]
        fig.add_trace(go.Scatter(x=[r["이전"], r["최근"]], y=[sn[r[s.group]]] * 2, mode="lines",
                                 line=dict(color="#BDEBDF" if up else "#FAD3CA", width=5), hoverinfo="skip",
                                 showlegend=False))
    lab = [sn[x] for x in top[s.group]]
    fig.add_trace(go.Scatter(x=top["이전"], y=lab, mode="markers", name=str(a), marker=dict(size=11, color=C_LIGHT),
                             hovertemplate=f"{a}: %{{x:,.0f}}<extra></extra>"))
    fig.add_trace(go.Scatter(x=top["최근"], y=lab, mode="markers", name=str(b), marker=dict(size=11, color=C_MAIN),
                             hovertemplate=f"{b}: %{{x:,.0f}}<extra></extra>"))
    _layout(fig, 90 + 34 * len(top), showlegend=True, legend=dict(orientation="h", y=1.06))
    fig.update_yaxes(categoryorder="array", categoryarray=lab[::-1])
    counts = p["상태"].value_counts().to_dict()
    gains = p.nlargest(3, "증감").reset_index()
    drops = p.nsmallest(3, "증감").reset_index()
    stopped = p[p["상태"] == "중단(0)"].nlargest(5, "이전").reset_index()
    facts = {"metric": metric_name(s, kind), "before": str(a), "after": str(b),
             "total_before": float(p["이전"].sum()), "total_after": float(p["최근"].sum()),
             "status_counts": {k: int(v) for k, v in counts.items()},
             "top_gains": gains[[s.group, "이전", "최근"]].to_dict(orient="records"),
             "top_drops": drops[[s.group, "이전", "최근"]].to_dict(orient="records"),
             "stopped_to_zero": stopped[[s.group, "이전"]].to_dict(orient="records")}
    tb, ta = p["이전"].sum(), p["최근"].sum()
    summary = [f"전체 {metric_name(s, kind)}: {fmt(tb, kind)} → {fmt(ta, kind)} ({(ta - tb) / tb:+.0%})" if tb else "",
               f"가장 크게 늘어난 것: {gains.iloc[0][s.group]} ({gains.iloc[0]['이전']:,.0f}→{gains.iloc[0]['최근']:,.0f})"]
    if len(stopped):
        summary.append(f"최근 0이 된 것 {len(stopped)}개 — 예: {stopped.iloc[0][s.group]} (품절·노출 확인)")
    table = p.sort_values("합계", ascending=False).drop(columns="합계").reset_index()
    return Result("R4", q, f"기간 비교 — {a} vs {b}", fig, table.head(n), facts, [x for x in summary if x],
                  ["0이 된 항목은 품절·노출 중단부터 확인", "크게 늘어난 항목은 재고 확보"],
                  "증감률 ±20% 기준으로 성장/하락을 나눴습니다.", {f"기간비교_{metric_name(s, kind)}": table})


# ---------- R6 순위 이동 ----------
def r6_rankshift(df: pd.DataFrame, s: Schema, n: int = 5) -> Result:
    q = f"판매량 순위와 매출 순위가 다른 {s.group}은(는)? 왜 다른가?"
    if not (s.group and s.amount and s.quantity):
        return _fail("R6", q, "금액 열과 수량 열이 둘 다 있어야 해요.")
    g = group_totals(df, s)
    g["판매량 순위"] = g[s.quantity].rank(ascending=False, method="first").astype(int)
    g["매출 순위"] = g[s.amount].rank(ascending=False, method="first").astype(int)
    sel = g[(g["판매량 순위"] <= n) | (g["매출 순위"] <= n)].sort_values("매출 순위").copy()
    sel["순위 변화"] = sel["판매량 순위"] - sel["매출 순위"]
    sn = short_names(sel[s.group].tolist(), 22)
    cap = n + 1
    fig = go.Figure()
    for _, r in sel.iterrows():
        y0, y1 = min(r["판매량 순위"], cap), min(r["매출 순위"], cap)
        c = C_GOOD if y1 < y0 else C_BAD if y1 > y0 else C_LIGHT
        fig.add_trace(go.Scatter(x=[0, 1], y=[y0, y1], mode="lines+markers", line=dict(color=c, width=3),
                                 marker=dict(size=10, color=c), hoverinfo="skip"))
        fig.add_annotation(x=0, y=y0, text=f"{sn[r[s.group]]} {r['판매량 순위']}위", xanchor="right", showarrow=False, xshift=-8)
        fig.add_annotation(x=1, y=y1, text=f"{r['매출 순위']}위 {sn[r[s.group]]} ({r['개당 매출']:,.0f}원)",
                           xanchor="left", showarrow=False, xshift=8)
    _layout(fig, 80 + 44 * len(sel))
    fig.update_xaxes(range=[-1.2, 2.2], tickvals=[0, 1], ticktext=["판매량 순위", "매출 순위"], side="top", showgrid=False)
    fig.update_yaxes(autorange="reversed", visible=False)
    up = sel[sel["순위 변화"] > 0].sort_values("순위 변화", ascending=False)
    dn = sel[sel["순위 변화"] < 0].sort_values("순위 변화")
    summary = ["매출 = 판매량 × 개당 매출이라 개당 매출이 순위를 바꿉니다."]
    if len(up):
        r = up.iloc[0]
        summary.append(f"{r[s.group]}: 판매량 {r['판매량 순위']}위 → 매출 {r['매출 순위']}위 (개당 {r['개당 매출']:,.0f}원)")
    if len(dn):
        r = dn.iloc[0]
        summary.append(f"{r[s.group]}: 판매량 {r['판매량 순위']}위 → 매출 {r['매출 순위']}위 (개당 {r['개당 매출']:,.0f}원)")
    cols = [s.group, "판매량 순위", "매출 순위", "순위 변화", s.quantity, s.amount, "개당 매출"]
    facts = {"rows": sel[cols].round(0).to_dict(orient="records"),
             "median_unit_price_all": round(float(g["개당 매출"].median()), 0)}
    return Result("R6", q, "판매량 순위 vs 매출 순위", fig, sel[cols], facts, summary,
                  ["개당 매출 높은 상품은 노출 확대", "많이 팔리지만 싼 상품은 묶음 옵션"], "",
                  {"순위비교": sel[cols]})


# ---------- 카탈로그 ----------
CATALOG = {
    "R1": dict(label="순위 TOP N", chart="가로 막대", fn=r1_top, kinds=True),
    "R2": dict(label="옵션 쏠림(박스차트)", chart="박스차트 + 신호등", fn=r2_spread, kinds=True),
    "R3": dict(label="포지션 4칸", chart="산점도", fn=r3_position, kinds=False),
    "R4": dict(label="기간 비교", chart="아령 차트", fn=r4_period, kinds=True),
    "R6": dict(label="순위 이동", chart="슬로프 차트", fn=r6_rankshift, kinds=False),
}


def run(key: str, df: pd.DataFrame, s: Schema, kind: str | None = None, n: int | None = None) -> Result:
    meta = CATALOG[key]
    kw = {}
    if meta["kinds"] and kind:
        kw["kind"] = kind
    if n and key in ("R1", "R2"):
        kw["n"] = n
    try:
        return meta["fn"](df, s, **kw)
    except Exception as e:  # 계산 실패는 화면에 이유만
        return _fail(key, meta["label"], f"계산 중 오류: {e}")


def suggest(df: pd.DataFrame, s: Schema) -> list[dict]:
    """규칙 기반 질문 후보 (AI가 없을 때 그대로 사용, 있을 때는 AI 후보와 비교 검증용)."""
    out = []
    if s.group and s.amount:
        out.append(dict(recipe="R1", kind="amount", question=f"매출 TOP5 {s.group}은(는)?", reason="매출 상위를 먼저 봅니다."))
    if s.group and s.quantity:
        out.append(dict(recipe="R1", kind="quantity", question=f"판매량 TOP5 {s.group}은(는)?", reason="많이 팔린 순서."))
    if s.group and s.amount and s.quantity:
        out.append(dict(recipe="R6", kind=None, question="판매량 순위와 매출 순위가 다른 상품은? 왜?", reason="개당 매출 차이를 봅니다."))
    if s.group and s.item and (s.quantity or s.amount):
        sold = df[df[s.quantity or s.amount] > 0]
        multi = (sold.groupby(s.group)[s.item].nunique() >= 5).sum()
        if multi:
            out.append(dict(recipe="R2", kind="quantity" if s.quantity else "amount",
                            question="TOP5 상품의 옵션 판매가 한쪽에 몰려 있나?", reason=f"옵션 5개 이상 상품 {multi}개."))
    if s.group and s.amount and s.quantity:
        out.append(dict(recipe="R3", kind=None, question="많이 팔리는 상품 vs 비싸게 팔리는 상품 (4칸 지도)", reason="옵션 수와 상관없이 모든 상품 비교."))
    if s.period and df[s.period].nunique() >= 2:
        out.append(dict(recipe="R4", kind="quantity" if s.quantity else "amount",
                        question="지난 기간보다 늘어난/줄어든 상품은?", reason=f"기간 {df[s.period].nunique()}개."))
    return out


KEYWORDS = [("R4", r"늘|줄|지난|전월|비교|변화|증감|기간"), ("R6", r"순위.*(다른|차이)|왜.*순위"),
            ("R2", r"쏠|몰|분포|고르|옵션|박스"), ("R3", r"포지션|단가|비싸|싸게|4칸|산점"),
            ("R1", r"top|탑|순위|많이|상위|1등|베스트")]


def match_question(text: str) -> dict | None:
    """AI 없이 직접 입력 질문을 레시피로 연결."""
    import re
    t = text.lower()
    for key, pat in KEYWORDS:
        if re.search(pat, t):
            kind = "amount" if re.search(r"매출|금액|돈|원", t) else "quantity"
            return dict(recipe=key, kind=kind if CATALOG[key]["kinds"] else None, question=text, reason="질문 단어로 연결")
    return None
