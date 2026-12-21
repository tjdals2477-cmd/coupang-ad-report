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
    ids: dict = field(default_factory=dict)    # 상품명 → 등록상품ID·주요 옵션 (엑셀 ID 칸용)
    oids: dict = field(default_factory=dict)   # (상품명, 옵션명) → 옵션ID
    group: str = ""
    item: str = ""
    diag: pd.DataFrame | None = None   # 품목별 진단표 (상품 · 판정 · 매출 변화 · 핵심 근거 · 함께 볼 숫자 · 할 일)


def _man(x: float) -> str:
    if pd.isna(x):
        return "-"
    return f"{x / 10000:,.0f}만" if abs(x) >= 10000 else f"{x:,.0f}원"


def _chg(a: float, b: float) -> str:
    return f"{_man(a)} → {_man(b)} ({'+' if b >= a else '−'}{_man(abs(b - a))})"


def _pp(a, b, pct=True) -> str:
    if pd.isna(a) or pd.isna(b):
        return ""
    return f"{a:.1%}→{b:.1%}" if pct else f"{a:.0f}→{b:.0f}%"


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


def _idcol(df: pd.DataFrame, keys: tuple[str, ...]) -> str | None:
    return next((c for c in df.columns if str(c).replace(" ", "").lower() in keys), None)


def _idstr(v) -> str:
    try:
        return str(int(float(v)))
    except (TypeError, ValueError):
        return str(v)


def id_map(df: pd.DataFrame, s: Schema) -> dict:
    """상품별 쿠팡 검색용 ID. 주요 옵션 = 매출이 가장 많이 줄어든 옵션(기간 비교) 또는 가장 많이 판 옵션."""
    pc = _idcol(df, ("등록상품id", "노출상품id", "상품id"))
    oc = _idcol(df, ("옵션id",))
    if not s.group or not (pc or oc):
        return {}
    out = {}
    val = s.amount or s.quantity
    for name, d in df.groupby(s.group, dropna=True):
        pl = list(dict.fromkeys(_idstr(x) for x in d[pc].dropna())) if pc else []
        m = {"pid": ", ".join(pl[:4]) + (f" 외 {len(pl) - 4}개" if len(pl) > 4 else ""), "oid": "", "oname": ""}
        if oc and val:
            keys = [oc] + ([s.item] if s.item else [])
            if s.period and d[s.period].nunique() >= 2:
                per = list(pd.unique(df[s.period]))
                pv = d.pivot_table(index=keys, columns=s.period, values=val, aggfunc="sum", fill_value=0)
                pv = pv.reindex(columns=[x for x in per if x in pv.columns])
                diff = pv.iloc[:, -1] - pv.iloc[:, 0]
                k = diff.idxmin() if diff.min() < 0 else pv.sum(axis=1).idxmax()
            else:
                k = d.groupby(keys)[val].sum().idxmax()
            k = k if isinstance(k, tuple) else (k,)
            m["oid"] = _idstr(k[0])
            m["oname"] = str(k[1]) if len(k) > 1 else ""
        out[name] = m
    return out


def id_line(ids: dict, name) -> str:
    """차트 호버 맨 윗줄."""
    m = ids.get(name)
    if not m:
        return ""
    parts = ([f"등록상품ID {m['pid']}"] if m["pid"] else []) + ([f"옵션ID {m['oid']}"] if m["oid"] else [])
    return "<b>" + " · ".join(parts) + "</b><br>" if parts else ""


def id_cell(ids: dict, name) -> str:
    """진단표 칸: 등록상품 / 주요 옵션(옵션명)."""
    m = ids.get(name)
    if not m:
        return "-"
    on = m["oname"].split(",", 1)[-1].strip()[:22] if m["oname"] else ""
    return " · ".join(x for x in [f"등록상품 {m['pid']}" if m["pid"] else "",
                                  f"옵션 {m['oid']}" + (f" ({on})" if on else "") if m["oid"] else ""] if x)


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


# ---------- 산점도: 점이 많으면 양 끝만 ----------
SCATTER_ALL = 15   # 전체가 이 개수 이하면(직접 추린 자료 등) 모두 표시
SCATTER_N = 8      # 많으면 효율 상위 N · 하위 N만


def extremes(d: pd.DataFrame, score: str, n: int = SCATTER_N, keep_all: int = SCATTER_ALL,
             eligible: pd.Series | None = None) -> tuple[pd.DataFrame, bool]:
    """산점도에 찍을 행. 전체가 keep_all 이하면 전부, 아니면 score 상위 n · 하위 n.
    eligible: 후보 조건(예: 매출 비중 0.5% 이상) — 아주 작은 상품이 양 끝을 차지하지 않게.
    반환: (찍을 행 + '_end' 열(상위/하위/''), 줄였는지)."""
    if len(d) <= keep_all:
        return d.assign(_end=""), False
    x = d[d[score].notna()]
    if eligible is not None:
        x = x[eligible.reindex(x.index).fillna(False).astype(bool)]
    if len(x) <= 2 * n:
        return x.assign(_end=""), len(x) < len(d)
    best = x.nlargest(n, score)
    worst = x.drop(best.index).nsmallest(n, score)
    return pd.concat([best.assign(_end="상위"), worst.assign(_end="하위")]), True


def text_pos(xs) -> list[str]:
    """이름 겹침을 줄이려고 x 순서대로 위·아래를 번갈아 붙인다."""
    order = np.argsort(np.asarray(list(xs), dtype=float))
    pos = [""] * len(order)
    for i, k in enumerate(order):
        pos[k] = "top center" if i % 2 == 0 else "bottom center"
    return pos


def rank_bars(names, values, colors, texts, hovers, title: str = "", xtitle: str = "") -> go.Figure:
    """효율 상위·하위 순위 막대 (위 = 좋음). 이름이 축에 붙어 겹치지 않는다. values는 % 숫자."""
    names, values = list(names), [float(v) for v in values]
    seen: dict[str, int] = {}
    labels = []
    for n in names:  # 짧은 이름이 같아도 막대가 합쳐지지 않게
        k = seen.get(n, 0)
        seen[n] = k + 1
        labels.append(n + "\u200b" * k)
    order = list(np.argsort(values))  # 아래→위 = 낮음→높음
    fig = go.Figure(go.Bar(
        y=[labels[i] for i in order], x=[values[i] for i in order], orientation="h",
        marker=dict(color=[colors[i] for i in order]), text=[texts[i] for i in order], textposition="outside",
        cliponaxis=False, hovertext=[hovers[i] for i in order], hovertemplate="%{hovertext}<extra></extra>"))
    fig.add_vline(x=0, line=dict(color=C_MID, width=1))
    _layout(fig, max(300, 30 * len(names) + 90), xaxis=dict(title=xtitle, ticksuffix="%"), yaxis=dict(automargin=True))
    lo, hi = min(values + [0]), max(values + [0])
    pad = (hi - lo) * 0.45 or 10
    fig.update_xaxes(range=[lo - (pad * 1.7 if lo < 0 else 0), hi + pad])
    if title:
        fig.update_layout(title=dict(text=title, font=dict(size=12.5, color=C_MID), x=0, xanchor="left", y=0.99, yanchor="top"),
                          margin=dict(t=58 if "<br>" in title else 40))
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
    ids = id_map(df, s)
    fig = go.Figure(go.Bar(x=top[col], y=[sn[x] for x in top[s.group]], orientation="h", marker=dict(color=C_MAIN, cornerradius=8),
                           text=[fmt(v, kind) for v in top[col]], textposition="outside",
                           hovertext=[id_line(ids, x) + str(x) for x in top[s.group]], hovertemplate="%{hovertext}<br>%{x:,.0f}<extra></extra>"))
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
    ids = id_map(df, s)
    oc = _idcol(df, ("옵션id",))
    oid = df.dropna(subset=[oc]).groupby([s.group, s.item])[oc].first().map(_idstr).to_dict() if oc else {}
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
                                 hovertext=[(f"<b>옵션ID {oid[(gname, r[s.item])]}</b> · 등록상품ID {ids.get(gname, {}).get('pid', '')}<br>"
                                             if (gname, r[s.item]) in oid else "") + f"{r[s.item]}<br>{r[col]:,.0f} · {r['등급']}" for r in gr],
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
    ids = id_map(df, s)
    fig = go.Figure()
    for qn in QUAD.values():
        d = g[g["구역"] == qn]
        fig.add_trace(go.Scatter(x=d[s.quantity], y=d["개당 매출"], mode="markers", name=qn,
                                 marker=dict(size=np.clip(np.sqrt(d[s.amount] / total) * 120, 7, 40),
                                             color=QUAD_COLOR[qn[0]], opacity=0.8, line=dict(color="white", width=1)),
                                 hovertext=[id_line(ids, x) + str(x) for x in d[s.group]], hovertemplate="%{hovertext}<br>판매량 %{x:,.0f} · 개당 %{y:,.0f}원<extra></extra>"))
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
    facts = {"quantity_col": s.quantity, "amount_col": s.amount,
             "median_quantity": float(mq), "median_unit_price": round(float(mp), 0),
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
    ids = id_map(df, s)
    cd = [id_line(ids, x) + str(x) for x in top[s.group]]
    fig.add_trace(go.Scatter(x=top["이전"], y=lab, mode="markers", name=str(a), marker=dict(size=11, color=C_LIGHT),
                             customdata=cd, hovertemplate=f"%{{customdata}}<br>{a}: %{{x:,.0f}}<extra></extra>"))
    fig.add_trace(go.Scatter(x=top["최근"], y=lab, mode="markers", name=str(b), marker=dict(size=11, color=C_MAIN),
                             customdata=cd, hovertemplate=f"%{{customdata}}<br>{b}: %{{x:,.0f}}<extra></extra>"))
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


# ---------- R5 매출 감소 원인 (유입 · 전환 · 주문당 결제액) ----------
CAUSE_COLOR = {"유입(노출)": C_MAIN, "전환(상세페이지)": C_BAD, "주문당 결제액": C_MID}
CAUSE_ACTION = {
    "유입(노출)": "검색 순위·광고 노출·아이템위너·품절 여부 확인",
    "전환(상세페이지)": "상세페이지 첫 화면·가격 비교·리뷰·옵션 구성 점검",
    "주문당 결제액": "할인·쿠폰 변화, 싼 옵션 쏠림 여부 확인",
    "판매 중단": "품절·판매중지·노출 제외 여부부터 확인",
    "아이템위너": "같은 상품 경쟁 판매자 가격·배송 확인, 위너 회복(가격·로켓그로스)",
}


def _find_col(df: pd.DataFrame, *keys: str) -> str | None:
    return next((c for c in df.columns if any(k in str(c) for k in keys)), None)


BULK = "대량 주문·취소 변동"
BULK_ACTION = ("일시적 변동 가능성 큼 — 광고·상세페이지 손대기 전에 큰 주문 고객(업체) 재구매 여부와 취소 사유(Wing 취소 내역)부터 확인, "
               "대량 묶음 옵션·대량 구매 문의 안내 검토")


def bulk_check(df: pd.DataFrame, s: Schema, name, a, b) -> dict | None:
    """주문 수는 그대로인데 주문당 매출만 크게 줄었고, 그 원인이 '한 주문에 여러 개 사던 큰 주문이 빠짐' 또는
    '취소 증가'로 설명되면 정보를 돌려준다. (상품 약화가 아니라 일시적 변동)"""
    qty = s.quantity
    if not (s.period and s.item and qty and s.orders and s.amount):
        return None
    d = df[df[s.group] == name]
    cancel = _find_col(d, "취소 금액")
    vals = [s.amount, s.orders, qty] + ([cancel] if cancel else [])
    g = d.groupby([s.item, s.period])[vals].sum(numeric_only=True).unstack(s.period).fillna(0)
    if (s.amount, a) not in g.columns or (s.amount, b) not in g.columns:
        return None
    R0, R1 = g[(s.amount, a)].sum(), g[(s.amount, b)].sum()
    O0, O1 = g[(s.orders, a)].sum(), g[(s.orders, b)].sum()
    if R1 >= R0 or O0 < 5 or O1 < O0 * 0.9:
        return None
    aov0, aov1 = R0 / O0, (R1 / O1 if O1 else 0)
    if aov1 > aov0 * 0.85:
        return None
    diff = g[(s.amount, b)] - g[(s.amount, a)]
    k = diff.idxmin()
    uo0 = g.loc[k, (qty, a)] / g.loc[k, (s.orders, a)] if g.loc[k, (s.orders, a)] else np.nan
    uo1 = g.loc[k, (qty, b)] / g.loc[k, (s.orders, b)] if g.loc[k, (s.orders, b)] else np.nan
    can0 = abs(g[(cancel, a)].sum()) if cancel else 0.0
    can1 = abs(g[(cancel, b)].sum()) if cancel else 0.0
    bulk = pd.notna(uo0) and uo0 >= 1.3 and (pd.isna(uo1) or uo1 <= uo0 * 0.8)
    canc = can1 - can0 >= 0.3 * (R0 - R1)
    if not (bulk or canc):
        return None
    on = str(k).split(",", 1)[-1].strip() if "," in str(k) else str(k)
    return {"option": k, "option_short": on, "opt_r0": float(g.loc[k, (s.amount, a)]), "opt_r1": float(g.loc[k, (s.amount, b)]),
            "opt_share": float(-diff[k] / (R0 - R1)), "uo0": uo0, "uo1": uo1, "o0": O0, "o1": O1,
            "aov0": aov0, "aov1": aov1, "can0": can0, "can1": can1, "bulk": bool(bulk), "cancel": bool(canc)}


def bulk_why(x: dict) -> str:
    w = [f"주문 {x['o0']:,.0f}→{x['o1']:,.0f}건 유지, 주문당 매출 {x['aov0']:,.0f}→{x['aov1']:,.0f}원 ({x['aov1'] / x['aov0'] - 1:+.0%})"]
    return " · ".join(w)


def bulk_more(x: dict) -> list[str]:
    m = [f"{x['option_short']} {_chg(x['opt_r0'], x['opt_r1'])}" + (" — 이 옵션 하나가 전체 감소보다 큼" if x["opt_share"] > 1 else f" (감소의 {x['opt_share']:.0%})")]
    if pd.notna(x["uo0"]):
        m.append(f"그 옵션 주문당 수량 {x['uo0']:.1f}→" + (f"{x['uo1']:.1f}개" if pd.notna(x["uo1"]) else "주문 없음"))
    if x["can1"] or x["can0"]:
        m.append(f"취소 {_man(x['can0'])}→{_man(x['can1'])}")
    return m


def r5_drop_cause(df: pd.DataFrame, s: Schema, n: int = 8) -> Result:
    """매출 = 조회 × 전환율(주문/조회) × 주문당 매출. 로그 분해로 감소액을 세 요인에 나눈다."""
    q = f"매출이 줄어든 {s.group}은(는) 노출 문제인가, 상세페이지 문제인가?"
    if not (s.period and s.amount and s.views and s.orders and s.group):
        return _fail("R5", q, "기간 2개 + 매출·조회·주문 열이 있어야 해요 (쿠팡 Wing 상품 인사이트 2개 기간).")
    periods = list(pd.unique(df[s.period]))
    if len(periods) < 2:
        return _fail("R5", q, "기간이 1개뿐이에요.")
    a, b = periods[0], periods[-1]
    cart, win = _find_col(df, "장바구니"), _find_col(df, "아이템위너")
    vals = [s.amount, s.views, s.orders] + [c for c in (cart,) if c]
    g = df.groupby([s.group, s.period])[vals].sum().unstack(s.period).fillna(0)
    if win:  # 아이템위너 비율은 조회 가중 평균
        w = df.assign(_wv=df[win].fillna(0) * df[s.views]).groupby([s.group, s.period])[["_wv", s.views]].sum()
        wr = (w["_wv"] / w[s.views].where(w[s.views] > 0)).unstack(s.period)
    rows = []
    for name in g.index:
        R0, R1 = g.loc[name, (s.amount, a)], g.loc[name, (s.amount, b)]
        if R1 >= R0 or R0 <= 0:
            continue
        V0, V1 = g.loc[name, (s.views, a)], g.loc[name, (s.views, b)]
        O0, O1 = g.loc[name, (s.orders, a)], g.loc[name, (s.orders, b)]
        row = {s.group: name, "이전 매출": R0, "최근 매출": R1, "매출 증감": R1 - R0,
               "이전 조회": V0, "최근 조회": V1, "조회 증감률": (V1 / V0 - 1) if V0 else np.nan,
               "이전 전환율": O0 / V0 if V0 else np.nan, "최근 전환율": O1 / V1 if V1 else np.nan,
               "이전 주문당 매출": R0 / O0 if O0 else np.nan, "최근 주문당 매출": R1 / O1 if O1 else np.nan}
        if cart:
            C0, C1 = g.loc[name, (cart, a)], g.loc[name, (cart, b)]
            row["이전 장바구니율"] = C0 / V0 if V0 else np.nan
            row["최근 장바구니율"] = C1 / V1 if V1 else np.nan
        if win:
            row["이전 아이템위너"] = wr.loc[name, a] if a in wr else np.nan
            row["최근 아이템위너"] = wr.loc[name, b] if b in wr else np.nan
        d = R1 - R0
        if V1 == 0:
            parts, row["주원인"] = {"유입(노출)": d, "전환(상세페이지)": 0.0, "주문당 결제액": 0.0}, "판매 중단"
        elif V0 == 0 or O0 == 0:
            parts, row["주원인"] = {"유입(노출)": 0.0, "전환(상세페이지)": 0.0, "주문당 결제액": d}, "판단 어려움(이전 주문 0)"
        elif O1 == 0 or R1 <= 0:  # 주문 0 또는 취소로 순매출 0 이하: 조회 감소분만큼은 유입, 나머지는 전환
            tv = max(d, R0 * (V1 / V0 - 1)) if V1 < V0 else 0.0
            parts = {"유입(노출)": tv, "전환(상세페이지)": d - tv, "주문당 결제액": 0.0}
            row["주원인"] = min(parts, key=parts.get)
        else:
            lv, lc, lp = np.log(V1 / V0), np.log((O1 / V1) / (O0 / V0)), np.log((R1 / O1) / (R0 / O0))
            tot = lv + lc + lp
            parts = {k: d * v / tot if tot else 0.0
                     for k, v in {"유입(노출)": lv, "전환(상세페이지)": lc, "주문당 결제액": lp}.items()}
            row["주원인"] = min(parts, key=parts.get)
        row.update(parts)
        bk = bulk_check(df, s, name, a, b) if row["주원인"] not in ("판매 중단",) else None
        if bk:
            row["주원인"], row["_bulk"] = BULK, bk
        sig = []
        if win and pd.notna(row.get("이전 아이템위너")) and pd.notna(row.get("최근 아이템위너"))                 and row["최근 아이템위너"] <= row["이전 아이템위너"] - 10:
            sig.append(f"아이템위너 {row['이전 아이템위너']:.0f}→{row['최근 아이템위너']:.0f}%")
        if V0 and V1 / V0 <= 0.7:
            sig.append(f"조회 {V1 / V0 - 1:+.0%}")
        if cart and V0 and V1 and row["이전 장바구니율"] and row["최근 장바구니율"] <= row["이전 장바구니율"] * 0.7:
            sig.append("장바구니율↓(상세페이지 매력)")
        if cart and V0 and V1 and O0 and row["최근 장바구니율"] >= row["이전 장바구니율"] * 0.95                 and pd.notna(row["최근 전환율"]) and row["최근 전환율"] <= row["이전 전환율"] * 0.8:
            sig.append("담고 안 삼(가격·배송 비교)")
        if O0 and O1 and row["최근 주문당 매출"] <= row["이전 주문당 매출"] * 0.85:
            sig.append("주문당 매출↓(할인·싼 옵션)")
        if V0 < 30:
            sig.append("조회 적음(참고용)")
        row["신호"] = " · ".join(sig)
        rows.append(row)
    if not rows:
        return _fail("R5", q, "최근 기간에 매출이 줄어든 상품이 없어요.")
    t = pd.DataFrame(rows).sort_values("매출 증감")
    top = t.head(n)
    sn = short_names(top[s.group].tolist(), 24)
    lab = [sn[x] for x in top[s.group]]
    ids = id_map(df, s)
    cd = [id_line(ids, x) + str(x) for x in top[s.group]]
    fig = go.Figure()
    for k in ("유입(노출)", "전환(상세페이지)", "주문당 결제액"):
        fig.add_trace(go.Bar(y=lab, x=top[k], name=k, orientation="h", marker=dict(color=CAUSE_COLOR[k], cornerradius=6),
                             customdata=cd, hovertemplate=f"%{{customdata}}<br>{k}: %{{x:,.0f}}원<extra></extra>"))
    _layout(fig, 110 + 42 * len(top), showlegend=True, barmode="relative", legend=dict(orientation="h", y=1.08))
    fig.update_yaxes(categoryorder="array", categoryarray=lab[::-1])
    fig.update_xaxes(title="매출 감소액을 원인별로 나눈 값(원)")
    counts = t["주원인"].value_counts().to_dict()
    tot_drop = t["매출 증감"].sum()
    by_cause = {k: float(t[k].sum()) for k in ("유입(노출)", "전환(상세페이지)", "주문당 결제액")}
    main = min(by_cause, key=by_cause.get)
    summary = [f"매출이 줄어든 {len(t)}개 상품, 합계 {fmt(-tot_drop, 'amount')} 감소.",
               f"감소액의 {by_cause[main] / tot_drop:.0%}가 {main} 때문입니다." if tot_drop else ""]
    r = top.iloc[0]
    summary.append(f"가장 많이 준 {r[s.group]}: 주원인 {r['주원인']} (조회 {r['이전 조회']:,.0f}→{r['최근 조회']:,.0f})")
    acts = [f"{k}: {CAUSE_ACTION[k]}" for k in dict.fromkeys(top["주원인"]) if k in CAUSE_ACTION][:3]
    nb = int((t["주원인"] == BULK).sum())
    if nb:
        acts.insert(0, f"{BULK} {nb}개: {BULK_ACTION}")
        summary.append(f"{nb}개는 주문 수는 그대로인데 큰 주문(여러 개 구매)이 빠지거나 취소돼 줄었습니다 — 상품이 약해진 게 아닐 수 있어요.")
    lost = top[top["신호"].str.contains("아이템위너", na=False)]
    if len(lost):
        acts.insert(0, f"아이템위너 하락 {len(lost)}개(예: {lost.iloc[0][s.group]}): {CAUSE_ACTION['아이템위너']}")
        summary.append(f"감소 상위 중 {len(lost)}개는 아이템위너 비율이 10%p 이상 떨어졌습니다 → 노출이 경쟁 판매자로 넘어갔을 가능성.")
    keep = [s.group, "주원인", "신호", "매출 증감", "이전 매출", "최근 매출", "조회 증감률", "이전 전환율", "최근 전환율",
            "이전 주문당 매출", "최근 주문당 매출"] + [c for c in ("이전 장바구니율", "최근 장바구니율", "이전 아이템위너", "최근 아이템위너") if c in t]
    facts = {"before": str(a), "after": str(b), "method": "매출=조회×(주문/조회)×(매출/주문), 로그 분해",
             "dropped_products": int(len(t)), "total_drop": float(tot_drop), "drop_by_cause": by_cause,
             "main_cause_counts": {k: int(v) for k, v in counts.items()},
             "top": top[keep].round(4).to_dict(orient="records")}
    caution = ("'조회'는 상세페이지 방문 수라 검색 노출수 자체는 아닙니다. 노출 문제로 보이면 광고 보고서의 노출수로 한 번 더 확인하세요."
               + (" 조회가 30 미만인 상품은 전환율이 크게 흔들립니다." if (top["이전 조회"] < 30).any() else ""))
    drows = []
    for _, x in top.iterrows():
        c = x["주원인"]
        if c == "판매 중단":
            why = "최근 조회 0"
        elif c == "유입(노출)":
            why = f"조회 {x['이전 조회']:,.0f}→{x['최근 조회']:,.0f}" + (f" ({x['조회 증감률']:+.0%})" if pd.notna(x["조회 증감률"]) else "")
        elif c == "전환(상세페이지)":
            why = f"구매전환율 {_pp(x['이전 전환율'], x['최근 전환율'])}"
        elif c == "주문당 결제액":
            why = f"주문당 매출 {_man(x['이전 주문당 매출'])}→{_man(x['최근 주문당 매출'])}"
        elif c == BULK:
            why = bulk_why(x["_bulk"])
        else:
            why = "이전 주문이 없어 비교 어려움"
        more = (bulk_more(x["_bulk"]) if c == BULK else []) + [f"조회 {x['이전 조회']:,.0f}→{x['최근 조회']:,.0f}"]
        if _pp(x["이전 전환율"], x["최근 전환율"]):
            more.append(f"전환율 {_pp(x['이전 전환율'], x['최근 전환율'])}")
        if "이전 아이템위너" in x and _pp(x.get("이전 아이템위너"), x.get("최근 아이템위너"), False) and "아이템위너" not in x["신호"]:
            more.append(f"위너 {_pp(x['이전 아이템위너'], x['최근 아이템위너'], False)}")
        if x["신호"]:
            more.append(x["신호"])
        act = BULK_ACTION if c == BULK else CAUSE_ACTION["아이템위너"] if "아이템위너" in x["신호"] else CAUSE_ACTION.get(c, "숫자를 직접 확인")
        drows.append({s.group: x[s.group], "쿠팡 검색 ID": id_cell(ids, x[s.group]), "판정": c, "매출 변화": _chg(x["이전 매출"], x["최근 매출"]),
                      "핵심 근거": why, "함께 볼 숫자": " · ".join(more), "할 일": act})
    diag = pd.DataFrame(drows)
    return Result("R5", q, f"매출 감소 원인 — {a} vs {b}", fig, top[keep], facts, [x for x in summary if x], acts, caution,
                  {"감소원인_분해": t[[c for c in keep + ["유입(노출)", "전환(상세페이지)", "주문당 결제액"] if c in t]], "품목별_진단": diag},
                  diag=diag)


# ---------- R7 판매+광고 연결: 매출 감소 원인 확정 ----------
VERDICT_ACTION = {
    "판매 중단·노출 제외": "품절·판매중지·노출 제외부터 확인",
    "아이템위너 상실": "위너 판매자 가격·배송 확인 → 가격 조정 또는 로켓그로스로 위너 회복 (쿠팡 광고는 위너일 때만 노출)",
    "광고 노출 감소": "캠페인 예산 소진·입찰가·광고 OFF 여부 확인, 핵심 키워드 입찰 복구",
    "광고 클릭률 하락": "광고는 노출되는데 덜 눌림 → 썸네일·가격·리뷰 수 등 검색결과 경쟁력 점검",
    "자연 검색 유입 감소": "검색 순위 점검: 상품명 키워드·리뷰 수·판매량 지수, 경쟁 상품 신규 진입 확인",
    "상세페이지·가격(전환)": "썸네일·첫 화면·가격 비교·리뷰·옵션 구성 점검 (유입은 유지됨)",
    "주문당 결제액·기타": "할인·쿠폰, 싼 옵션 쏠림 확인",
    BULK: BULK_ACTION,
}
VERDICT_COLOR = {"광고 클릭": C_MAIN, "자연 조회": "#7CC4F2"}


def _pct(a, b):
    return (b / a - 1) if a else (np.nan if not b else np.inf)


def r7_ads_cause(df: pd.DataFrame, s: Schema, n: int = 10, linked=None) -> Result:
    q = f"매출이 줄어든 {s.group}의 원인은? (판매+광고 연결: 광고 노출 · 위너 · 자연 검색 · 상세페이지)"
    if linked is None or linked.table.empty:
        return _fail("R7", q, "판매 인사이트와 광고 보고서를 함께 올리고 '판매+광고 연결'을 켜 주세요.")
    t = linked.table
    periods = list(linked.ranges.keys())
    a, b = periods[0], periods[-1]
    A = t[t["기간"] == a].set_index(s.group)
    B = t[t["기간"] == b].set_index(s.group)
    rows = []
    for name in A.index.union(B.index):
        x = A.loc[name] if name in A.index else None
        y = B.loc[name] if name in B.index else None
        g = lambda r, c: float(r[c]) if r is not None and c in r and pd.notna(r[c]) else 0.0  # noqa: E731
        R0, R1 = g(x, s.amount), g(y, s.amount)
        if R0 <= 0 or R1 >= R0:
            continue
        V0, V1 = g(x, s.views), g(y, s.views)
        C0, C1 = g(x, "광고 클릭"), g(y, "광고 클릭")
        N0, N1 = g(x, "자연 조회"), g(y, "자연 조회")
        I0, I1 = g(x, "광고 노출"), g(y, "광고 노출")
        O0, O1 = g(x, s.orders), g(y, s.orders)
        W0 = float(x["아이템위너"]) if x is not None and "아이템위너" in x and pd.notna(x["아이템위너"]) else np.nan
        W1 = float(y["아이템위너"]) if y is not None and "아이템위너" in y and pd.notna(y["아이템위너"]) else np.nan
        cvr0, cvr1 = (O0 / V0 if V0 else np.nan), (O1 / V1 if V1 else np.nan)
        dv = V1 - V0
        bk = None
        if V1 == 0:
            v = "판매 중단·노출 제외"
        elif pd.notna(W0) and pd.notna(W1) and W1 <= W0 - 10 and dv < 0:
            v = "아이템위너 상실"
        elif (bk := bulk_check(df, s, name, a, b)):
            v = BULK
        elif dv < 0 and V0 and dv / V0 <= -0.15:
            dc, dn = C1 - C0, dv - (C1 - C0)   # 조회 변화 = 광고 클릭 변화 + 자연 조회 변화
            if dc < dn:
                v = "광고 노출 감소" if (I0 and I1 / I0 <= 0.8) else "광고 클릭률 하락"
            else:
                v = "자연 검색 유입 감소"
        elif pd.notna(cvr0) and pd.notna(cvr1) and cvr1 <= cvr0 * 0.8:
            v = "상세페이지·가격(전환)"
        else:
            v = "주문당 결제액·기타"
        rows.append({s.group: name, "판정": v, "매출 증감": R1 - R0, "이전 매출": R0, "최근 매출": R1,
                     "조회 증감": dv, "광고 클릭 증감": C1 - C0, "자연 조회 증감": dv - (C1 - C0),
                     "참고": "광고 클릭>조회(추정 불확실)" if (C0 > V0 or C1 > V1) else "",
                     "광고 노출 이전": I0, "광고 노출 최근": I1, "광고 노출 증감률": _pct(I0, I1),
                     "이전 아이템위너": W0, "최근 아이템위너": W1, "이전 전환율": cvr0, "최근 전환율": cvr1,
                     "이전 광고매출": g(x, "광고 매출"), "최근 광고매출": g(y, "광고 매출"),
                     "이전 자연매출": g(x, "자연 매출"), "최근 자연매출": g(y, "자연 매출"),
                     "이전 광고비": g(x, "광고비"), "최근 광고비": g(y, "광고비"), "_bulk": bk})
    if not rows:
        return _fail("R7", q, "최근 기간에 매출이 줄어든 상품이 없어요.")
    r = pd.DataFrame(rows).sort_values("매출 증감")
    r["광고 노출 증감률"] = r["광고 노출 증감률"].replace([np.inf, -np.inf], np.nan)
    top = r.head(n)
    sn = short_names(top[s.group].tolist(), 22)
    lab = [f"{sn[x]} · {v}" for x, v in zip(top[s.group], top["판정"])]
    ids = id_map(df, s)
    cd = [id_line(ids, x) + f"{x} · {v}" for x, v in zip(top[s.group], top["판정"])]
    fig = go.Figure()
    for k, c in (("광고 클릭 증감", "광고 클릭"), ("자연 조회 증감", "자연 조회")):
        fig.add_trace(go.Bar(y=lab, x=top[k], name=c, orientation="h", marker=dict(color=VERDICT_COLOR[c], cornerradius=6),
                             customdata=cd, hovertemplate=f"%{{customdata}}<br>{c} 변화: %{{x:+,.0f}}<extra></extra>"))
    _layout(fig, 120 + 44 * len(top), showlegend=True, barmode="relative", legend=dict(orientation="h", y=1.08))
    fig.update_yaxes(categoryorder="array", categoryarray=lab[::-1])
    fig.update_xaxes(title="조회(상세페이지 방문) 변화 = 광고 클릭 변화 + 자연 조회 변화")
    cnt = r["판정"].value_counts()
    by = r.groupby("판정")["매출 증감"].sum().sort_values()
    tot = r["매출 증감"].sum()
    summary = [f"매출이 줄어든 {len(r)}개, 합계 {fmt(-tot, 'amount')} 감소 · 연결률 광고 노출 {linked.match_imp:.0%}",
               "감소액 기준 원인: " + ", ".join(f"{k} {v / tot:.0%}" for k, v in by.items() if tot) ]
    f0 = top.iloc[0]
    summary.append(f"가장 많이 준 {f0[s.group]}: {f0['판정']} (광고 클릭 {f0['광고 클릭 증감']:+,.0f}, 자연 조회 {f0['자연 조회 증감']:+,.0f})")
    acts = [f"{k}: {VERDICT_ACTION[k]}" for k in by.index[:3]]
    keep = [s.group, "판정", "참고", "매출 증감", "이전 매출", "최근 매출", "조회 증감", "광고 클릭 증감", "자연 조회 증감", "광고 노출 증감률",
            "이전 아이템위너", "최근 아이템위너", "이전 전환율", "최근 전환율", "이전 광고매출", "최근 광고매출",
            "이전 자연매출", "최근 자연매출", "이전 광고비", "최근 광고비"]
    rng = {k: f"{v[0]:%m/%d}~{v[1]:%m/%d}" for k, v in linked.ranges.items()}
    facts = {"periods": rng, "match_ad_impressions": round(linked.match_imp, 3), "dropped_products": int(len(r)),
             "total_drop": float(tot), "drop_by_verdict": {k: float(v) for k, v in by.items()},
             "verdict_counts": {k: int(v) for k, v in cnt.items()},
             "rule": "조회=광고 클릭+자연 조회. 위너 -10%p↑=위너 상실, 주문 수 유지(-10% 이내)+주문당 매출 -15%↑이고 큰 주문(주문당 수량↓) 또는 취소 증가로 설명되면=대량 주문·취소 변동, 조회 -15%↑ 중 광고 노출 -30%↑이고 광고 클릭 감소가 절반 이상=광고 노출 감소, 그 외=자연 검색 감소, 조회 유지+전환율 -20%↑=상세페이지",
             "top": top[keep].round(4).to_dict(orient="records")}
    caution = (f"광고 기간: {', '.join(f'{k} {v}' for k, v in rng.items())} — 판매 파일 기간과 같아야 정확합니다. "
               "광고 클릭이 모두 상세페이지 조회로 잡힌다고 가정했습니다. 광고 매출은 14일 기준이라 자연 매출이 조금 작게 보일 수 있습니다.")
    full = r[keep]
    drows = []
    for _, x in top.iterrows():
        v, dc, dn = x["판정"], x["광고 클릭 증감"], x["자연 조회 증감"]
        imp = f"광고 노출 {x['광고 노출 증감률']:+.0%}" if pd.notna(x["광고 노출 증감률"]) else ""
        cv0, cv1 = x["이전 전환율"], x["최근 전환율"]
        why = {"판매 중단·노출 제외": "최근 조회 0",
               "아이템위너 상실": f"아이템위너 {_pp(x['이전 아이템위너'], x['최근 아이템위너'], False)}",
               "광고 노출 감소": f"광고 클릭 {dc:+,.0f} (자연 {dn:+,.0f})" + (f" · {imp}" if imp else ""),
               "광고 클릭률 하락": f"광고 노출 유지, 광고 클릭 {dc:+,.0f}",
               "자연 검색 유입 감소": f"자연 조회 {dn:+,.0f} (광고 {dc:+,.0f})",
               "상세페이지·가격(전환)": f"구매전환율 {_pp(cv0, cv1)} (조회 {x['조회 증감']:+,.0f})",
               BULK: bulk_why(x["_bulk"]) if v == BULK else "",
               }.get(v, "조회·전환 유지 → 주문당 매출 감소")
        more = (bulk_more(x["_bulk"]) if v == BULK else []) + [f"조회 {x['조회 증감']:+,.0f} = 광고 {dc:+,.0f} + 자연 {dn:+,.0f}"]
        if _pp(x["이전 아이템위너"], x["최근 아이템위너"], False) and v != "아이템위너 상실":
            more.append(f"위너 {_pp(x['이전 아이템위너'], x['최근 아이템위너'], False)}")
        if _pp(cv0, cv1) and v != "상세페이지·가격(전환)":
            more.append(f"전환율 {_pp(cv0, cv1)}")
        if x["이전 광고비"] or x["최근 광고비"]:
            more.append(f"광고비 {_man(x['이전 광고비'])}→{_man(x['최근 광고비'])}")
        else:
            more.append("광고 안 함")
        if imp and v != "광고 노출 감소":
            more.append(imp)
        if x["참고"]:
            more.append(x["참고"])
        act = VERDICT_ACTION.get(v, "")
        cvr = cv1 if pd.notna(cv1) else cv0
        if v in ("광고 노출 감소", "광고 클릭률 하락") and pd.notna(cvr) and cvr < 0.02:
            act = f"전환율 {cvr:.1%}로 낮음 → 상세페이지 먼저 개선 후 광고 복구"
        elif v == "자연 검색 유입 감소" and not (x["이전 광고비"] or x["최근 광고비"]) and pd.notna(cvr) and cvr >= 0.1:
            act = f"광고 안 하는데 전환율 {cvr:.0%}로 높음 → 소액 광고 시험 1순위"
        drows.append({s.group: x[s.group], "쿠팡 검색 ID": id_cell(ids, x[s.group]), "판정": v, "매출 변화": _chg(x["이전 매출"], x["최근 매출"]),
                      "핵심 근거": why, "함께 볼 숫자": " · ".join(more), "할 일": act})
    diag = pd.DataFrame(drows)
    return Result("R7", q, f"판매+광고 연결 — {a} vs {b}", fig, top[keep], facts, [x for x in summary if x], acts, caution,
                  {"판매광고_원인판정": full, "품목별_진단": diag, "상품x기간_연결표": linked.table}, diag=diag)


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
    ids = id_map(df, s)
    cap = n + 1
    fig = go.Figure()
    for _, r in sel.iterrows():
        y0, y1 = min(r["판매량 순위"], cap), min(r["매출 순위"], cap)
        c = C_GOOD if y1 < y0 else C_BAD if y1 > y0 else C_LIGHT
        fig.add_trace(go.Scatter(x=[0, 1], y=[y0, y1], mode="lines+markers", line=dict(color=c, width=3),
                                 marker=dict(size=10, color=c), hoverinfo="text",
                                 hovertext=[id_line(ids, r[s.group]) + f"{r[s.group]}<br>판매량 {r['판매량 순위']}위 → 매출 {r['매출 순위']}위"] * 2))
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
# ---------- R8 판매처(채널)별 ----------
def r8_channel(df: pd.DataFrame, s: Schema) -> Result:
    q = "판매처(채널)별 매출은 어디서 얼마나 나오나?"
    col = s.amount or s.quantity
    kind = "amount" if s.amount else "quantity"
    if not (s.channel and col):
        return _fail("R8", q, "판매처·채널 열과 매출(또는 판매량) 열이 있어야 해요.")
    vals = [c for c in (s.amount, s.quantity, s.orders) if c]
    g = df.groupby(s.channel)[vals].sum(numeric_only=True).sort_values(col, ascending=False)
    total = g[col].sum()
    g["비중"] = g[col] / total if total else 0
    if s.amount and s.orders:
        g["주문당 매출"] = (g[s.amount] / g[s.orders]).where(g[s.orders] > 0)
    if s.group:
        g["판매 상품 수"] = df[df[col] > 0].groupby(s.channel)[s.group].nunique().reindex(g.index).fillna(0).astype(int)
    fig = go.Figure()
    per = list(pd.unique(df[s.period])) if s.period and df[s.period].nunique() >= 2 else []
    ch = g.index.tolist()
    if per:
        pv = df.groupby([s.channel, s.period])[col].sum().unstack(s.period).reindex(index=ch, columns=per).fillna(0)
        for i, p in enumerate(per):
            fig.add_bar(y=ch, x=pv[p], orientation="h", name=str(p), marker=dict(color=C_LIGHT if i < len(per) - 1 else C_MAIN, cornerradius=6),
                        text=[fmt(v, kind) for v in pv[p]], textposition="outside")
        for p in per:
            g[f"{p}"] = pv[p]
        g["변화"] = (pv[per[-1]] - pv[per[0]])
        g["변화율"] = (g["변화"] / pv[per[0]]).where(pv[per[0]] > 0)
    else:
        fig.add_bar(y=ch, x=g[col], orientation="h", marker=dict(color=C_MAIN, cornerradius=8),
                    text=[f"{fmt(v, kind)} ({r:.0%})" for v, r in zip(g[col], g["비중"])], textposition="outside")
    _layout(fig, 90 + (34 * len(ch) * max(1, len(per)) if per else 48 * len(ch)), barmode="group", showlegend=bool(per),
            legend=dict(orientation="h", y=1.08))
    fig.update_yaxes(autorange="reversed")
    top = g.iloc[0]
    summary = [f"{g.index[0]}이(가) {metric_name(s, kind)}의 {top['비중']:.0%}를 차지합니다 ({len(g)}개 판매처)."]
    if len(g) > 1 and top["비중"] >= 0.7:
        summary.append(f"한 판매처 의존도가 높습니다 — {g.index[0]} 정책·광고비 변화에 매출 전체가 흔들릴 수 있어요.")
    acts = []
    if per:
        up = g["변화"].idxmax(); dn = g["변화"].idxmin()
        summary.append(f"{per[0]} → {per[-1]}: 가장 늘어난 곳 {up} ({_chg(g.loc[up, per[0]], g.loc[up, per[-1]])}), "
                       f"가장 줄어든 곳 {dn} ({_chg(g.loc[dn, per[0]], g.loc[dn, per[-1]])}).")
        if g.loc[dn, "변화"] < 0:
            acts.append(f"{dn}에서 줄어든 상품을 '지난 기간보다 줄어든 상품' 분석에서 판매처 필터로 확인하세요.")
    big = g[g[s.orders] >= 20] if s.orders else g.iloc[0:0]
    if "주문당 매출" in g and big["주문당 매출"].notna().sum() >= 2:
        hi = big["주문당 매출"].idxmax()
        summary.append(f"주문당 매출은 {hi}가 가장 큽니다 ({g.loc[hi, '주문당 매출']:,.0f}원) — 대량·B2B 주문이 몰리는 곳인지 확인.")
    acts.append("비중 작은 판매처는 상위 상품만 골라 등록·가격을 맞추면 적은 노력으로 매출을 늘릴 수 있어요.")
    table = g.reset_index()
    facts = {"channel_column": s.channel, "metric": metric_name(s, kind), "periods": [str(p) for p in per],
             "channels": [{"name": str(i), "value": float(r[col]), "share": round(float(r["비중"]), 4),
                           **({"change": float(r["변화"])} if per else {})} for i, r in g.head(12).iterrows()]}
    return Result("R8", q, "판매처별 매출", fig, table, facts, summary, acts, "",
                  {"판매처별": table})


CATALOG = {
    "R1": dict(label="순위 TOP N", chart="가로 막대", fn=r1_top, kinds=True),
    "R2": dict(label="옵션 쏠림(박스차트)", chart="박스차트 + 신호등", fn=r2_spread, kinds=True),
    "R3": dict(label="포지션 4칸", chart="산점도", fn=r3_position, kinds=False),
    "R4": dict(label="기간 비교", chart="아령 차트", fn=r4_period, kinds=True),
    "R5": dict(label="매출 감소 원인", chart="원인별 막대", fn=r5_drop_cause, kinds=False),
    "R7": dict(label="판매+광고 원인 확정", chart="유입 분해 막대", fn=r7_ads_cause, kinds=False),
    "R6": dict(label="순위 이동", chart="슬로프 차트", fn=r6_rankshift, kinds=False),
    "R8": dict(label="판매처별 비중", chart="가로 막대", fn=r8_channel, kinds=False),
}


def run(key: str, df: pd.DataFrame, s: Schema, kind: str | None = None, n: int | None = None, linked=None) -> Result:
    meta = CATALOG[key]
    kw = {}
    if meta["kinds"] and kind:
        kw["kind"] = kind
    if n and key in ("R1", "R2"):
        kw["n"] = n
    if key == "R7":
        kw["linked"] = linked
    try:
        r = meta["fn"](df, s, **kw)
    except Exception as e:  # 계산 실패는 화면에 이유만
        return _fail(key, meta["label"], f"계산 중 오류: {e}")
    if r.ok and s.group:
        try:
            r.ids, r.group, r.item = id_map(df, s), s.group, s.item or ""
            oc = _idcol(df, ("옵션id",))
            if oc and s.item:
                r.oids = df.dropna(subset=[oc]).groupby([s.group, s.item])[oc].first().map(_idstr).to_dict()
        except Exception:  # ID는 부가 정보: 실패해도 결과는 그대로
            pass
    return r


def suggest(df: pd.DataFrame, s: Schema, linked=None) -> list[dict]:
    """규칙 기반 질문 후보 (AI가 없을 때 그대로 사용, 있을 때는 AI 후보와 비교 검증용)."""
    out = []
    if linked is not None and not linked.table.empty:
        out.append(dict(recipe="R7", kind=None, question="매출이 줄어든 상품, 광고 노출·위너·자연 검색·상세페이지 중 무엇 때문?",
                        reason="판매와 광고를 옵션 ID로 연결해 원인을 판정합니다."))
    if s.channel and (s.amount or s.quantity):
        out.append(dict(recipe="R8", kind=None, question="판매처(채널)별 매출은 어디서 얼마나 나오나?",
                        reason=f"판매처 {df[s.channel].nunique()}곳."))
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
    if s.period and df[s.period].nunique() >= 2 and s.amount and s.views and s.orders:
        out.append(dict(recipe="R5", kind=None, question="매출이 줄어든 상품은 노출 문제인가, 상세페이지 문제인가?",
                        reason="조회·전환율·주문당 결제액으로 감소 원인을 나눕니다."))
    if s.period and df[s.period].nunique() >= 2:
        out.append(dict(recipe="R4", kind="quantity" if s.quantity else "amount",
                        question="지난 기간보다 늘어난/줄어든 상품은?", reason=f"기간 {df[s.period].nunique()}개."))
    return out


KEYWORDS = [("R7", r"광고"), ("R8", r"판매처|채널|쇼핑몰|마켓|사이트|어디서"), ("R5", r"원인|이유|왜.*(줄|감소|떨어)|노출|상세|전환"), ("R4", r"늘|줄|지난|전월|비교|변화|증감|기간"), ("R6", r"순위.*(다른|차이)|왜.*순위"),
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
