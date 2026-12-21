"""주간 심층 분석 — 운영 성과 관리 '주간 분석 패키지'(양식 ops-weekly-v1) 전용.

패키지 = 시트 00_정보 ~ 07_조치. 기준 주(주차순번 0)를 전주(−1)와 이전 주 평균에 비교한다.
계산·차트·판정은 규칙으로 만들고, AI는 facts만 받아 해석한다(ai.interpret_weekly).

W1 요약 · W2 계정 손익 · W3 매출 변화 원인 · W4 상품
"""
from __future__ import annotations

import io
from dataclasses import dataclass, field

import numpy as np
import pandas as pd
import plotly.graph_objects as go

from .recipes import C_BAD, C_GOOD, C_LIGHT, C_MAIN, C_MID, C_WARN, Result, _fail, _layout, _man, extremes, rank_bars, short_names, text_pos

PACK_FORMAT = "ops-weekly-v1"
SHEETS = ["00_정보", "01_계정", "02_상품", "03_트래픽", "04_광고캠페인", "05_광고상품", "06_키워드", "07_조치"]
CATALOG = {
    "W1": "요약",
    "W2": "계정 손익",
    "W3": "매출 변화 원인",
    "W4": "상품",
}
QUESTIONS = {
    "W1": "지난주는 전주·평균보다 좋았나, 나빴나?",
    "W2": "어느 비용이 이익을 깎았나?",
    "W3": "매출 변화는 유입·전환·주문당 결제액 중 어디서 왔고, 어느 상품이 만들었나?",
    "W4": "어느 상품에 집중하고, 어느 상품을 손봐야 하나?",
}
ID_COLS = ["등록상품ID", "옵션ID", "SKU ID", "이카운트 코드", "품목ID"]
# 원가마스터 '관리 제외 옵션' 시트에 넣은 옵션은 운영 성과 관리가 이 품목ID 하나로 묶어 보냄(원가 없음).
# 계정 합계(01_계정)에는 그대로 들어가지만, 상품 단위 분석에서는 빼서 '원가 미연결'·적자 경보가 뜨지 않게 함.
EXCLUDED_ITEM = "m:__ex"


def is_excluded(key: pd.Series) -> pd.Series:
    return key.astype(str).str.endswith("|" + EXCLUDED_ITEM)


@dataclass
class Pack:
    info: dict
    sheets: dict[str, pd.DataFrame]
    weeks: list[str]                     # 주차 이름, 오래된 순
    base: str                            # 기준 주 이름
    prev: str | None                     # 전주 이름
    account: str = ""
    notes: list[str] = field(default_factory=list)

    @property
    def n(self) -> int:
        return len(self.weeks)


# ---------- 읽기 ----------
def is_pack(data: bytes) -> bool:
    try:
        info = pd.read_excel(io.BytesIO(data), sheet_name="00_정보")
    except Exception:
        return False
    return _info_dict(info).get("양식") == PACK_FORMAT


def _info_dict(df: pd.DataFrame) -> dict:
    if df.shape[1] < 2:
        return {}
    return {str(k): ("" if pd.isna(v) else str(v)) for k, v in zip(df.iloc[:, 0], df.iloc[:, 1])}


def load_pack(data: bytes) -> Pack:
    raw = pd.read_excel(io.BytesIO(data), sheet_name=None, dtype={c: str for c in ID_COLS})
    miss = [s for s in SHEETS if s not in raw]
    if miss:
        raise ValueError("주간 분석 패키지 시트가 없습니다: " + ", ".join(miss))
    info = _info_dict(raw["00_정보"])
    if info.get("양식") != PACK_FORMAT:
        raise ValueError(f"양식이 '{PACK_FORMAT}'가 아닙니다 (지금: {info.get('양식') or '없음'}).")
    sh = {k: v for k, v in raw.items() if k != "00_정보"}
    for k, df in sh.items():
        for c in ID_COLS:
            if c in df:
                df[c] = df[c].fillna("").astype(str).str.replace(r"\.0$", "", regex=True)
    acc = sh["01_계정"]
    wk = (acc[["주차시작", "주차", "주차순번"]].drop_duplicates().sort_values("주차순번")
          if len(acc) else pd.DataFrame(columns=["주차", "주차순번"]))
    weeks = list(wk["주차"])
    if not weeks:
        raise ValueError("01_계정 시트에 주차 자료가 없습니다.")
    base = wk.loc[wk["주차순번"] == 0, "주차"]
    base = base.iloc[0] if len(base) else weeks[-1]
    prev = wk.loc[wk["주차순번"] == -1, "주차"]
    notes = []
    if any(acc.get("유입추정", pd.Series(dtype=str)).astype(str).eq("Y")):
        notes.append("유입·전환 지표 일부는 인사이트 파일을 일별로 나눈 추정값입니다.")
    why = acc.get("영업이익 빈 이유")
    if why is not None and why.notna().any():
        notes.append("영업이익이 빈 주: " + " / ".join(sorted(set(why.dropna().astype(str)))))
    return Pack(info, sh, weeks, base, prev.iloc[0] if len(prev) else None, info.get("계정", ""), notes)


# ---------- 공통 ----------
KPI = [  # (이름, 열, 종류) 종류: won | cnt | pct(비율 열, %) | ratio(계산 비율)
    ("판매가 매출", "판매가매출", "won"),
    ("순매출", "순매출", "won"),
    ("공헌이익", "공헌이익", "won"),
    ("광고비", "광고비", "won"),
    ("광고 후 이익", "광고후이익", "won"),
    ("영업이익", "영업이익", "won"),
    ("판매량", "판매량", "cnt"),
    ("방문자", "방문자", "cnt"),
    ("조회", "조회", "cnt"),
]


def _num(df: pd.DataFrame, cols) -> pd.DataFrame:
    for c in cols:
        if c in df:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


def acct_total(p: Pack) -> pd.DataFrame:
    """주차별 전체(계정 합) 지표. 계정 행은 채널='전체'만 쓴다."""
    a = p.sheets["01_계정"]
    a = a[a["채널"] == "전체"].copy()
    cols = ["판매가매출", "순매출", "원가", "판매수수료", "물류비", "기타비용", "공헌이익", "광고비", "광고후이익",
            "디스플레이·기타", "영업이익", "판매량", "주문수", "방문자", "조회", "장바구니", "인사이트주문"]
    _num(a, cols)
    g = a.groupby(["주차순번", "주차"], as_index=False)[cols].sum(min_count=1)
    # 영업이익은 모든 계정이 채워졌을 때만 합계
    full = a.groupby("주차순번")["영업이익"].apply(lambda s: s.notna().all())
    g.loc[~g["주차순번"].map(full).fillna(False), ["영업이익", "디스플레이·기타"]] = np.nan
    g["구매전환율"] = g["인사이트주문"] / g["조회"].replace(0, np.nan)
    g["주문당 결제액"] = g["판매가매출"] / g["인사이트주문"].replace(0, np.nan)
    g["광고비율"] = g["광고비"] / g["판매가매출"].replace(0, np.nan)
    g["공헌이익률"] = g["공헌이익"] / g["순매출"].replace(0, np.nan)
    g["광고후이익률"] = g["광고후이익"] / g["순매출"].replace(0, np.nan)
    g["영업이익률"] = g["영업이익"] / g["순매출"].replace(0, np.nan)
    return g.sort_values("주차순번").reset_index(drop=True)


def _chg(a, b) -> float:
    return (a - b) / abs(b) if pd.notna(a) and pd.notna(b) and b != 0 else np.nan


def _pct(x, d=1) -> str:
    return "-" if pd.isna(x) else f"{x * 100:.{d}f}%"


def _sgn(x, d=0) -> str:
    if pd.isna(x):
        return "-"
    return f"{'+' if x >= 0 else '−'}{abs(x) * 100:.{d}f}%"


def _pp(a, b) -> str:
    if pd.isna(a) or pd.isna(b):
        return "-"
    d = (a - b) * 100
    return f"{'+' if d >= 0 else '−'}{abs(d):.1f}%p"


def item_key(df: pd.DataFrame) -> pd.Series:
    pid = df.get("품목ID", pd.Series("", index=df.index)).fillna("")
    sku = df.get("SKU ID", pd.Series("", index=df.index)).fillna("")
    k = pid.where(pid != "", "sku:" + sku)
    k = k.where(k != "sku:", "nm:" + df["상품명"].astype(str))
    return df["계정"].astype(str) + "|" + k


def items(p: Pack) -> pd.DataFrame:
    """02_상품 + 03_트래픽을 계정·상품·주차로 합침."""
    s = p.sheets["02_상품"].copy()
    t = p.sheets["03_트래픽"].copy()
    s["key"], t["key"] = item_key(s), item_key(t)
    s, t = s[~is_excluded(s["key"])], t[~is_excluded(t["key"])]
    sc = ["판매가매출", "순매출", "판매량", "주문수", "원가", "판매수수료", "물류비", "공헌이익", "광고비", "광고전환매출", "광고후이익", "마케팅비"]
    tc = ["방문자", "조회", "장바구니", "주문"]
    if "마케팅비" not in s:  # 예전 패키지 (외부 마케팅비 열 없음)
        s["마케팅비"] = 0.0
    _num(s, sc), _num(t, tc)
    keep = ["key", "계정", "상품명"] + [c for c in ID_COLS if c in s]
    S = s.groupby(["key", "주차순번", "주차"], as_index=False)[sc].sum(min_count=1)
    T = t.groupby(["key", "주차순번"], as_index=False)[tc].sum(min_count=1).rename(columns={"주문": "인사이트주문"})
    out = S.merge(T, on=["key", "주차순번"], how="outer")
    meta = pd.concat([s[keep], t[[c for c in keep if c in t]]]).drop_duplicates("key")
    out = out.merge(meta, on="key", how="left")
    wk = dict(zip(p.sheets["01_계정"]["주차순번"], p.sheets["01_계정"]["주차"]))
    out["주차"] = out["주차순번"].map(wk)
    return out.fillna({c: 0 for c in sc + ["방문자", "조회", "장바구니", "인사이트주문"]})


def _short(name: str, n: int = 14) -> str:
    """'브랜드 시리즈_옵션' → 옵션 부분만, 길면 자름 (차트 라벨용)."""
    s = str(name)
    if "_" in s:
        s = s.split("_")[-1]
    else:
        parts = s.split()
        s = " ".join(parts[1:]) if len(parts) > 2 else s
    return s if len(s) <= n else s[: n - 1] + "…"


def _ids(r) -> str:
    parts = [f"{c} {r[c]}" for c in ("등록상품ID", "SKU ID", "이카운트 코드") if c in r and str(r.get(c, "")) not in ("", "nan")]
    return " · ".join(parts)


def shapley3(v0, c0, a0, v1, c1, a1) -> tuple[float, float, float]:
    """매출 = v × c × a 의 변화를 세 요인에 공평하게 나눔(합 = 매출 변화)."""
    dv, dc, da = v1 - v0, c1 - c0, a1 - a0
    ev = dv * ((c0 * a0 + c1 * a1) / 3 + (c0 * a1 + c1 * a0) / 6)
    ec = dc * ((v0 * a0 + v1 * a1) / 3 + (v0 * a1 + v1 * a0) / 6)
    ea = da * ((v0 * c0 + v1 * c1) / 3 + (v0 * c1 + v1 * c0) / 6)
    return ev, ec, ea


# ---------- W1 요약 ----------
def w1_summary(p: Pack) -> Result:
    g = acct_total(p)
    if g.empty or 0 not in set(g["주차순번"]):
        return _fail("W1", QUESTIONS["W1"], "기준 주 자료가 없습니다.")
    b = g[g["주차순번"] == 0].iloc[0]
    pv = g[g["주차순번"] == -1]
    pv = pv.iloc[0] if len(pv) else None
    past = g[g["주차순번"] < 0]
    avg = past.mean(numeric_only=True) if len(past) else None
    navg = len(past)
    rows, facts = [], {"기준주": p.base, "비교주수": navg}
    spec = KPI + [("구매전환율", "구매전환율", "ratio"), ("주문당 결제액", "주문당 결제액", "won"), ("광고비율", "광고비율", "ratio"),
                  ("광고 후 이익률", "광고후이익률", "ratio")]
    for name, col, kind in spec:
        cur = b.get(col, np.nan)
        pvv = pv.get(col, np.nan) if pv is not None else np.nan
        av = avg.get(col, np.nan) if avg is not None else np.nan
        if kind == "ratio":
            row = [name, _pct(cur, 2 if col == "구매전환율" else 1), _pp(cur, pvv), _pp(cur, av)]
            facts[name] = {"기준주": round(cur * 100, 2) if pd.notna(cur) else None, "전주대비_pp": None if pd.isna(pvv) or pd.isna(cur) else round((cur - pvv) * 100, 2),
                           "평균대비_pp": None if pd.isna(av) or pd.isna(cur) else round((cur - av) * 100, 2)}
        else:
            show = (f"{cur:,.0f}원" if col == "주문당 결제액" and pd.notna(cur) else _man(cur)) if kind == "won" else ("-" if pd.isna(cur) else f"{cur:,.0f}")
            row = [name, show, _sgn(_chg(cur, pvv)), _sgn(_chg(cur, av))]
            facts[name] = {"기준주": None if pd.isna(cur) else round(float(cur)), "전주대비": None if pd.isna(_chg(cur, pvv)) else round(_chg(cur, pvv) * 100, 1),
                           "평균대비": None if pd.isna(_chg(cur, av)) else round(_chg(cur, av) * 100, 1)}
        rows.append(row)
    tbl = pd.DataFrame(rows, columns=["지표", p.base, "전주 대비", f"이전 {navg}주 평균 대비"])

    fig = go.Figure()
    fig.add_bar(x=g["주차"], y=g["판매가매출"], name="판매가 매출", marker_color=[C_MAIN if s == 0 else C_LIGHT for s in g["주차순번"]],
                hovertemplate="%{x}<br>판매가 매출 %{y:,.0f}원<extra></extra>")
    fig.add_scatter(x=g["주차"], y=g["광고후이익"], name="광고 후 이익", mode="lines+markers", line=dict(color=C_GOOD, width=3), yaxis="y2",
                    hovertemplate="%{x}<br>광고 후 이익 %{y:,.0f}원<extra></extra>")
    if g["영업이익"].notna().any():
        fig.add_scatter(x=g["주차"], y=g["영업이익"], name="영업이익", mode="lines+markers", line=dict(color=C_WARN, width=2, dash="dot"), yaxis="y2",
                        hovertemplate="%{x}<br>영업이익 %{y:,.0f}원<extra></extra>")
    _layout(fig, 380, showlegend=True, legend=dict(orientation="h", y=-0.12, yanchor="top", x=0),
            xaxis=dict(tickangle=0),
            yaxis=dict(title="매출", tickformat=",.0f"), yaxis2=dict(title="이익", overlaying="y", side="right", tickformat=",.0f", showgrid=False))
    fig.update_layout(margin=dict(l=10, r=20, t=20, b=70))
    fig.update_xaxes(ticktext=[w.replace("주차", "주") for w in g["주차"]], tickvals=list(g["주차"]))

    # 규칙 기반 이슈 (돈이 큰 순)
    iss = []
    if pv is not None:
        d = b["판매가매출"] - pv["판매가매출"]
        iss.append((abs(d), f"판매가 매출 {_man(b['판매가매출'])}, 전주보다 {_sgn(_chg(b['판매가매출'], pv['판매가매출']))} ({'+' if d >= 0 else '−'}{_man(abs(d))})"))
        d2 = b["광고후이익"] - pv["광고후이익"]
        iss.append((abs(d2), f"광고 후 이익 {_man(b['광고후이익'])}, 전주보다 {'+' if d2 >= 0 else '−'}{_man(abs(d2))}"))
        if pd.notna(b["광고비율"]) and pd.notna(pv["광고비율"]) and abs(b["광고비율"] - pv["광고비율"]) >= 0.01:
            iss.append((abs(b["광고비"] - pv["광고비"]), f"광고비율 {_pct(pv['광고비율'])} → {_pct(b['광고비율'])} (광고비 {_man(b['광고비'])})"))
        if pd.notna(b["구매전환율"]) and pd.notna(pv["구매전환율"]) and abs(b["구매전환율"] - pv["구매전환율"]) >= 0.003:
            iss.append((abs(b["판매가매출"]) * abs(b["구매전환율"] - pv["구매전환율"]) / max(pv["구매전환율"], 1e-9),
                        f"구매전환율 {_pct(pv['구매전환율'], 2)} → {_pct(b['구매전환율'], 2)}"))
    summary = [t for _, t in sorted(iss, key=lambda x: -x[0])[:3]]
    actions = []
    if pv is not None and b["광고후이익"] < pv["광고후이익"] and b["판매가매출"] >= pv["판매가매출"]:
        actions.append("매출은 늘었는데 광고 후 이익이 줄었습니다. W2에서 늘어난 비용 항목을 먼저 보세요.")
    if pv is not None and b["판매가매출"] < pv["판매가매출"]:
        actions.append("매출 감소 원인은 W3(유입·전환·주문당 결제액)에서 상품 단위로 확인하세요.")
    caution = " ".join(p.notes)
    if pv is not None and pd.notna(b["디스플레이·기타"]) and pd.notna(pv["디스플레이·기타"]) and pv["디스플레이·기타"] > 0 \
            and b["디스플레이·기타"] < pv["디스플레이·기타"] * 0.5:
        caution += (f" 디스플레이·기타 비용이 {_man(pv['디스플레이·기타'])} → {_man(b['디스플레이·기타'])}로 크게 줄었습니다."
                    " 이번 달 월 비용이 운영 성과 관리에 다 입력됐는지 확인하세요(영업이익이 부풀려졌을 수 있음).")
    return Result("W1", QUESTIONS["W1"], f"{p.base} 요약", fig, tbl, facts, summary, actions, caution,
                  sheets={"W1_주차추이": g})


# ---------- W2 계정 손익 ----------
def w2_pnl(p: Pack) -> Result:
    g = acct_total(p)
    b = g[g["주차순번"] == 0]
    if b.empty:
        return _fail("W2", QUESTIONS["W2"], "기준 주 자료가 없습니다.")
    b = b.iloc[0]
    has_op = pd.notna(b["영업이익"])
    it = items(p)
    mk = float(it.loc[it["주차순번"] == 0, "마케팅비"].sum())
    steps = [("순매출", b["순매출"], "absolute"), ("원가", -b["원가"], "relative"), ("판매수수료", -b["판매수수료"], "relative"),
             ("물류비", -b["물류비"], "relative"), ("기타비용", -b["기타비용"], "relative"), ("공헌이익", b["공헌이익"], "total"),
             ("광고비", -b["광고비"], "relative"), ("광고 후 이익", b["광고후이익"], "total")]
    if has_op:
        steps += [("외부 마케팅비", -mk, "relative"), ("디스플레이·기타", -(b["광고후이익"] - mk - b["영업이익"]), "relative"),
                  ("영업이익", b["영업이익"], "total")]
    elif mk > 0:
        steps += [("외부 마케팅비", -mk, "relative"), ("마케팅 후 이익", b["광고후이익"] - mk, "total")]
    steps = [s for s in steps if not (s[2] == "relative" and (pd.isna(s[1]) or s[1] == 0))]
    fig = go.Figure(go.Waterfall(x=[s[0] for s in steps], y=[0 if pd.isna(s[1]) else s[1] for s in steps], measure=[s[2] for s in steps],
                                 text=[_man(s[1]) for s in steps], textposition="outside",
                                 increasing=dict(marker=dict(color=C_GOOD)), decreasing=dict(marker=dict(color=C_BAD)),
                                 totals=dict(marker=dict(color=C_MAIN)), connector=dict(line=dict(color=C_MID, width=1))))
    _layout(fig, 380, yaxis=dict(tickformat=",.0f"))

    # 비용률 추이: 순매출 대비
    cost = ["원가", "판매수수료", "물류비", "기타비용", "광고비"]
    r = g[["주차순번", "주차", "순매출"] + cost + ["공헌이익률", "광고후이익률", "영업이익률"]].copy()
    for c in cost:
        r[c + "율"] = r[c] / r["순매출"].replace(0, np.nan)
    pv = r[r["주차순번"] == -1]
    rows, facts, hits = [], {"기준주": p.base}, []
    for c in cost:
        if not (r[c].fillna(0) != 0).any():
            continue
        cur = r.loc[r["주차순번"] == 0, c + "율"].iloc[0]
        prv = pv[c + "율"].iloc[0] if len(pv) else np.nan
        av = r.loc[r["주차순번"] < 0, c + "율"].mean()
        rows.append([c, _man(b[c]), _pct(cur), _pp(cur, prv), _pp(cur, av)])
        facts[c] = {"금액": round(float(b[c])) if pd.notna(b[c]) else None, "순매출대비": round(cur * 100, 2) if pd.notna(cur) else None,
                    "전주대비_pp": None if pd.isna(prv) else round((cur - prv) * 100, 2)}
        if pd.notna(cur) and pd.notna(prv):
            hits.append((cur - prv, c, cur, prv))
    for nm, col in (("공헌이익", "공헌이익률"), ("광고 후 이익", "광고후이익률"), ("영업이익", "영업이익률")):
        cur = b[col]
        prv = pv[col].iloc[0] if len(pv) else np.nan
        av = r.loc[r["주차순번"] < 0, col].mean()
        rows.append([nm + "률", _man(b[col.replace("률", "")]) if col != "영업이익률" or has_op else "-", _pct(cur), _pp(cur, prv), _pp(cur, av)])
        facts[nm + "률"] = None if pd.isna(cur) else round(cur * 100, 2)
    tbl = pd.DataFrame(rows, columns=["항목", "금액", "순매출 대비", "전주 대비", "이전 평균 대비"])
    hits.sort(key=lambda x: -x[0])
    summary = [f"공헌이익률 {_pct(b['공헌이익률'])} · 광고 후 이익률 {_pct(b['광고후이익률'])}" + (f" · 영업이익률 {_pct(b['영업이익률'])}" if has_op else "")]
    actions = []
    for d, c, cur, prv in hits[:2]:
        if d >= 0.005:
            summary.append(f"{c}율이 {_pct(prv)} → {_pct(cur)}로 가장 많이 올라 이익을 깎았습니다.")
            if c == "광고비":
                actions.append("광고비율 상승: 광고 점검에서 손해 캠페인·키워드부터 줄이세요.")
            elif c == "원가":
                actions.append("원가율 상승: 할인·쿠폰으로 판매가가 내려갔는지, 원가가 바뀌었는지 확인하세요.")
            elif c == "물류비":
                actions.append("물류비율 상승: 대형·합포장 주문이 늘었는지 확인하세요.")
    if not actions and hits and hits[-1][0] <= -0.005:
        d, c, cur, prv = hits[-1]
        summary.append(f"{c}율이 {_pct(prv)} → {_pct(cur)}로 내려 이익률이 좋아졌습니다.")
    caution = "" if has_op else "영업이익은 필요한 비용 자료(디스플레이 광고비 등)가 비어 계산하지 않았습니다."
    return Result("W2", QUESTIONS["W2"], f"{p.base} 손익 계단", fig, tbl, facts, summary, actions, caution,
                  sheets={"W2_비용률추이": r})


def _main_cause(e, delta) -> str:
    names = ["유입", "전환", "주문당 결제액"]
    return names[int(np.argmin(e))] if delta < 0 else names[int(np.argmax(e))]


def _won(x) -> str:
    if pd.isna(x):
        return "-"
    return ("+" if x > 0 else "−" if x < 0 else "") + _man(abs(x))


# ---------- W3 매출 변화 원인 ----------
def w3_cause(p: Pack, n: int = 8) -> Result:
    if p.prev is None:
        return _fail("W3", QUESTIONS["W3"], "전주 자료가 없어 비교할 수 없습니다 (2주 이상 패키지가 필요).")
    g = acct_total(p)
    b, pv = g[g["주차순번"] == 0].iloc[0], g[g["주차순번"] == -1].iloc[0]

    def vca(x):
        v, o, s = x["조회"], x["인사이트주문"], x["판매가매출"]
        return (v, o / v if v else 0.0, s / o if o else 0.0)

    if not (b["조회"] and pv["조회"] and b["인사이트주문"] and pv["인사이트주문"]):
        return _fail("W3", QUESTIONS["W3"], "조회·주문(인사이트) 자료가 없어 매출을 나눌 수 없습니다.")
    (v0, c0, a0), (v1, c1, a1) = vca(pv), vca(b)
    ev, ec, ea = shapley3(v0, c0, a0, v1, c1, a1)
    model0, model1 = v0 * c0 * a0, v1 * c1 * a1
    fig = go.Figure(go.Waterfall(x=[f"{p.prev} 매출", "유입(조회)", "전환율", "주문당 결제액", f"{p.base} 매출"], measure=["absolute", "relative", "relative", "relative", "total"],
                                 y=[model0, ev, ec, ea, model1], text=[_man(model0), _won(ev), _won(ec), _won(ea), _man(model1)], textposition="outside",
                                 increasing=dict(marker=dict(color=C_GOOD)), decreasing=dict(marker=dict(color=C_BAD)),
                                 totals=dict(marker=dict(color=C_MAIN)), connector=dict(line=dict(color=C_MID, width=1))))
    lo = min(model0, model1, model0 + ev, model0 + ev + ec)
    hi = max(model0, model1, model0 + ev, model0 + ev + ec)
    _layout(fig, 340, yaxis=dict(tickformat=",.0f", range=[max(0, lo - (hi - lo) * 0.8), hi + (hi - lo) * 0.35]))

    it = items(p)
    cur, prv = it[it["주차순번"] == 0].set_index("key"), it[it["주차순번"] == -1].set_index("key")
    keys = cur.index.union(prv.index)
    rows = []
    for k in keys:
        x1 = cur.loc[k] if k in cur.index else None
        x0 = prv.loc[k] if k in prv.index else None
        s1 = float(x1["판매가매출"]) if x1 is not None else 0.0
        s0 = float(x0["판매가매출"]) if x0 is not None else 0.0
        if s1 == s0:
            continue
        m = x1 if x1 is not None else x0
        q = {}
        for tag, x in (("0", x0), ("1", x1)):
            v = float(x["조회"]) if x is not None else 0.0
            o = float(x["인사이트주문"]) if x is not None else 0.0
            s = float(x["판매가매출"]) if x is not None else 0.0
            q[tag] = (v, o / v if v else 0.0, s / o if o else 0.0)
        e = shapley3(*q["0"], *q["1"]) if all(q[t][0] and q[t][1] for t in ("0", "1")) else (np.nan, np.nan, np.nan)
        main = "-"
        if pd.notna(e[0]):
            main = _main_cause(e, s1 - s0)
        elif s0 == 0:
            main = "신규 판매"
        elif s1 == 0:
            main = "판매 없음"
        rows.append({"key": k, "계정": m["계정"], "상품명": m["상품명"], "ID": _ids(m), "전주 매출": s0, "기준 주 매출": s1, "변화": s1 - s0,
                     "유입 효과": e[0], "전환 효과": e[1], "주문당 결제액 효과": e[2], "주원인": main,
                     "조회 전→후": f"{q['0'][0]:,.0f} → {q['1'][0]:,.0f}", "전환율 전→후": f"{_pct(q['0'][1], 1)} → {_pct(q['1'][1], 1)}"})
    d = pd.DataFrame(rows)
    if d.empty:
        return _fail("W3", QUESTIONS["W3"], "상품별 매출 변화가 없습니다.")
    down = d.sort_values("변화").head(n)
    up = d.sort_values("변화", ascending=False).head(n)
    tot = b["판매가매출"] - pv["판매가매출"]
    eff = {"유입": ev, "전환": ec, "주문당 결제액": ea}
    top = _main_cause((ev, ec, ea), tot)
    other = [k for k in eff if k != top and (eff[k] > 0) != (tot > 0) and abs(eff[k]) > abs(tot) * 0.2]
    summary = [f"매출 {_won(tot)} = 유입 {_won(ev)} · 전환 {_won(ec)} · 주문당 결제액 {_won(ea)}",
               f"가장 크게 {'깎은' if tot < 0 else '올린'} 요인은 {top}({_won(eff[top])})"
               + (f", 반대로 {'·'.join(other)} 효과 {_won(sum(eff[k] for k in other))}이 일부를 메웠습니다." if other else "입니다.")]
    if len(down) and down["변화"].iloc[0] < 0:
        x = down.iloc[0]
        summary.append(f"가장 많이 줄어든 상품: {x['상품명'][:30]} {_won(x['변화'])} (주원인 {x['주원인']})")
    if len(up) and up["변화"].iloc[0] > 0:
        x = up.iloc[0]
        summary.append(f"가장 많이 늘어난 상품: {x['상품명'][:30]} {_won(x['변화'])} (주원인 {x['주원인']})")
    hint = {"유입": "광고 노출·검색 순위·품절 여부", "전환": "가격 경쟁·리뷰·쿠폰 종료·아이템위너", "주문당 결제액": "묶음 옵션 비중·할인"}
    actions = [f"{r['상품명'][:32]}: {r['주원인']} 감소 → {hint.get(r['주원인'], '판매 상태 확인')}"
               for _, r in down.iterrows() if r["변화"] < 0][:3]
    facts = {"매출변화": round(tot), "유입효과": round(ev), "전환효과": round(ec), "주문당 결제액효과": round(ea),
             "조회": [round(v0), round(v1)], "전환율": [round(c0 * 100, 2), round(c1 * 100, 2)], "주문당 결제액": [round(a0), round(a1)],
             "감소상위": down[["상품명", "변화", "주원인"]].round(0).to_dict("records"),
             "증가상위": up[["상품명", "변화", "주원인"]].round(0).to_dict("records")}
    show = pd.concat([down.assign(구분="감소"), up.assign(구분="증가")]).drop_duplicates("key")
    show = show[["구분", "계정", "상품명", "ID", "전주 매출", "기준 주 매출", "변화", "유입 효과", "전환 효과", "주문당 결제액 효과", "주원인", "조회 전→후", "전환율 전→후"]]
    caution = "매출 = 조회 × 전환율(주문÷조회) × 주문당 결제액(매출÷주문)로 나눈 값입니다. 유입 추정 주가 있으면 상품 단위 효과는 참고용입니다." if p.notes else \
        "매출 = 조회 × 전환율(주문÷조회) × 주문당 결제액(매출÷주문)로 나눈 값입니다."
    return Result("W3", QUESTIONS["W3"], f"{p.prev} → {p.base} 매출 변화", fig, show.reset_index(drop=True), facts, summary, actions, caution,
                  sheets={"W3_상품별변화": d.sort_values("변화")})


# ---------- 급상승 상품 (판매량 기준, 작은 상품 포함) ----------
RISE_MIN_UNITS = 5      # 기준 주 판매량 최소
RISE_MIN_ADD = 3        # 이전 평균 대비 최소 증가 개수
RISE_MIN_RATIO = 1.5    # 이전 평균 대비 최소 배수


def rising(p: Pack, it: pd.DataFrame | None = None) -> pd.DataFrame:
    """기준 주 판매량이 이전 주 평균보다 크게 늘어난 상품. 성장 성격(유입·전환·광고)과 이익으로 잠재력을 판정."""
    it = items(p) if it is None else it
    cur = it[it["주차순번"] == 0].set_index("key")
    pastw = it[it["주차순번"] < 0]
    nprev = max(pastw["주차순번"].nunique(), 1)
    cols = ["판매량", "조회", "인사이트주문", "광고비", "판매가매출"]
    past = pastw.groupby("key")[cols].sum() / nprev       # 판매가 없던 주는 0으로 보고 평균
    seq = it.pivot_table(index="key", columns="주차순번", values="판매량", aggfunc="sum").fillna(0)
    wk = sorted(seq.columns)
    rows = []
    for k, x in cur.iterrows():
        u1 = float(x["판매량"])
        u0 = float(past.loc[k, "판매량"]) if k in past.index else 0.0
        if u1 < RISE_MIN_UNITS or u1 - u0 < RISE_MIN_ADD or (u0 > 0 and u1 < u0 * RISE_MIN_RATIO):
            continue
        v1, v0 = float(x["조회"]), float(past.loc[k, "조회"]) if k in past.index else 0.0
        o1, o0 = float(x["인사이트주문"]), float(past.loc[k, "인사이트주문"]) if k in past.index else 0.0
        c1 = o1 / v1 if v1 else np.nan
        c0 = o0 / v0 if v0 else np.nan
        a1, a0 = float(x["광고비"]), float(past.loc[k, "광고비"]) if k in past.index else 0.0
        adr = a1 / x["판매가매출"] if x["판매가매출"] else np.nan
        margin = x["광고후이익"] / x["순매출"] if x["순매출"] else np.nan
        # 연속 증가 주 수 (기준 주부터 거꾸로)
        streak, s_ = 0, seq.loc[k] if k in seq.index else None
        if s_ is not None:
            for i in range(len(wk) - 1, 0, -1):
                if s_[wk[i]] > s_[wk[i - 1]]:
                    streak += 1
                else:
                    break
        # 성장 성격
        if u0 == 0:
            kind = "신규 판매"
        elif a0 > 0 and a1 >= a0 * 1.5 and (pd.isna(adr) or adr >= 0.15):
            kind = "광고로 성장"
        elif v0 and v1 >= v0 * 1.3:
            kind = "유입 증가"
        elif pd.notna(c1) and pd.notna(c0) and c1 >= c0 * 1.2:
            kind = "전환 개선"
        else:
            kind = "복합"
        # 잠재력 판정
        if pd.notna(margin) and margin < 0.03:
            pot = "이익 얇음 · 가격 확인"
        elif kind == "광고로 성장" and (pd.isna(margin) or margin < 0.05):
            pot = "광고 의존 · 지켜보기"
        elif streak >= 2 and pd.notna(margin) and margin >= 0.05:
            pot = "키울 후보"
        else:
            pot = "초기 신호 · 1주 더 보기"
        rows.append({"잠재력": pot, "성장 성격": kind, "계정": x["계정"], "상품명": x["상품명"], "ID": _ids(x),
                     "판매량 전→후": f"{u0:,.1f} → {u1:,.0f}", "판매량 증가": u1 - u0,
                     "배수": (u1 / u0) if u0 else np.nan, "연속 증가 주": streak,
                     "조회 전→후": f"{v0:,.0f} → {v1:,.0f}", "전환율 전→후": f"{_pct(c0)} → {_pct(c1)}",
                     "광고비 전→후": f"{_man(a0)} → {_man(a1)}", "광고비율": adr, "광고 후 이익률": margin,
                     "판매가매출": float(x["판매가매출"])})
    d = pd.DataFrame(rows)
    if d.empty:
        return d
    order = {"키울 후보": 0, "초기 신호 · 1주 더 보기": 1, "광고 의존 · 지켜보기": 2, "이익 얇음 · 가격 확인": 3}
    d["_o"] = d["잠재력"].map(order)
    return d.sort_values(["_o", "판매량 증가"], ascending=[True, False]).drop(columns="_o").reset_index(drop=True)


# ---------- W4 상품 ----------
def w4_items(p: Pack, n: int = 10) -> Result:
    it = items(p)
    cur = it[it["주차순번"] == 0].copy()
    mk_on = cur["마케팅비"].sum() > 0
    if mk_on:  # 외부 마케팅비가 있으면 상품 이익은 그 비용까지 뺀 값으로 판정
        cur["광고후이익"] = cur["광고후이익"] - cur["마케팅비"]
    if cur.empty or cur["판매가매출"].sum() <= 0:
        return _fail("W4", QUESTIONS["W4"], "기준 주 상품 매출이 없습니다.")
    cur = cur.sort_values("판매가매출", ascending=False).reset_index(drop=True)
    tot = cur["판매가매출"].sum()
    cur["누적비중"] = cur["판매가매출"].cumsum() / tot
    n80 = int((cur["누적비중"] < 0.8).sum()) + 1
    past = it[it["주차순번"] < 0].groupby("key")["판매가매출"].mean()
    cur["이전평균"] = cur["key"].map(past)
    cur["성장률"] = [(_chg(a, b)) for a, b in zip(cur["판매가매출"], cur["이전평균"])]
    cur["광고후이익률"] = cur["광고후이익"] / cur["순매출"].replace(0, np.nan)
    cur["광고비율"] = cur["광고비"] / cur["판매가매출"].replace(0, np.nan)

    # 연속 하락: 최근 3주 연속 매출 감소 (패키지 3주 이상)
    seq = it.pivot_table(index="key", columns="주차순번", values="판매가매출", aggfunc="sum").fillna(0)
    falling = []
    if seq.shape[1] >= 3:
        cols = sorted(seq.columns)[-3:]
        f = seq[(seq[cols[2]] < seq[cols[1]]) & (seq[cols[1]] < seq[cols[0]]) & (seq[cols[0]] > 0)]
        falling = list(f.index)
    cur["연속하락"] = cur["key"].isin(falling)

    def grade(r):
        if r["광고후이익"] < 0 and r["판매가매출"] >= tot * 0.01:
            return "적자 주력"
        if pd.notna(r["성장률"]) and r["성장률"] <= -0.2 and r.name < n80:
            return "주력 하락"
        if pd.notna(r["성장률"]) and r["성장률"] >= 0.3 and pd.notna(r["광고후이익률"]) and r["광고후이익률"] >= 0.05 \
                and r["판매가매출"] >= tot * 0.005:
            return "성장 · 흑자"
        if r["연속하락"]:
            return "연속 하락"
        return ""
    cur["판정"] = cur.apply(grade, axis=1)

    def bubble(big: pd.DataFrame, label_all: bool) -> go.Figure:
        color = [C_BAD if g in ("적자 주력", "주력 하락") else C_WARN if g == "연속 하락" else C_GOOD if g == "성장 · 흑자" else C_MID
                 for g in big["판정"]]
        sz = np.sqrt(big["판매가매출"].clip(lower=0) / max(big["판매가매출"].max(), 1)) * 42 + 9
        gx = big["성장률"].clip(-1, 2).fillna(0) * 100
        if label_all:
            text = [_short(x) for x in big["상품명"]]
            pos = text_pos(gx)
        else:
            nm = short_names(list(big["상품명"]), 18)
            text = [nm.get(x, x) if (i < 5 or g in ("적자 주력", "주력 하락")) else "" for i, (x, g) in enumerate(zip(big["상품명"], big["판정"]))]
            pos = "top center"
        f = go.Figure(go.Scatter(x=gx, y=(big["광고후이익률"] * 100).clip(-80, 80), mode="markers+text",
                                 text=text, textposition=pos, textfont=dict(size=11 if label_all else 10),
                                 marker=dict(size=sz, color=color, opacity=.8, line=dict(color="#fff", width=1)),
                                 customdata=np.stack([big["상품명"], big["판매가매출"], big["판정"]], axis=-1),
                                 hovertemplate="%{customdata[0]}<br>매출 %{customdata[1]:,.0f}원<br>성장 %{x:.0f}% · 광고 후 이익률 %{y:.1f}%<br>%{customdata[2]}<extra></extra>"))
        f.add_hline(y=0, line=dict(color=C_MID, dash="dot"))
        f.add_vline(x=0, line=dict(color=C_MID, dash="dot"))
        _layout(f, 460, xaxis=dict(title="이전 평균 대비 매출 성장률(%)"), yaxis=dict(title="광고 후 이익률(%)"))
        return f

    focus, cut = extremes(cur, "광고후이익률", eligible=cur["판매가매출"] >= tot * 0.005)
    fig_all = None
    if cut:
        f = focus[focus["광고후이익률"].notna()]
        gcol = {"적자 주력": C_BAD, "주력 하락": C_BAD, "연속 하락": C_WARN, "성장 · 흑자": C_GOOD}
        fig = rank_bars([_short(x, 18) for x in f["상품명"]], f["광고후이익률"] * 100,
                        [gcol.get(g) or (C_MAIN if e == "상위" else (C_BAD if m < 0 else C_WARN))
                         for g, e, m in zip(f["판정"], f["_end"], f["광고후이익률"])],
                        [f"{m*100:.1f}% · {_man(sv)}" for m, sv in zip(f["광고후이익률"], f["판매가매출"])],
                        [f"{n}<br>성장 {_sgn(gr)} · 광고비율 {_pct(ar)}" + (f"<br>{g}" if g else "")
                         for n, gr, ar, g in zip(f["상품명"], f["성장률"], f["광고비율"], f["판정"])],
                        title=f"효율(광고 후 이익률) 상위 {(f['_end'] == '상위').sum()} · 하위 {(f['_end'] == '하위').sum()}"
                              f"<br>매출 비중 0.5% 이상 {int((cur['판매가매출'] >= tot * 0.005).sum())}개 중 · 막대 옆: 이익률 · 매출",
                        xtitle="광고 후 이익률")
        fig_all = bubble(cur.head(40), False)
    else:
        fig = bubble(focus, True)

    flag = cur[cur["판정"] != ""]
    show = pd.concat([cur.head(n), flag]).drop_duplicates("key")
    show = show.assign(ID=show.apply(_ids, axis=1), 비중=show["판매가매출"] / tot)
    tbl = show[["판정", "계정", "상품명", "ID", "판매가매출", "비중", "성장률", "광고비", "광고비율", "광고후이익", "광고후이익률", "판매량"]].copy()
    for c in ("비중", "성장률", "광고비율", "광고후이익률"):
        tbl[c] = tbl[c].map(lambda x: _pct(x) if c != "성장률" else _sgn(x))
    summary = [f"매출 상위 {n80}개 상품이 매출의 80%를 만듭니다 (전체 {len(cur)}개)."]
    if mk_on:
        summary.append(f"외부 마케팅비 {_man(cur['마케팅비'].sum())}을 쓴 상품은 광고 후 이익에서 그 비용까지 빼서 봤습니다.")
    cnt = cur["판정"].value_counts()
    for g in ("적자 주력", "주력 하락", "연속 하락", "성장 · 흑자"):
        if cnt.get(g):
            ex = cur[cur["판정"] == g].iloc[0]
            summary.append(f"{g} {cnt[g]}개 (예: {ex['상품명'][:26]} {_man(ex['판매가매출'])})")
    actions = []
    for _, r in cur[cur["판정"] == "적자 주력"].head(2).iterrows():
        actions.append(f"{r['상품명'][:32]}: 광고 후 이익 {_won(r['광고후이익'])} → 광고비 {_man(r['광고비'])} 중 손해 캠페인·키워드부터 감액")
    for _, r in cur[cur["판정"] == "성장 · 흑자"].head(1).iterrows():
        actions.append(f"{r['상품명'][:32]}: 성장 {_sgn(r['성장률'])} · 흑자 → 재고·예산 여유 확인 후 확대")
    facts = {"상품수": len(cur), "매출80%상품수": n80, "판정수": cnt.to_dict(),
             "판정상품": cur[cur["판정"] != ""][["상품명", "판정", "판매가매출", "성장률", "광고후이익"]].head(15).round(3).to_dict("records")}
    up = rising(p, it)
    if len(up):
        top = up.iloc[0]
        nk = int((up["잠재력"] == "키울 후보").sum())
        summary.append(f"판매량 급상승 {len(up)}개 (키울 후보 {nk}개) — 1위 {top['상품명'][:26]} {top['판매량 전→후']}개 ({top['성장 성격']})")
        for _, r in up[up["잠재력"] == "키울 후보"].head(2).iterrows():
            if any(r["상품명"][:32] in a for a in actions):
                continue
            actions.append(f"{r['상품명'][:32]}: 판매량 {r['판매량 전→후']}개 · {r['성장 성격']} → 재고 확보, 전용 캠페인·키워드 테스트")
        facts["급상승"] = up[["상품명", "잠재력", "성장 성격", "판매량 전→후", "연속 증가 주", "광고 후 이익률"]].head(10).round(3).to_dict("records")
    caution = ("성장률은 이전 주 평균 대비입니다. 판정: 적자 주력 = 매출 1% 이상인데 광고 후 적자 · 주력 하락 = 매출 80% 안 상품이 −20% 이하 · "
               "연속 하락 = 3주 연속 감소 · 성장·흑자 = +30% 이상, 광고 후 이익률 5% 이상, 매출 0.5% 이상. "
               f"급상승 = 기준 주 판매량 {RISE_MIN_UNITS}개 이상, 이전 평균보다 {RISE_MIN_ADD}개 이상·{RISE_MIN_RATIO}배 이상(매출 크기 무관). "
               "키울 후보 = 2주 이상 연속 증가 + 광고 후 이익률 5% 이상.")
    r = Result("W4", QUESTIONS["W4"], f"{p.base} 상품 지도", fig, tbl.reset_index(drop=True), facts, summary, actions, caution,
               sheets={"W4_상품": cur.drop(columns=["key"]), **({"W4_급상승": up} if len(up) else {})})
    r.fig_all = fig_all
    return r


RUN = {"W1": w1_summary, "W2": w2_pnl, "W3": w3_cause, "W4": w4_items}


def run_all(p: Pack, keys: list[str] | None = None) -> list[Result]:
    out = []
    for k in keys or list(RUN):
        try:
            out.append(RUN[k](p))
        except Exception as e:  # 한 장이 실패해도 나머지는 보여 줌
            out.append(_fail(k, QUESTIONS[k], f"계산 중 오류: {e}"))
    return out
