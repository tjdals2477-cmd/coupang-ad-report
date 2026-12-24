"""고정 질문 15개 — 운영 성과 관리 '분석기용 받기' 파일(양식 ops-part-v1) 또는 주간 분석 패키지.

상품 손익 S1~S5 · 트래픽 분석 T1~T5 · 광고 점검 D1~D5, 세 파트를 합친 상품별 할 일(board).
원칙
- 계산·판정은 모두 규칙. AI는 facts만 받아 설명한다.
- 자료가 빠진 주는 추정하지 않는다. 비교할 수 없으면 무엇을 올려야 하는지 알려 준다.
- 역할(S1)은 주간 화면의 선택과 집중(P1)과 같은 함수로 판정해 결론이 엇갈리지 않게 한다.
- 광고 할 일은 쿠팡에서 실제로 바꿀 수 있는 것(목표 ROAS·제외 키워드·상품 구성·예산)으로만 쓴다.
"""
from __future__ import annotations

import io
import math
import re
import zipfile
from dataclasses import dataclass, field

import numpy as np
import pandas as pd
import plotly.graph_objects as go
from plotly.subplots import make_subplots

from . import mart, portfolio
from .recipes import C_BAD, C_GOOD, C_LIGHT, C_MAIN, C_MID, C_WARN, Result, _fail, _layout, _man
from .weekly import ID_COLS, SHEETS, Pack, _ids, _info_dict, is_excluded, item_key
from .weekly import _short as _wshort

PART_FORMAT = "ops-part-v1"
KINDS = {"상품 손익": ["P_상품주차", "P_옵션손익"],
         "트래픽 분석": ["T_상품주차", "T_조치"],
         "광고 점검": ["A_계정평균", "A_상품", "A_캠페인상품", "A_키워드"]}
QUESTIONS = {
    "S1": "상품별 역할은? (키울 상품 · 지킬 상품 · 정리할 상품)",
    "S2": "늘린 광고비가 이익이 됐나?",
    "S3": "광고 의존이 커진 상품은?",
    "S4": "이익은 왜 줄었나?",
    "S5": "어느 묶음을 밀어야 하나?",
    "T1": "어느 단계에서 막혔나? (유입 · 장바구니 · 결제)",
    "T2": "다음 히어로 후보는?",
    "T3": "유입은 많은데 안 팔리는 상품은?",
    "T4": "계속 떨어지는 상품은?",
    "T5": "지난 조치가 효과 있었나?",
    "D1": "광고 손해의 원인과 처방은?",
    "D2": "예산을 어디로 옮길까?",
    "D3": "제외할 키워드는?",
    "D4": "광고를 줄여 볼 상품은?",
    "D5": "캠페인에서 뺄 상품은?",
}
PART_OF = {"S": "상품 손익", "T": "트래픽 분석", "D": "광고 점검"}

# 판정 기준 (바꾸기 쉽게 한곳에)
MIN_VIEWS = 100          # 전환 판정 최소 조회
MIN_CLK = 30             # 광고 판정 최소 클릭
COST_OK = 0.7            # 원가 연결률 70% 이상만 이익 판정
AD_MOVE = 10000          # 광고비 변화로 볼 최소 금액
STEP = 0.8               # 기준의 80% 아래 = 막힘
SHIFT = 0.3              # 예산 이동·감액 테스트 비율
MAX_UP = 0.2             # 받는 상품 증액 상한
PEER_LO, PEER_HI = 0.5, 2.0   # 비슷한 가격대 = 주문당 결제액이 절반~2배
PEER_MIN = 5             # 비교할 상품이 이보다 적으면 계정 전체 중앙값
WIN_OK = 0.8             # 아이템위너 비율이 이보다 낮으면 위너부터
MIN_LOSS = 5000          # 이보다 작은 광고 손실은 조정 대상으로 보지 않음 (4주 합)


@dataclass
class Bundle:
    info: dict
    sheets: dict[str, pd.DataFrame]
    account: str
    base: str                 # 기준 주 표시 이름
    start: str                # 기준 주 시작일
    n: int                    # 주수
    parts: list[str] = field(default_factory=list)
    channel: str = "전체"
    files: list[str] = field(default_factory=list)
    made: dict[str, str] = field(default_factory=dict)   # 파트 → 생성 시각
    notes: list[str] = field(default_factory=list)

    @property
    def key(self) -> tuple:
        return (self.account, self.start, self.n)


# ---------- 읽기 ----------
def _sheet_names(data: bytes) -> list[str]:
    """엑셀을 다 열지 않고 시트 이름만."""
    try:
        from html import unescape
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            x = z.read("xl/workbook.xml").decode("utf-8", "ignore")
        return [unescape(m) for m in re.findall(r"<sheet\b[^>]*?\bname=\"([^\"]*)\"", x)]
    except Exception:
        return []


def is_part(data: bytes) -> bool:
    names = _sheet_names(data)
    if "00_정보" not in names or "자료상태" not in names or "01_계정" in names:
        return False
    try:
        return _info_dict(pd.read_excel(io.BytesIO(data), sheet_name="00_정보")).get("양식") == PART_FORMAT
    except Exception:
        return False


VIEW_ONLY = [({"상품별", "옵션별 판매"}, "상품 손익"), ({"상품별 흐름"}, "트래픽 분석"),
             ({"상품별", "광고 옵션별", "캠페인별"}, "광고 점검")]


def view_only_kind(data: bytes) -> str | None:
    """운영 성과 관리 '엑셀 전체/선택' 파일이면 어느 탭인지. 주별 자료가 없어 고정 질문에 쓸 수 없다."""
    names = set(_sheet_names(data))
    return next((k for need, k in VIEW_ONLY if names == need), None)


def _clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for c in [*ID_COLS, "캠페인ID", "판매옵션ID"]:
        if c in df:
            df[c] = df[c].fillna("").astype(str).str.replace(r"\.0$", "", regex=True)
    return df


def load_part(data: bytes, name: str = "") -> Bundle:
    raw = pd.read_excel(io.BytesIO(data), sheet_name=None, dtype={c: str for c in [*ID_COLS, "캠페인ID", "판매옵션ID"]})
    info = _info_dict(raw["00_정보"])
    if info.get("양식") != PART_FORMAT:
        raise ValueError(f"양식이 '{PART_FORMAT}'가 아닙니다 (지금: {info.get('양식') or '없음'}).")
    kind = info.get("파트", "")
    if kind not in KINDS:
        raise ValueError(f"파트를 알 수 없습니다 ({kind or '빈칸'}).")
    miss = [s for s in KINDS[kind] + ["자료상태"] if s not in raw]
    if miss:
        raise ValueError("시트가 없습니다: " + ", ".join(miss) + " — 파일을 고치지 말고 받은 그대로 올려 주세요.")
    b = Bundle(info, {k: _clean(v) for k, v in raw.items() if k != "00_정보"}, info.get("계정", ""), info.get("기준 주", ""),
               info.get("기준 주 시작", ""), int(float(info.get("주수") or 0)), [kind], info.get("선택 채널") or "전체", [name],
               {kind: info.get("생성 시각", "")})
    if not b.start or b.n < 2:
        raise ValueError("기준 주나 주수 정보가 비어 있습니다.")
    return b


def from_pack(p: Pack, name: str = "") -> Bundle | None:
    """주간 분석 패키지에 고정 질문 시트가 있으면 묶음으로. 예전 패키지면 None."""
    if p.info.get("고정 질문 양식") != PART_FORMAT:
        return None
    parts = [k for k, need in KINDS.items() if all(s in p.sheets for s in need)]
    if not parts or "자료상태" not in p.sheets:
        return None
    t = p.info.get("생성 시각", "")
    keep = {s for k in parts for s in KINDS[k]} | {"자료상태"}
    acct = "전체" if p.account.startswith("전체") else p.account
    return Bundle(p.info, {k: _clean(v) for k, v in p.sheets.items() if k in keep}, acct, p.info.get("기준 주", p.base),
                  p.info.get("기준 주 시작", ""), int(float(p.info.get("주수") or p.n)), parts, "전체", [name], {k: t for k in parts})


def merge(items: list[Bundle]) -> list[Bundle]:
    """계정·기준 주·주수가 같은 파일끼리만 합친다. 같은 파트가 둘이면 나중에 만든 파일을 쓴다."""
    out: dict[tuple, Bundle] = {}
    for b in sorted(items, key=lambda x: max(x.made.values() or [""])):
        o = out.get(b.key)
        if o is None:
            out[b.key] = Bundle(dict(b.info), dict(b.sheets), b.account, b.base, b.start, b.n, list(b.parts), b.channel,
                                list(b.files), dict(b.made), list(b.notes))
            continue
        for k in b.parts:
            if k in o.parts:
                o.notes.append(f"'{k}' 파일이 두 개라 나중에 받은 것({b.files[0]})으로 분석합니다.")
            else:
                o.parts.append(k)
            for s in KINDS[k]:
                o.sheets[s] = b.sheets[s]
            o.made[k] = b.made[k]
        o.sheets["자료상태"] = b.sheets["자료상태"]
        o.info.update({k: v for k, v in b.info.items() if k.startswith("키워드")})
        if b.channel != o.channel:
            # 광고 점검 탭에는 채널 선택이 없어 늘 '전체' → 다른 탭에서 고른 채널을 따른다
            pick = [c for c in (o.channel, b.channel) if c != "전체"]
            o.channel = pick[0] if len(set(pick)) == 1 else "전체"
        o.files += b.files
    for o in out.values():
        o.parts.sort(key=list(KINDS).index)
    return sorted(out.values(), key=lambda x: (x.start, len(x.parts)), reverse=True)


# ---------- 공통 계산 ----------
P_NUM = ["판매가매출", "순매출", "판매량", "판매수량(낱개)", "주문수", "원가", "판매수수료", "물류비", "기타비용", "공헌이익", "광고비",
         "광고직접전환", "광고전환매출", "광고후이익", "마케팅비"]
T_NUM = ["방문자", "조회", "장바구니기준방문자", "장바구니", "주문", "판매량", "판매가매출", "순매출", "공헌이익", "광고후이익", "광고노출", "광고클릭"]


def _numcols(df: pd.DataFrame, skip=()) -> pd.DataFrame:
    text = {"주차시작", "주차", "시작일", "종료일", "계정", "채널", "상품명", "옵션명", "캠페인", "키워드", "원인", "참고", "원인설명", "감액후보",
            "제외후보", "캠페인별 광고비", "유입자료", "유입추정", "상태", "유형", "변경 전", "변경 후", "이유", "판단", "결과 메모",
            "캠페인ID", "판매옵션ID", *ID_COLS, *skip}
    df = df.copy()
    for c in df.columns:
        if c not in text and c != "key":
            df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


def _pick(b: Bundle, sheet: str, ch: str) -> pd.DataFrame:
    """채널을 고르고, 상품 키를 붙이고, 관리 제외 옵션을 뺀 표."""
    d = b.sheets[sheet]
    if ch != "전체" and "채널" in d:
        d = d[d["채널"].astype(str).map(lambda x: ch in [y.strip() for y in x.split(",")])]
    d = _numcols(d)
    if "상품명" in d:
        d["상품명"] = d["상품명"].fillna("").astype(str)
        d["key"] = item_key(d) if len(d) else pd.Series(dtype=str)
        d = d[~is_excluded(d["key"])] if len(d) else d
    return d.reset_index(drop=True)


def _meta(d: pd.DataFrame) -> pd.DataFrame:
    return d.sort_values("주차순번", ascending=False, kind="stable").drop_duplicates("key").set_index("key")[["계정", "상품명", *ID_COLS]] \
        if "주차순번" in d else d.drop_duplicates("key").set_index("key")[["계정", "상품명", *ID_COLS]]


def _half(b: Bundle) -> int:
    return max(1, b.n // 2)


def _span(b: Bundle) -> tuple[str, str]:
    h = _half(b)
    return f"최근 {h}주", f"그 전 {h}주"


def _sum(d: pd.DataFrame, lo: int, hi: int, cols) -> pd.DataFrame:
    """주차순번 lo~hi(0 = 기준 주, 음수 = 이전)의 상품별 합. 원가연결률은 매출 가중."""
    x = d[(d["주차순번"] >= lo) & (d["주차순번"] <= hi)]
    g = x.groupby("key")[list(cols)].sum(min_count=1).fillna(0)
    if "원가연결률(%)" in x:
        w = x["순매출"].abs().fillna(0)
        num = (x["원가연결률(%)"].fillna(0) / 100 * w).groupby(x["key"]).sum()
        den = w.groupby(x["key"]).sum()
        g["ok"] = (num / den.replace(0, np.nan)).reindex(g.index)
    return g


def _short(name: str, n: int = 14) -> str:
    """차트용 짧은 이름. '…센서등 15W_ 국내제조'처럼 밑줄 뒤가 설명뿐이면 앞부분을 쓴다."""
    h, _, t = str(name).rpartition("_")
    return _wshort(h if h and t.startswith(" ") and not re.search(r"\d", t) else name, n)


def _n(name) -> str:
    """문장용 이름. 길면 가운데를 줄이되 끝의 코드 괄호는 남긴다 (색상만 다른 상품을 구분)."""
    s = str(name).strip()
    if len(s) <= 44:
        return s
    m = re.search(r"\s*(\([^()]*\))$", s)
    return s[:28].rstrip() + "… " + m.group(1) if m else s[:42].rstrip() + "…"


def _safe(a, b):
    return a / b.replace(0, np.nan)


def _pct(x, k=1) -> str:
    return "-" if x is None or pd.isna(x) or np.isinf(x) else f"{x * 100:.{k}f}%"


def _w(x) -> str:
    """부호 있는 금액."""
    return "-" if pd.isna(x) else f"{'+' if x >= 0 else '−'}{_man(abs(x))}"


def wilson(k: float, n: float, z: float = 1.28) -> tuple[float, float]:
    """전환율의 80% 신뢰 구간. 조회가 적은 상품이 우연히 높거나 낮게 나온 것을 거른다."""
    if not n or n <= 0:
        return float("nan"), float("nan")
    p = min(max(k / n, 0), 1)
    d = 1 + z * z / n
    c = p + z * z / (2 * n)
    r = z * math.sqrt(p * (1 - p) / n + z * z / (4 * n * n))
    return (c - r) / d, (c + r) / d


def coverage(b: Bundle, ch: str, kind: str, lo: int) -> tuple[set[str], list[str], set[str]]:
    """kind: sale | ad | traffic. lo~0주 자료가 온전한 계정, 빠진 내역, 추정이 섞인 계정."""
    c = _numcols(b.sheets["자료상태"])
    if ch != "전체":
        c = c[c["채널"] == ch]
    c = c[c["주차순번"] >= lo]
    need = -lo + 1
    ok, bad, est = set(), [], set()
    for a, x in c.groupby("계정"):
        miss = []
        if kind == "ad" and not x["광고일수"].fillna(0).any():
            bad.append(f"{a}: 광고 자료 없음")
            continue
        for ch1, y in x.groupby("채널"):
            if kind == "ad" and not y["광고일수"].fillna(0).any():
                continue
            if kind == "traffic" and not y["유입자료"].astype(str).eq("Y").any():
                # 유입 자료가 아예 없는 채널은 건너뛰되, 매출이 있는 유일한 채널이면 부족으로 본다
                if x["유입자료"].astype(str).eq("Y").any():
                    continue
            for _, r in y.iterrows():
                if kind == "sale" and r["판매일수"] < 6:
                    miss.append(f"{r['주차']} 판매 {r['판매일수']:.0f}/7일")
                elif kind == "ad" and r["광고일수"] < 7:
                    miss.append(f"{r['주차']} 광고 {r['광고일수']:.0f}/7일")
                elif kind == "traffic" and str(r["유입자료"]) != "Y":
                    miss.append(f"{r['주차']} 유입 자료 부족")
        wk = x["주차순번"].nunique()
        if wk < need:
            miss.append(f"{need}주 중 {wk}주만 있음")
        if miss:
            bad.append(f"{a}: " + " · ".join(list(dict.fromkeys(miss))[:4]))
        else:
            ok.add(a)
        if x["유입추정"].astype(str).eq("Y").any():
            est.add(a)
    return ok, bad, est


FILE_OF = {"sale": "판매 자료(그로스·윙 판매수수료, 로켓 상품별+기간별 판매)", "ad": "쿠팡 광고 보고서(일별)", "traffic": "비즈니스 인사이트(상품별+기간별, 월~일)"}


def _short_data(key: str, bad: list[str], kind: str) -> Result:
    why = "자료 부족 — " + (" / ".join(bad) if bad else "이 채널의 자료가 없습니다")
    return _fail(key, QUESTIONS[key], why + f". 운영 성과 관리 '데이터' 화면에 {FILE_OF[kind]}를 올린 뒤 다시 받아 주세요.")


def _cau(bad: list[str], *more: str) -> str:
    out = [m for m in more if m]
    if bad:
        out.insert(0, "자료가 빠져 비교에서 뺀 계정: " + " / ".join(bad) + ".")
    return " ".join(out)


def _none(key: str, line: str, cau: str = "", table: pd.DataFrame | None = None, facts: dict | None = None, fmt: dict | None = None) -> Result:
    """계산은 됐는데 해당하는 상품이 없는 경우 (자료 부족과 구분)."""
    r = Result(key, QUESTIONS[key], QUESTIONS[key], None, table if table is not None else pd.DataFrame(), facts or {"결과": line}, [line], [], cau)
    r.fmt = fmt or {}
    if len(r.table):
        r.sheets = {f"{key}_{PART_OF[key[0]].replace(' ', '')}": r.table}
    return r


def _err(key: str, e: Exception) -> Result:
    """자료 문제가 아니라 프로그램 오류. 화면에서 '자료 부족'과 헷갈리지 않게 따로 표시한다."""
    r = _fail(key, QUESTIONS.get(key, key), f"계산 중 오류: {type(e).__name__}: {e} — 자료 문제가 아닙니다. 이 문구를 캡처해 알려 주세요.")
    r.error = True
    return r


# ---------- 숫자 서식 (표는 숫자로 두고 보여 줄 때만 꾸민다 → 열 정렬이 제대로 된다) ----------
def fmt_value(v, kind: str = "") -> str:
    """kind: p0·p1·p2 = 비율(0.05 → 5%), r0·r1·r2 = 퍼센트 숫자(480 → 480%), s0 = 부호 있는 비율, pp = %p, x1 = 배, 빈칸 = 천 단위"""
    if v is None or (isinstance(v, (float, np.floating)) and (np.isnan(v) or np.isinf(v))):
        return "-"
    if isinstance(v, str) or not isinstance(v, (int, float, np.integer, np.floating)):
        return str(v)
    if kind in ("p0", "p1", "p2"):
        return f"{v:,.{kind[1]}%}"
    if kind in ("r0", "r1", "r2"):      # 이미 퍼센트 숫자 (480 → 480%)
        return f"{v:,.{kind[1]}f}%"
    if kind == "s0":
        return f"{v:+,.0%}"
    if kind == "pp":
        return f"{v:+,.1f}%p"
    if kind == "d2":
        return f"{v:,.2f}"
    if kind == "x1":
        return f"{v:,.1f}배"
    return f"{0 if abs(v) < 0.5 else v:,.0f}"


def _vs(v, ref, kind: str = "", unit: str = "") -> str:
    """값 → 기준값 (기준이 없으면 '기준 모름')"""
    return f"{fmt_value(v, kind)}{unit} → " + (f"{fmt_value(ref, kind)}{unit}" if pd.notna(ref) else "모름")


def shown(t: pd.DataFrame, fmt: dict | None = None) -> pd.DataFrame:
    """화면 글자로 바꾼 표 (PDF·AI용)."""
    fmt, t = fmt or {}, t.copy()
    for c in t.columns:
        if c in fmt or pd.api.types.is_numeric_dtype(t[c]):
            t[c] = [fmt_value(v, fmt.get(c, "")) for v in t[c]]
    return t


# ---------- 여러 지표를 상품별로 나란히 ----------
@dataclass
class Panels:
    """상품 × 지표 막대. cols = [{t: 제목, v: 값, x: 글씨, c: 색, r: 기준값(없으면 None)}]. 화면(plotly)과 PDF(matplotlib)가 같이 쓴다."""
    labels: list
    cols: list
    hover: list = field(default_factory=list)
    legend: str = ""


def _uniq(names) -> list[str]:
    seen: dict[str, int] = {}
    out = []
    for n in names:   # 짧은 이름이 같아도 막대가 합쳐지지 않게
        k = seen.get(n, 0)
        seen[n] = k + 1
        out.append(n + "\u200b" * k)
    return out


def _nums(x) -> list[float]:
    return [float(v) if v is not None and pd.notna(v) and not np.isinf(v) else np.nan for v in x]


def panel_col(title: str, values, texts, colors, ref=None) -> dict:
    v = _nums(values)
    c = [colors] * len(v) if isinstance(colors, str) else list(colors)
    return dict(t=title, v=v, x=[t if not np.isnan(a) else "자료 없음" for t, a in zip(texts, v)], c=c, r=_nums(ref) if ref is not None else None)


def panel_range(c: dict) -> tuple[float, float]:
    z = [a for a in c["v"] if not np.isnan(a)] + [0.0]
    lo, hi = min(z), max(z)
    ref = [a for a in c["r"] or [] if not np.isnan(a)]
    if ref:      # 기준값 하나가 유난히 크면 막대가 다 납작해진다 → 막대 최댓값의 1.6배까지만
        hi = max(hi, min(max(ref), hi * 1.6)) if hi > 0 else max(ref)
        c["r"] = [min(a, hi) if not np.isnan(a) else a for a in c["r"]]
    span = (hi - lo) or 1.0
    return lo - span * (0.04 if lo < 0 else 0), max(hi, 0) + span * 0.95


def panels_fig(p: Panels) -> go.Figure:
    n, m = len(p.labels), len(p.cols)
    lab = _uniq(p.labels)[::-1]
    fig = make_subplots(rows=1, cols=m, shared_yaxes=True, horizontal_spacing=0.012, subplot_titles=[c["t"] for c in p.cols])
    hov = (p.hover or p.labels)[::-1]
    for i, c in enumerate(p.cols, 1):
        lo, hi = panel_range(c)
        fig.add_bar(y=lab, x=c["v"][::-1], orientation="h", marker=dict(color=c["c"][::-1]), width=0.62, customdata=hov, hovertemplate="%{customdata}<extra></extra>", row=1, col=i)
        top = [max([0.0] + [a for a in (v, r) if not np.isnan(a)]) for v, r in zip(c["v"], c["r"] or c["v"])]
        fig.add_scatter(y=lab, x=top[::-1], mode="text", text=["  " + t for t in c["x"]][::-1], textposition="middle right", textfont=dict(size=12), hoverinfo="skip", cliponaxis=False, row=1, col=i)
        if c["r"]:
            fig.add_scatter(y=lab, x=c["r"][::-1], mode="markers", marker=dict(symbol="line-ns", size=20, line=dict(width=2.5, color="#1E3A52")), hoverinfo="skip", row=1, col=i)
        fig.update_xaxes(range=[lo, hi], showticklabels=False, showgrid=False, row=1, col=i)
        if lo < 0:
            fig.add_vline(x=0, line=dict(color=C_MID, width=1), row=1, col=i)
    _layout(fig, max(230, 36 * n + 70))
    fig.update_layout(margin=dict(l=10, r=10, t=44, b=10), bargap=0.3)
    fig.update_yaxes(showgrid=True, automargin=True, ticks="")
    fig.update_xaxes(zeroline=False)
    for a in fig.layout.annotations:      # 제목을 칸 왼쪽에 맞춘다
        a.update(font=dict(size=13, color="#1E3A52"))
    return fig


def _res(key, title, fig, table, summary, actions, cau="", facts=None, bars=None, marks=None, fmt=None, panels: Panels | None = None, hl=None, pdf=None) -> Result:
    """bars = PDF 막대 (이름, 값, 색). marks = 통합 표에서 쓸 상품별 결과 {key: dict}
    fmt = {열: 서식}, panels = 상품 × 지표 차트, hl = {열: 강조할 행 번호}, pdf = PDF 표에 넣을 열"""
    fmt = fmt or {}
    f = {"요약": summary, "상위": shown(table.drop(columns=[c for c in ("ID",) if c in table]).head(8), fmt).to_dict("records")}
    f.update(facts or {})
    if fig is None and panels is not None:
        fig = panels_fig(panels)
    r = Result(key, QUESTIONS[key], title, fig, table, f, summary, actions, cau, sheets={f"{key}_{PART_OF[key[0]].replace(' ', '')}": table})
    r.bars, r.marks, r.fmt, r.panels, r.hl, r.pdf = bars, marks or {}, fmt, panels, hl or {}, pdf
    return r


def _idcol(m: pd.DataFrame, ix) -> list[str]:
    return [_ids(m.loc[k]) for k in ix]


# ---------- 상품 손익 ----------
def shaky_traffic(b: Bundle, ch: str) -> set[str]:
    """최근 5주(역할 판정에 쓰는 기간)의 유입 자료가 빠졌거나 추정인 계정. 이 계정은 유입·전환으로 할 일을 정하지 않는다."""
    if "T_상품주차" not in b.sheets:
        return set()
    ok, _, est = coverage(b, ch, "traffic", -min(4, b.n - 1))
    return set(b.sheets["자료상태"]["계정"].astype(str)) - (ok - est)


def drop_traffic_todo(p1: Result, bad: set[str]) -> dict:
    """상품 키 → 할 일. 유입 자료를 믿을 수 없는 계정의 '조회 n → m' 같은 할 일은 뺀다."""
    pl = getattr(p1, "plan", pd.DataFrame())
    if not len(pl):
        return {}
    return {q["item_key"]: q for _, q in pl.iterrows() if not (q["계정"] in bad and re.match(r"(조회|전환율) ", str(q["할일"])))}


def synth_pack(b: Bundle, ch: str) -> Pack | None:
    """파트 파일 → 주간 패키지 모양. 역할 판정을 주간 화면과 같은 함수로 하기 위함."""
    if "P_상품주차" not in b.sheets:
        return None
    p = _pick(b, "P_상품주차", ch)
    if p.empty:
        return None
    gk = ["주차시작", "주차", "주차순번", "계정", *ID_COLS, "상품명"]
    s = p.groupby(gk, as_index=False, dropna=False)[P_NUM].sum()
    s["채널"] = ch
    if "T_상품주차" in b.sheets:
        t0 = _pick(b, "T_상품주차", ch)
        t0 = t0[~t0["계정"].isin(shaky_traffic(b, ch))].reset_index(drop=True)
        t = t0.groupby(gk, as_index=False, dropna=False)[["방문자", "조회", "장바구니", "주문", "광고노출", "광고클릭"]].sum()
        if len(t):
            w = t0.assign(_w=t0["아이템위너(%)"] * t0["조회"], _v=t0["조회"].where(t0["아이템위너(%)"].notna()))
            z = w.groupby(gk, dropna=False)[["_w", "_v"]].sum(min_count=1)
            t["아이템위너(%)"] = (z["_w"] / z["_v"].replace(0, np.nan)).to_numpy()
    else:
        t = pd.DataFrame(columns=[*gk, "방문자", "조회", "장바구니", "주문", "광고노출", "광고클릭", "아이템위너(%)"])
    a = p.groupby(["주차시작", "주차", "주차순번", "계정"], as_index=False)[P_NUM].sum()
    a["채널"] = "전체"
    sh = {n: pd.DataFrame() for n in SHEETS[1:]}
    for n in ("04_광고캠페인", "05_광고상품", "06_키워드", "07_조치"):
        sh[n] = pd.DataFrame()
    sh.update({"01_계정": a, "02_상품": s, "03_트래픽": t})
    weeks = list(a[["주차", "주차순번"]].drop_duplicates().sort_values("주차순번")["주차"])
    return Pack({"생성 시각": b.info.get("생성 시각", "")}, sh, weeks, weeks[-1], None, b.account)


def ad4(b: Bundle, ch: str = "전체") -> pd.DataFrame | None:
    """상품별 최근 4주 광고 손익 (역할 판정의 '광고 손실'에 씀)."""
    if "A_상품" not in b.sheets:
        return None
    a = _pick(b, "A_상품", ch)
    if a.empty:
        return None
    return pd.DataFrame({"item_key": a["key"], "ad_profit4": a["광고이익"], "ad_sales4": a["전환매출"], "be_roas": a["손익분기ROAS(%)"],
                         "campaigns": a["캠페인별 광고비"].fillna("")}).drop_duplicates("item_key")


def roles(b: Bundle, ch: str) -> Result:
    p = synth_pack(b, ch)
    if p is None:
        return _fail("P1", portfolio.QUESTION, "상품 손익 자료가 없습니다.")
    m = mart.build([("part", p)])
    try:
        accts = sorted(set(p.sheets["02_상품"]["계정"].astype(str)))
        return portfolio.p1_portfolio(m, pd.to_datetime(b.start).date(), accts, b.account, ad4=ad4(b, ch))
    finally:
        m.close()


def s1_roles(b: Bundle, ch: str, p1: Result | None = None) -> Result:
    ok, bad, _ = coverage(b, ch, "sale", -min(3, b.n - 1))
    if not ok:
        return _short_data("S1", bad, "sale")
    p1 = p1 or roles(b, ch)
    if not p1.ok:
        return _fail("S1", QUESTIONS["S1"], p1.summary[0])
    d = p1.data
    d = d[d["account"].isin(ok) & (d["s4"] != 0)].copy()
    if d.empty:
        return _none("S1", "최근 4주 매출이 있는 상품이 없습니다.")
    tot = d["s4"].clip(lower=0).sum() or 1
    g = [(k, d[d["decision"] == k]) for k in portfolio.ORDER]
    g = [(k, x) for k, x in g if len(x)]
    todo = {k: q["할일"] for k, q in drop_traffic_todo(p1, shaky_traffic(b, ch)).items()}
    d["_o"] = d["decision"].map({k: i for i, k in enumerate(portfolio.ORDER)})
    v = d.sort_values(["_o", "s4"], ascending=[True, False])
    tbl = pd.DataFrame({"역할": v["decision"], "상품명": v["item_name"], "할 일": v["item_key"].map(todo).fillna(""), "근거": v["why"], "4주 매출": v["s4"], "매출 비중": v["s4"].clip(lower=0) / tot,
                        "기준 주 매출 변화": v["growth"], "4주 판매량": v["u4"], "공헌이익": v["c4"].where(v["cost_known"]), "광고비": v["ad4"], "광고비율": v["adr4"], "광고 후 이익": v["p4"].where(v["cost_known"]),
                        "이익률": v["margin4"], "계정": v["account"],
                        "ID": [" · ".join(f"{a} {z}" for a, z in (("등록상품ID", p), ("SKU ID", q), ("이카운트 코드", e)) if z) for p, q, e in zip(v["product_id"], v["sku_id"], v["ecount_code"])]}).reset_index(drop=True)
    w = v[v["decision"] != "유지"]
    w = (w if len(w) >= 6 else v).head(16)
    known = w["cost_known"].astype(bool)
    pan = Panels([f"{_short(n, 20)} · {k}" for n, k in zip(w["item_name"], w["decision"])],
                 [panel_col("4주 매출", w["s4"], [f"{_man(x)} ({x / tot:.0%})" for x in w["s4"]], [portfolio.COLOR[k] for k in w["decision"]]),
                  panel_col("기준 주 매출 변화", w["growth"], [fmt_value(x, "s0") for x in w["growth"]], [C_GOOD if x >= 0 else C_BAD for x in w["growth"].fillna(0)]),
                  panel_col("광고비율", w["adr4"], [_pct(x, 0) for x in w["adr4"]], C_LIGHT),
                  panel_col("광고 후 이익", w["p4"].where(known), [f"{_man(x)} ({_pct(m, 0)})" for x, m in zip(w["p4"], w["margin4"])], [C_GOOD if x >= 0 else C_BAD for x in w["p4"]])],
                 [f"<b>{n}</b><br>{k}<br>{y}" for n, k, y in zip(w["item_name"], w["decision"], w["why"])],
                 "매출 막대 색 = 역할. 기준 주 매출 변화 = 그 전 주 평균과 비교. 광고 후 이익 괄호 = 이익률.")
    hero = d[d["decision"].str.startswith("히어로")]
    sm = [" · ".join(f"{k} {len(x)}" for k, x in g)]
    if len(hero):
        sm.append(f"히어로 {len(hero)}개가 매출의 {hero['s4'].sum() / tot * 100:.0f}%, 광고 후 이익 {_man(hero['p4'].sum())}")
    cut = d[d["decision"] == "축소·정리"]
    if len(cut):
        sm.append(f"정리 대상 {len(cut)}개가 4주 동안 {_man(-cut['p4'].sum())} 손실")
    unk = d[~d["cost_known"]]
    act = [f"{r['역할']} · {_n(r['상품명'])}: {r['할 일']}" for _, r in tbl[tbl["할 일"] != ""].head(3).iterrows()]
    return _res("S1", "상품 역할과 광고 후 이익 (최근 4주)", None, tbl, sm, act,
                _cau(bad, f"원가가 없는 상품 {len(unk)}개는 이익 판정을 하지 않았습니다." if len(unk) else "",
                     "" if b.n >= 4 else f"{b.n}주 자료라 판정이 흔들릴 수 있습니다."),
                bars=([k for k, _ in g], [x["p4"].sum() for _, x in g], C_MAIN),
                marks={k: {"역할": r} for k, r in zip(d["item_key"], d["decision"])}, panels=pan,
                fmt={"매출 비중": "p1", "기준 주 매출 변화": "s0", "광고비율": "p0", "이익률": "p1"}, pdf=["역할", "상품명", "할 일", "4주 매출", "광고비", "광고 후 이익", "이익률"])


def _two(b: Bundle, ch: str, sheet: str, cols, ok: set[str]) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """(최근 절반 합, 그 전 절반 합, 상품 정보). 온전한 계정만."""
    h = _half(b)
    d = _pick(b, sheet, ch)
    d = d[d["계정"].isin(ok)]
    m = _meta(d)
    r, p = _sum(d, -(h - 1), 0, cols), _sum(d, -(2 * h - 1), -h, cols)
    ix = r.index.union(p.index)
    return r.reindex(ix), p.reindex(ix), m.reindex(ix)


def s2_adprofit(b: Bundle, ch: str) -> Result:
    lo = -(2 * _half(b) - 1)
    ok1, bad1, _ = coverage(b, ch, "sale", lo)
    ok2, bad2, _ = coverage(b, ch, "ad", lo)
    ok, bad = ok1 & ok2, bad1 + bad2
    if not ok:
        return _short_data("S2", bad2 or bad1, "ad" if bad2 else "sale")
    r, p, m = _two(b, ch, "P_상품주차", P_NUM, ok)
    r0, p0 = r[P_NUM].fillna(0), p[P_NUM].fillna(0)
    known = r["ok"].fillna(1).ge(COST_OK) & p["ok"].fillna(1).ge(COST_OK)
    da, dp, ds = r0["광고비"] - p0["광고비"], r0["광고후이익"] - p0["광고후이익"], r0["판매가매출"] - p0["판매가매출"]
    x = pd.DataFrame({"m": m["상품명"], "acct": m["계정"], "a0": p0["광고비"], "a1": r0["광고비"], "da": da, "dp": dp, "ds": ds, "s0": p0["판매가매출"], "s1": r0["판매가매출"],
                      "p0": p0["광고후이익"], "p1": r0["광고후이익"], "id": _idcol(m, m.index)})
    x = x[known & (da.abs() >= AD_MOVE) & (da.abs() >= 0.1 * p0["광고비"].clip(lower=1))]
    now, was = _span(b)
    if x.empty:
        return _none("S2", f"{was}보다 광고비가 1만원·10% 이상 바뀐 상품이 없습니다.", _cau(bad))

    def judge(q):
        if q["da"] > 0:
            return "증액 유지" if q["dp"] > 0 else "증액 되돌리기"
        return "감액 유지" if q["dp"] >= 0 else "감액 다시 보기"
    x["v"] = x.apply(judge, axis=1)
    todo = {"증액 유지": "지금 예산 유지, 이익이 계속 늘면 한 번 더 소폭 증액", "증액 되돌리기": "늘린 예산을 이전 수준으로 되돌리고 원인(CPC·전환) 확인",
            "감액 유지": "줄인 예산 유지", "감액 다시 보기": "매출이 광고 때문에 빠졌는지 확인하고, 맞으면 예산 일부 복구"}
    col = {"증액 유지": C_GOOD, "증액 되돌리기": C_BAD, "감액 유지": C_MAIN, "감액 다시 보기": C_WARN}
    x = x.sort_values("dp")
    v = x if len(x) <= 14 else pd.concat([x.head(8), x.tail(6)])
    pan = Panels([f"{_short(n, 20)} · {k}" for n, k in zip(v["m"], v["v"])],
                 [panel_col("광고비 변화", v["da"], [f"{_w(z)} ({_man(a0)}→{_man(a1)})" for z, a0, a1 in zip(v["da"], v["a0"], v["a1"])], C_LIGHT),
                  panel_col("매출 변화", v["ds"], [_w(z) for z in v["ds"]], C_LIGHT),
                  panel_col("광고 후 이익 변화", v["dp"], [f"{_w(z)} ({_man(a0)}→{_man(a1)})" for z, a0, a1 in zip(v["dp"], v["p0"], v["p1"])], [col[k] for k in v["v"]])],
                 [f"<b>{n}</b><br>{k}<br>광고비 {_man(a0)} → {_man(a1)}<br>매출 {_man(s0)} → {_man(s1)}<br>광고 후 이익 {_man(q0)} → {_man(q1)}" for n, k, a0, a1, s0, s1, q0, q1 in
                  zip(v["m"], v["v"], v["a0"], v["a1"], v["s0"], v["s1"], v["p0"], v["p1"])], f"{now} − {was}. 광고비가 늘었는데 이익 막대가 왼쪽이면 되돌릴 상품입니다.")
    order = {"증액 되돌리기": 0, "감액 다시 보기": 1, "증액 유지": 2, "감액 유지": 3}
    y = x.assign(o=x["v"].map(order)).sort_values(["o", "dp"])
    tbl = pd.DataFrame({"판정": y["v"], "상품명": y["m"], "할 일": y["v"].map(todo), "광고비 증감": y["da"], "이익 변화": y["dp"], "매출 변화": y["ds"],
                        "늘린 광고비 1원당 이익": _safe(y["dp"], y["da"]).where(y["da"] > 0).round(2),
                        f"광고비({was})": y["a0"], f"광고비({now})": y["a1"], f"매출({was})": y["s0"], f"매출({now})": y["s1"], f"광고비율({was})": _safe(y["a0"], y["s0"].clip(lower=0)), f"광고비율({now})": _safe(y["a1"], y["s1"].clip(lower=0)),
                        f"광고 후 이익({was})": y["p0"], f"광고 후 이익({now})": y["p1"], "계정": y["acct"], "ID": y["id"]}).reset_index(drop=True)
    back = x[x["v"] == "증액 되돌리기"]
    up = x[x["da"] > 0]
    sm = [f"광고비를 늘린 {len(up)}개 중 {int((up['dp'] > 0).sum())}개만 이익이 늘었습니다" if len(up) else "광고비를 늘린 상품은 없습니다"]
    if len(back):
        sm.append(f"되돌릴 상품 {len(back)}개: 광고비 {_w(back['da'].sum())}, 이익 {_w(back['dp'].sum())}")
    sv = x[x["v"] == "감액 유지"]
    if len(sv):
        sm.append(f"광고비를 줄이고도 이익이 유지·증가한 상품 {len(sv)}개 (이익 {_w(sv['dp'].sum())})")
    act = [f"{_n(n)}: 광고비 {_man(a1)} → {_man(a0)} 수준으로 되돌리기" for n, a0, a1 in zip(back["m"].head(3), back["a0"], back["a1"])]
    return _res("S2", f"광고비 증감과 이익 증감 ({now} vs {was})", None, tbl, sm, act,
                _cau(bad, "이익은 실제 판매 기준이라 광고 외 요인(시즌·가격·재고)도 섞여 있습니다. 광고만의 효과로 단정하지 마세요."),
                bars=([_short(n, 18) for n in v["m"]], list(v["dp"]), C_MAIN), marks={k: {"광고비판정": z} for k, z in zip(x.index, x["v"])}, panels=pan,
                fmt={"늘린 광고비 1원당 이익": "d2", f"광고비율({was})": "p0", f"광고비율({now})": "p0"}, pdf=["판정", "상품명", "할 일", "광고비 증감", "매출 변화", "이익 변화"])


def s3_depend(b: Bundle, ch: str) -> Result:
    lo = -(2 * _half(b) - 1)
    ok1, bad1, _ = coverage(b, ch, "sale", lo)
    ok2, bad2, _ = coverage(b, ch, "ad", lo)
    ok, bad = ok1 & ok2, bad1 + bad2
    if not ok:
        return _short_data("S3", bad2 or bad1, "ad" if bad2 else "sale")
    r, p, m = _two(b, ch, "P_상품주차", P_NUM, ok)
    now, was = _span(b)

    def dep(z):
        nb = z["판매가매출"].fillna(0)
        return (z["광고직접전환"].fillna(0).clip(lower=0) / nb.where(nb > 0)).clip(upper=1)
    x = pd.DataFrame({"m": m["상품명"], "acct": m["계정"], "d1": dep(r), "d0": dep(p), "ad": r["광고비"], "s1": r["판매가매출"], "s0": p["판매가매출"], "ad0": p["광고비"], "id": _idcol(m, m.index)})
    x = x[(x["ad"] >= AD_MOVE) & (x["s1"] >= 30000) & (x["s0"] >= 30000) & x["d1"].notna() & x["d0"].notna()]
    if x.empty:
        return _none("S3", "두 기간 모두 매출이 있고 광고비가 1만원 이상인 상품이 없습니다.", _cau(bad))
    x["dd"] = x["d1"] - x["d0"]
    x["n1"], x["n0"] = x["s1"] * (1 - x["d1"]), x["s0"] * (1 - x["d0"])
    x["v"] = np.select([(x["dd"] >= 0.05) & (x["n1"] < x["n0"]), x["dd"] >= 0.05, x["d1"] >= 0.85, x["dd"] <= -0.05],
                       ["의존 커짐·자연 매출 감소", "의존 커짐", "이미 광고 의존", "의존 줄어듦"], "비슷")
    todo = {"의존 커짐·자연 매출 감소": "검색 순위·리뷰·상품명 점검이 먼저, 광고 증액은 멈춤", "의존 커짐": "자연 매출이 유지되는지 2주 더 확인, 리뷰 확보",
            "이미 광고 의존": "광고를 갑자기 끄지 말고 자연 유입(상품명·리뷰)부터 키우기", "의존 줄어듦": "광고비 소폭 감액 테스트 가능", "비슷": ""}
    y = x[x["v"] != "비슷"].assign(o=lambda z: z["v"].map({k: i for i, k in enumerate(todo)})).sort_values(["o", "s1"], ascending=[True, False])
    tbl = pd.DataFrame({"판정": y["v"], "상품명": y["m"], "할 일": y["v"].map(todo), f"광고 의존({was})": y["d0"], f"광고 의존({now})": y["d1"], "변화(%p)": (y["dd"] * 100).round(1),
                        f"자연 매출({was})": y["n0"], f"자연 매출({now})": y["n1"], "자연 매출 변화": y["n1"] - y["n0"], f"전체 매출({was})": y["s0"], f"전체 매출({now})": y["s1"],
                        f"광고비({was})": y["ad0"], f"광고비({now})": y["ad"], "계정": y["acct"], "ID": y["id"]}).reset_index(drop=True)
    fmt = {f"광고 의존({was})": "p1", f"광고 의존({now})": "p1", "변화(%p)": "pp"}
    up = x[x["v"].str.startswith("의존 커짐")].sort_values("dd", ascending=False)
    if up.empty:
        return _none("S3", f"광고 의존이 5%p 이상 커진 상품이 없습니다 (비교한 상품 {len(x)}개).", _cau(bad), tbl, fmt=fmt)
    v = up.head(12)
    lab = [_short(n, 20) for n in v["m"]]
    pan = Panels(lab, [panel_col("광고 의존", v["d1"], [f"{_pct(a, 0)} → {_pct(c, 0)}" for a, c in zip(v["d0"], v["d1"])], C_BAD, v["d0"]),
                       panel_col("자연 매출", v["n1"], [f"{_man(a)} → {_man(c)}" for a, c in zip(v["n0"], v["n1"])], [C_BAD if c < a else C_GOOD for a, c in zip(v["n0"], v["n1"])], v["n0"]),
                       panel_col("광고비", v["ad"], [f"{_man(a)} → {_man(c)}" for a, c in zip(v["ad0"].fillna(0), v["ad"])], C_LIGHT, v["ad0"])],
                 [f"<b>{n}</b><br>전체 매출 {_man(a)} → {_man(c)}" for n, a, c in zip(v["m"], v["s0"], v["s1"])], f"막대 = {now}, 세로선 = {was}. 자연 매출 막대가 세로선보다 짧으면 광고가 자연 판매를 대신하고 있다는 뜻입니다.")
    hard = up[up["v"].str.contains("감소")]
    sm = [f"광고 의존이 5%p 이상 커진 상품 {len(up)}개, 그중 자연 매출까지 줄어든 상품 {len(hard)}개"]
    t = up.iloc[0]
    sm.append(f"가장 큰 변화: {_n(t['m'])} {_pct(t['d0'], 0)} → {_pct(t['d1'], 0)} (자연 매출 {_w(t['n1'] - t['n0'])})")
    act = [f"{_n(n)}: {todo[k]}" for n, k in zip(up["m"].head(3), up["v"])]
    return _res("S3", f"광고 직접 전환 비중 ({was} → {now})", None, tbl, sm, act,
                _cau(bad, "광고 의존 = 광고 직접 전환매출 ÷ 판매가 매출. 최근 14일 전환은 아직 집계 중이라 실제 의존은 더 높을 수 있습니다."),
                bars=(lab, list(v["dd"] * 100), C_BAD), panels=pan, fmt=fmt,
                pdf=["판정", "상품명", "할 일", f"광고 의존({was})", f"광고 의존({now})", "자연 매출 변화", f"광고비({now})"])


def s4_why(b: Bundle, ch: str) -> Result:
    lo = -(2 * _half(b) - 1)
    ok1, bad1, _ = coverage(b, ch, "sale", lo)
    ok2, bad2, _ = coverage(b, ch, "ad", lo)
    noad = {x.split(":")[0] for x in bad2 if "광고 자료 없음" in x}      # 광고를 안 하는 계정은 광고비 0으로 비교
    ok = ok1 & (ok2 | noad)
    bad = bad1 + [x for x in bad2 if "광고 자료 없음" not in x]
    if not ok:
        return _short_data("S4", bad, "sale" if bad1 else "ad")
    r, p, m = _two(b, ch, "P_상품주차", P_NUM, ok)
    now, was = _span(b)
    known = r["ok"].fillna(1).ge(COST_OK) & p["ok"].fillna(1).ge(COST_OK)
    r0, p0 = r[P_NUM].fillna(0), p[P_NUM].fillna(0)
    u1, u0 = r0["판매수량(낱개)"], p0["판매수량(낱개)"]
    can = known & (u1 > 0) & (u0 > 0)
    r1, p1 = r0[can], p0[can]
    u1, u0 = u1[can], u0[can]

    def per(z, u, c):
        return z[c] / u
    e = pd.DataFrame(index=r1.index)
    e["판매량"] = (u1 - u0) * per(p1, u0, "공헌이익")
    e["개당 판매가"] = u1 * (per(r1, u1, "순매출") - per(p1, u0, "순매출"))
    e["원가"] = -u1 * (per(r1, u1, "원가") - per(p1, u0, "원가"))
    e["수수료·물류비"] = -u1 * ((r1["판매수수료"] + r1["물류비"]) / u1 - (p1["판매수수료"] + p1["물류비"]) / u0)
    # 기타(쿠폰·반품 등)는 공헌이익에서 거꾸로 구해, 여섯 원인의 합이 이익 변화와 정확히 같게
    e["쿠폰·반품 등"] = (r1["공헌이익"] - p1["공헌이익"]) - e.sum(axis=1)
    e["광고비"] = -(r1["광고비"] - p1["광고비"])
    dt = r1["광고후이익"] - p1["광고후이익"]
    if e.empty:
        return _none("S4", "두 기간 모두 팔리고 원가가 연결된 상품이 없어 비교할 수 없습니다.", _cau(bad))
    tot = e.sum()
    chg = float(dt.sum())
    rest = float((r0["광고후이익"] - p0["광고후이익"])[~can].sum())
    names = list(e.columns)
    fig = waterfall(was, now, float(p1["광고후이익"].sum()), {n: float(tot[n]) for n in names}, float(r1["광고후이익"].sum()))
    cause = e.apply(lambda q: q.idxmin() if q.min() < 0 else "", axis=1)
    fix = {"판매량": "유입·전환 확인 (트래픽 분석 T1·T4)", "개당 판매가": "할인·쿠폰·묶음 비중 확인", "원가": "매입 단가 변동 확인", "수수료·물류비": "묶음 구성·판매가 구간 확인",
           "쿠폰·반품 등": "쿠폰 판촉비·반품 내역 확인", "광고비": "늘린 캠페인·키워드 확인 (광고 점검 D1)"}
    t = pd.DataFrame({"상품명": m["상품명"].reindex(e.index), "이익 변화": dt, "가장 큰 원인": cause, **{c: e[c].where(e[c].abs() >= 0.5, 0.0) for c in names}, "계정": m["계정"].reindex(e.index)})
    t.insert(2, f"광고 후 이익({was})", p1["광고후이익"])
    t.insert(3, f"광고 후 이익({now})", r1["광고후이익"])
    pr0, pr1 = _safe(p1["순매출"], u0), _safe(r1["순매출"], u1)
    for c, z in ((f"판매수량({was})", u0), (f"판매수량({now})", u1), (f"개당 순매출({was})", pr0), (f"개당 순매출({now})", pr1), (f"광고비({was})", p1["광고비"]), (f"광고비({now})", r1["광고비"])):
        t[c] = z
    t["계정"] = t.pop("계정")
    t["ID"] = _idcol(m, t.index)
    dn = t[t["이익 변화"] < 0].sort_values("이익 변화")
    t = t.sort_values("이익 변화")
    t.insert(t.columns.get_loc("가장 큰 원인") + 1, "확인할 것", t["가장 큰 원인"].map(fix).where(t["이익 변화"] < 0, ""))
    t["이익 변화"] = t.pop("이익 변화")
    t = t[["상품명", "이익 변화", "가장 큰 원인", "확인할 것", *[c for c in t.columns if c not in ("상품명", "이익 변화", "가장 큰 원인", "확인할 것")]]]
    worst = tot.sort_values()
    sm = [f"비교한 {len(e)}개 상품의 광고 후 이익 {_w(chg)} ({was} {_man(p1['광고후이익'].sum())} → {now} {_man(r1['광고후이익'].sum())})"]
    neg = worst[worst <= -1000]
    if len(neg):
        sm.append("이익을 깎은 원인: " + " · ".join(f"{k} {_w(v)}" for k, v in neg.head(3).items()))
    if len(dn):
        sm.append(f"가장 많이 준 상품: {_n(dn.iloc[0]['상품명'])} {_w(dn.iloc[0]['이익 변화'])} ({dn.iloc[0]['가장 큰 원인']})")
    act = [f"{_n(q['상품명'])}: {fix.get(q['가장 큰 원인'], '')}" for _, q in dn.head(3).iterrows()]
    out = _res("S4", f"광고 후 이익 변화 원인 ({was} → {now})", fig, t.reset_index(drop=True), sm, act,
                _cau(bad, f"신규·판매 중단·원가 미연결 상품은 원인을 나눌 수 없어 뺐습니다 (이익 변화 {_w(rest)})." if abs(rest) >= 1000 else "",
                     "한 상품에 묶음 옵션이 여러 개면 '개당 판매가'에 묶음 비중 변화가 함께 들어갑니다."),
                bars=(names, [float(tot[n]) for n in names], C_MAIN), marks={k: {"이익원인": c} for k, c in cause.items() if dt[k] < 0},
                pdf=["상품명", "이익 변화", "가장 큰 원인", "확인할 것", "판매량", "개당 판매가", "광고비"])
    out.pick = ("이익 원인을 볼 상품", {str(t.loc[k, "상품명"]) + (f" · {t.loc[k, '계정']}" if b.account == "전체" else ""): dict(was=was, now=now, a=float(p1.loc[k, "광고후이익"]), e={n: float(e.loc[k, n]) for n in names}, z=float(r1.loc[k, "광고후이익"]))
                                    for k in t.index})
    return out


def waterfall(was: str, now: str, a: float, e: dict, z: float) -> go.Figure:
    names = list(e)
    fig = go.Figure(go.Waterfall(x=[was, *names, now], measure=["absolute", *["relative"] * len(names), "total"], y=[a, *e.values(), 0],
                                 text=[_man(a), *[_w(v) for v in e.values()], _man(z)], textposition="outside", cliponaxis=False,
                                 increasing=dict(marker_color=C_GOOD), decreasing=dict(marker_color=C_BAD), totals=dict(marker_color=C_MAIN),
                                 connector=dict(line=dict(color=C_LIGHT)), hovertemplate="%{x}<br>%{y:,.0f}원<extra></extra>"))
    return _layout(fig, 380, yaxis=dict(title="광고 후 이익(원)", tickformat=",.0f"))


def s5_bundle(b: Bundle, ch: str) -> Result:
    if ch == "로켓배송":
        return _none("S5", "로켓배송은 쿠팡이 SKU 단위로 사 가는 구조라 묶음별 수수료·물류비가 없어 비교하지 않습니다.")
    d = _pick(b, "P_옵션손익", ch)
    if d.empty:
        return _none("S5", "그로스·윙 묶음 옵션 판매가 없습니다. 로켓배송은 SKU 단위 매입이라 묶음 비교 대상이 아닙니다.")
    n = int(d["주수"].iloc[0])
    ok, bad, _ = coverage(b, ch, "sale", -(n - 1))
    d = d[d["계정"].isin(ok)] if ok else d
    g = d[d["원가연결률(%)"].fillna(0) >= COST_OK * 100].groupby(["key", "계정", "채널", "상품명", "구성수량"], as_index=False)[["판매량", "판매수량(낱개)", "순매출", "원가", "판매수수료", "물류비", "나눈비용", "공헌이익"]].sum()
    g = g[(g["판매량"] >= 3) & (g["순매출"] > 0) & (g["구성수량"] > 0)]
    g["건당"] = g["공헌이익"] / g["판매량"]
    g["낱개당"] = g["공헌이익"] / g["판매수량(낱개)"].replace(0, np.nan)
    g["판매가"] = g["순매출"] / g["판매량"]
    g["율"] = g["공헌이익"] / g["순매출"]
    for c in ("원가", "판매수수료", "물류비", "나눈비용"):
        g["건_" + c] = g[c] / g["판매량"]
    rows, fl = [], []
    for (k, ac, c), x in g.groupby(["key", "계정", "채널"]):
        if x["구성수량"].nunique() < 2:
            continue
        x = x.sort_values("구성수량")
        best = x.loc[x["건당"].idxmax()]
        main = x.loc[x["판매량"].idxmax()]
        prev = None
        for _, q in x.iterrows():
            v = ""
            if q["건당"] <= 0:
                v = "팔수록 손해"
            elif prev is not None and q["건당"] < prev["건당"]:
                v = f"{prev['구성수량']:.0f}개보다 덜 남음"
            elif q["구성수량"] == best["구성수량"]:
                v = "밀 묶음"
            rows.append((k, ac, c, q["상품명"], q["구성수량"], q["판매량"], q["판매가"], q["건당"], q["낱개당"], q["율"], v, q["판매량"] / x["판매량"].sum(), q["건_원가"], q["건_판매수수료"], q["건_물류비"], q["건_나눈비용"]))
            if prev is None or q["건당"] > prev["건당"]:
                prev = q
        gain = (best["건당"] - main["건당"]) * main["판매량"] * 0.2 / n if best["구성수량"] != main["구성수량"] and best["건당"] > 0 else 0
        fl.append((k, x["상품명"].iloc[0], best, main, gain, any(r[0] == k and r[1] == ac and r[2] == c and ("덜 남음" in r[10] or "손해" in r[10]) for r in rows)))
    if not rows:
        return _none("S5", f"최근 {n}주에 구성 수량이 다른 옵션이 2종류 이상(각 3건 이상) 팔린 상품이 없습니다.", _cau(bad))
    tbl = pd.DataFrame(rows, columns=["key", "계정", "채널", "상품명", "구성수량", "판매 건수", "건당 판매가", "건당 공헌이익", "낱개당 이익", "이익률", "판정", "판매 비중", "건당 원가", "건당 수수료", "건당 물류비", "건당 쿠폰·반품 등"])
    fl.sort(key=lambda z: -z[4])
    push = [z for z in fl if z[4] > 0]
    trap = tbl[tbl["판정"].str.contains("덜 남음|손해")]
    top = [z[0] for z in push][:6] or list(dict.fromkeys(tbl["key"]))[:6]
    order = {k: i for i, k in enumerate(top)}
    v = tbl[tbl["key"].isin(top)].assign(o=lambda z: z["key"].map(order)).sort_values(["o", "구성수량"])
    jc = [C_GOOD if j == "밀 묶음" else C_BAD if j else C_LIGHT for j in v["판정"]]
    pan = Panels([f"{_short(n1, 18)} {q:.0f}개" + (f" · {j}" if j else "") for n1, q, j in zip(v["상품명"], v["구성수량"], v["판정"])],
                 [panel_col("판매 비중", v["판매 비중"], [f"{_pct(z, 0)} ({q:,.0f}건)" for z, q in zip(v["판매 비중"], v["판매 건수"])], C_LIGHT),
                  panel_col("건당 판매가", v["건당 판매가"], [f"{z:,.0f}원" for z in v["건당 판매가"]], C_LIGHT),
                  panel_col("건당 물류비", v["건당 물류비"], [f"{z:,.0f}원" for z in v["건당 물류비"]], C_LIGHT),
                  panel_col("한 건 팔면 남는 돈", v["건당 공헌이익"], [f"{z:,.0f}원 ({_pct(w, 0)})" for z, w in zip(v["건당 공헌이익"], v["이익률"])], jc)],
                 [f"<b>{n1}</b><br>{q:.0f}개 묶음<br>원가 {c0:,.0f} · 수수료 {f0:,.0f} · 물류비 {l0:,.0f} · 쿠폰·반품 등 {e0:,.0f}" for n1, q, c0, f0, l0, e0 in
                  zip(v["상품명"], v["구성수량"], v["건당 원가"], v["건당 수수료"], v["건당 물류비"], v["건당 쿠폰·반품 등"])], "남는 돈 = 공헌이익(광고비 전). 초록 = 밀 묶음, 빨강 = 작은 묶음보다 덜 남거나 손해.")
    sm = []
    if push:
        z = push[0]
        sm.append(f"밀 묶음이 있는 상품 {len(push)}개. 1순위 {_n(z[1])}: {z[3]['구성수량']:.0f}개 {z[3]['건당']:,.0f}원 → {z[2]['구성수량']:.0f}개 {z[2]['건당']:,.0f}원")
    if len(trap):
        t = trap.iloc[0]
        sm.append(f"작은 묶음보다 덜 남거나 손해인 옵션 {len(trap)}개 (예: {_n(t['상품명'])} {t['구성수량']:.0f}개, 건당 {t['건당 공헌이익']:,.0f}원)")
    sm = sm or ["지금 가장 많이 팔리는 묶음이 가장 많이 남는 묶음입니다."]
    act = [f"{_n(z[1])}: {z[2]['구성수량']:.0f}개 묶음을 대표 옵션·광고 옵션으로 (주문 20%만 옮겨도 주 +{_man(z[4])})" for z in push[:2]]
    if len(trap):
        act.append(f"{_n(trap.iloc[0]['상품명'])} {trap.iloc[0]['구성수량']:.0f}개: 판매가 올리거나 쿠폰 축소 (배송비 구간 확인)")
    tbl = tbl[["판정", "상품명", "구성수량", "판매 건수", "판매 비중", "건당 판매가", "건당 원가", "건당 수수료", "건당 물류비", "건당 쿠폰·반품 등", "건당 공헌이익", "이익률", "낱개당 이익", "채널", "계정", "key"]]
    return _res("S5", f"묶음별 건당 이익 (최근 {n}주)", None, tbl.drop(columns="key"), sm, act,
                _cau(bad, "광고비는 옵션별로 정확히 나눌 수 없어 넣지 않았습니다. 쿠폰·반품 등은 옵션 매출 비율로 나눴습니다. 로켓배송은 대상이 아닙니다."),
                bars=([f"{_short(n1, 14)} {q:.0f}개" for n1, q in zip(v["상품명"], v["구성수량"])], list(v["건당 공헌이익"]), C_MAIN),
                marks={z[0]: {"묶음": f"{z[2]['구성수량']:.0f}개 묶음"} for z in push}, panels=pan, fmt={"이익률": "p1", "판매 비중": "p0"},
                pdf=["판정", "상품명", "구성수량", "판매 건수", "건당 판매가", "건당 물류비", "건당 공헌이익"])


# ---------- 트래픽 분석 ----------
def _traffic(b: Bundle, ch: str, key: str, lo: int):
    ok, bad, est = coverage(b, ch, "traffic", lo)
    if not ok:
        return None, _short_data(key, bad, "traffic"), bad, est
    d = _pick(b, "T_상품주차", ch)
    d = d[d["계정"].isin(ok)].copy()
    # 자료가 없는 채널의 주문이 섞이면 비율이 틀어진다: 장바구니가 있는 행·매출이 있는 행의 주문을 따로 센다
    cart = d["장바구니기준방문자"].fillna(0) > 0
    d["장바구니기준주문"] = d["주문"].where(cart, 0)
    d["장바구니"] = d["장바구니"].where(cart)
    d["매출기준주문"] = d["주문"].where(d["판매가매출"].fillna(0) > 0, 0)
    win = d["아이템위너(%)"].notna()
    d["위너기준조회"] = d["조회"].where(win, 0)
    d["위너조회"] = (d["아이템위너(%)"] / 100 * d["조회"]).where(win, 0)
    return d, None, bad, est & ok


def _bench(x: pd.DataFrame) -> pd.DataFrame:
    """상품마다 비교 기준(cvr_m·cart_m·pay_m·aov_m)을 붙인다.

    비싼 상품은 원래 전환율이 낮다. 그래서 같은 계정에서 주문당 결제액이 절반~2배인 상품 5개 이상의 중앙값과 비교하고,
    모자라면 가격이 가장 가까운 5개, 그것도 안 되면(판매가를 모름 등) 계정 전체 중앙값을 쓴다. (조회 100회 이상 상품만 기준에 넣음)"""
    x = x.copy()
    base = x[x["조회"] >= MIN_VIEWS]
    out = {}
    for a, z in x.groupby("acct"):
        q = base[base["acct"] == a]
        med = {f"{c}_m": q[c].median() for c in ("cvr", "cart", "pay", "aov")}
        for k, r in z.iterrows():
            o = dict(med, ref=f"계정 전체 {len(q)}개", peer=0)
            if pd.notna(r["aov"]) and r["aov"] > 0:
                c = q[(q["aov"] > 0) & (q.index != k)]
                p = c[(c["aov"] >= r["aov"] * PEER_LO) & (c["aov"] <= r["aov"] * PEER_HI)]
                name = f"비슷한 가격대 {len(p)}개"
                if len(p) < PEER_MIN:       # 아주 비싸거나 싼 상품: 가격이 가장 가까운 5개
                    p, name = c.loc[np.log(c["aov"] / r["aov"]).abs().sort_values().index[:PEER_MIN]], f"가격이 가장 가까운 {PEER_MIN}개"
                if len(p) >= PEER_MIN:
                    o.update({f"{c}_m": p[c].median() if p[c].notna().sum() >= PEER_MIN else np.nan for c in ("cvr", "cart", "pay")}, ref=name, peer=len(p))
            out[k] = o
    cols = ["cvr_m", "cart_m", "pay_m", "aov_m", "ref", "peer"]
    return x.join(pd.DataFrame.from_dict(out, orient="index", columns=cols) if out else pd.DataFrame(columns=cols, index=x.index))


def _tagg(d: pd.DataFrame, lo: int, hi: int) -> pd.DataFrame:
    x = _sum(d, lo, hi, [*T_NUM, "장바구니기준주문", "매출기준주문", "위너기준조회", "위너조회"])
    x["cvr"] = _safe(x["주문"], x["조회"])
    x["cart"] = _safe(x["장바구니"], x["장바구니기준방문자"])
    x["pay"] = _safe(x["장바구니기준주문"], x["장바구니"])
    x["aov"] = _safe(x["판매가매출"].where(x["판매가매출"] > 0), x["매출기준주문"])      # 판매 자료가 없는 상품은 0원이 아니라 빈칸
    x["win"] = _safe(x["위너조회"], x["위너기준조회"])
    x["ctr"] = _safe(x["광고클릭"], x["광고노출"])
    return x


STAGE_FIX = {"유입": "광고 노출·검색 순위·품절 여부 확인", "장바구니": "상세페이지 상단·가격·리뷰 점검 (담기 전에 이탈)", "결제": "쿠폰·배송비·도착 예정일·옵션 가격 확인 (담고도 안 삼)",
             "전환": "가격·리뷰·상세페이지 점검", "막힘 없음": ""}
NO_CART = "로켓배송은 쿠팡 비즈니스 인사이트에 장바구니 자료가 없어 '장바구니'와 '결제'를 나눌 수 없습니다. 대신 조회 → 주문 전환율로 판정하고, 광고 클릭률을 함께 보여 줍니다."


def _stage_fix(stage: str, win) -> str:
    t = STAGE_FIX.get(stage, "")
    if stage in ("장바구니", "결제", "전환") and pd.notna(win) and win < WIN_OK:
        return f"아이템위너 {win:.0%} → 가격부터 맞춰 위너 되찾기 · 그다음 {t}"
    return t


def t1_panels(x: pd.DataFrame, now: str, was: str) -> Panels:
    """상품 × (유입 · 장바구니 · 결제 · 전환). x = t1_stage가 만든 상품별 표."""
    has = x["cart"].notna().any()
    red = lambda k: [C_BAD if s == k else C_LIGHT for s in x["s"]]      # noqa: E731
    cols = [panel_col("① 유입 (조회)", x["조회"].fillna(0), [f"{v:,.0f}" + (f" ({v / p - 1:+.0%})" if e and pd.notna(p) and p > 0 else "") for v, p, e in zip(x["조회"].fillna(0), x["조회0"], x["cmp"])], red("유입"), x["조회0"].where(x["cmp"]))]
    if has:
        cols += [panel_col("② 장바구니율", x["cart"], [_pct(v) for v in x["cart"]], red("장바구니"), x["r_cart"]),
                 panel_col("③ 담은 뒤 결제율", x["pay"], [_pct(v, 0) for v in x["pay"]], red("결제"), x["r_pay"])]
    else:
        cols += [panel_col("광고 클릭률", x["ctr"], [_pct(v, 2) for v in x["ctr"]], C_LIGHT)]
    cols += [panel_col("구매 전환율", x["cvr"], [_pct(v, 2) for v in x["cvr"]], [C_BAD if s in ("전환", "장바구니", "결제") else C_LIGHT for s in x["s"]] if not has else red("전환"), x["r_cvr"]),
             panel_col("놓친 매출/주", x["imp"], [_man(v) if v >= 1 else "-" for v in x["imp"]], C_WARN)]
    return Panels([_short(n, 20) + ("" if s == "막힘 없음" else f" · {s}") for n, s in zip(x["상품명"], x["s"])], cols, [f"<b>{n}</b><br>{w}<br>기준: {r}" for n, w, r in zip(x["상품명"], x["why"], x["r_lbl"])],
                  f"막대 = {now}, 세로선 = 비교 기준(유입은 {was}, 비율은 {was} 또는 비슷한 가격대 상품의 중앙값). 빨강 = 막힌 단계. 막대가 세로선보다 짧을수록 많이 뒤처진 단계입니다.")


T1_MODES = ["막힌 상품", "유입 막힘", "장바구니 막힘", "결제 막힘", "전환 막힘", "조회 많은 상품"]


def t1_modes(x: pd.DataFrame) -> list[str]:
    return [m for m in T1_MODES if m == "조회 많은 상품" or (m == "막힌 상품" and (x["s"] != "막힘 없음").any()) or m.split(" ")[0] in set(x["s"])]


def t1_rows(x: pd.DataFrame, mode: str, n: int = 15) -> pd.DataFrame:
    if mode == "조회 많은 상품":
        return x.sort_values("조회", ascending=False).head(n)
    y = x[x["s"] != "막힘 없음"] if mode == "막힌 상품" else x[x["s"] == mode.split(" ")[0]]
    return y.sort_values("imp", ascending=False).head(n)


def weekly_funnel(b: Bundle, ch: str, d: pd.DataFrame) -> pd.DataFrame:
    """상품 하나 자세히 보기용: 상품 × 주 단계별 숫자. 자료가 빠지거나 추정인 주를 표시한다."""
    cols = ["방문자", "조회", "장바구니기준방문자", "장바구니", "장바구니기준주문", "주문", "광고노출", "광고클릭", "판매가매출", "매출기준주문", "위너조회", "위너기준조회"]
    w = d.groupby(["key", "계정", "상품명", "주차순번", "주차"], as_index=False)[cols].sum()
    c = b.sheets["자료상태"]
    c = c if ch == "전체" else c[c["채널"] == ch]
    est = {(a, int(i)) for a, i, e in zip(c["계정"], c["주차순번"], c["유입추정"].astype(str)) if e == "Y"}
    w["추정"] = [(a, int(i)) in est for a, i in zip(w["계정"], w["주차순번"])]
    w["장바구니율"], w["결제율"] = _safe(w["장바구니"], w["장바구니기준방문자"]), _safe(w["장바구니기준주문"], w["장바구니"])
    w["전환율"], w["클릭률"], w["위너"] = _safe(w["주문"], w["조회"]), _safe(w["광고클릭"], w["광고노출"]), _safe(w["위너조회"], w["위너기준조회"])
    return w.sort_values(["key", "주차순번"])


def item_fig(w: pd.DataFrame) -> go.Figure:
    """상품 하나의 주차별 유입 · 장바구니율 · 결제율 · 전환율."""
    has = w["장바구니율"].notna().any()
    ms = [("① 조회", "조회", "")] + ([("② 장바구니율", "장바구니율", "p1"), ("③ 담은 뒤 결제율", "결제율", "p0")] if has else [("광고 클릭률", "클릭률", "p2")]) + [("구매 전환율", "전환율", "p2")]
    fig = make_subplots(rows=1, cols=len(ms), horizontal_spacing=0.04, subplot_titles=[m[0] for m in ms])
    for i, (_, c, k) in enumerate(ms, 1):
        fig.add_bar(x=w["주차"].astype(str).str.replace(" ", "<br>"), y=w[c], text=[fmt_value(v, k) for v in w[c]], textposition="outside", cliponaxis=False, row=1, col=i, hovertemplate="%{x}<br>%{text}<extra></extra>",
                    marker=dict(color=[C_MAIN if j == len(w) - 1 else C_LIGHT for j in range(len(w))], pattern=dict(shape=["/" if e else "" for e in w["추정"]], fgcolor="#FFFFFF")))
        top = w[c].max()
        fig.update_yaxes(range=[0, (top if pd.notna(top) and top > 0 else 1) * 1.25], showticklabels=False, showgrid=False, row=1, col=i)
    _layout(fig, 250)
    fig.update_layout(margin=dict(l=5, r=5, t=40, b=40))
    fig.update_xaxes(showgrid=False, tickfont=dict(size=10), tickangle=0)
    return fig


def item_steps(q: pd.Series, now: str, was: str) -> pd.DataFrame:
    """상품 하나의 단계별 대조표: 그 전 · 최근 · 변화 · 기준 · 판정."""
    rows = [("① 조회", q["조회0"], q["조회"], np.nan, "", "유입")]
    if pd.notna(q["cart"]):
        rows += [("② 장바구니율", q["cart0"], q["cart"], q["cart_m"], "p1", "장바구니"), ("③ 담은 뒤 결제율", q["pay0"], q["pay"], q["pay_m"], "p0", "결제")]
    rows += [("구매 전환율", q["cvr0"], q["cvr"], q["cvr_m"], "p2", "전환"), ("주문당 결제액", q["aov0"], q["aov"], np.nan, "", "")]
    out = []
    for n, a, z, m, k, st in rows:
        d = z / a - 1 if pd.notna(a) and pd.notna(z) and a > 0 else np.nan
        out.append({"단계": n, was: fmt_value(a, k), now: fmt_value(z, k), "변화": fmt_value(d, "s0"), "비교 상품": fmt_value(m, k), "판정": "막힘" if st and st == q["s"] else ""})
    return pd.DataFrame(out)


EST_NOTE = "인사이트를 월 단위로 올린 주는 날짜로 나눈 추정값이라 주별 변화 판정에서 뺐습니다. 월~일 파일을 올리면 정확해집니다."


def t1_stage(b: Bundle, ch: str) -> Result:
    h = _half(b)
    d, f, bad, est = _traffic(b, ch, "T1", -(2 * h - 1))
    if f:
        return f
    m = _meta(d)
    r, p = _tagg(d, -(h - 1), 0), _tagg(d, -(2 * h - 1), -h)
    x = r.join(p[["조회", "장바구니", "주문", "cvr", "cart", "pay", "aov", "win"]], rsuffix="0", how="outer").join(m[["상품명", "계정", *ID_COLS]])
    x = _bench(x.rename(columns={"계정": "acct"}))
    x = x[(x["조회"].fillna(0) >= MIN_VIEWS) | (x["조회0"].fillna(0) >= MIN_VIEWS * 2)].copy()
    now, was = _span(b)
    if x.empty:
        return _none("T1", f"{now} 조회가 {MIN_VIEWS}회 이상인 상품이 없어 판정하지 않았습니다.", _cau(bad))
    rows = {}
    for k, q in x.iterrows():
        sure = q["acct"] not in est                                # 이전 자기 값과 비교할 수 있나
        own = sure and q["조회0"] >= MIN_VIEWS
        v1, v0 = q["조회"] if pd.notna(q["조회"]) else 0, q["조회0"] if pd.notna(q["조회0"]) else 0
        aov = next((z for z in (q["aov"], q["aov0"], q["aov_m"]) if pd.notna(z)), 0)
        c1 = q["cvr"]
        cand = []
        if sure and v0 >= MIN_VIEWS and v1 <= v0 * 0.75:
            base = q["cvr0"] if pd.notna(q["cvr0"]) else q["cvr_m"]
            cand.append(("유입", (v0 - v1) * (base or 0) * (aov or 0), f"조회 {v0:,.0f} → {v1:,.0f} ({v1 / v0 - 1:+.0%})"))
        use_own = bool(own and pd.notna(q["cvr0"]) and q["cvr0"] > 0)
        if use_own and not (pd.notna(c1) and c1 < q["cvr0"] * STEP) and pd.notna(q["cvr_m"]):   # 예전부터 낮았던 상품은 비슷한 상품과 한 번 더
            use_own = False
        rc0, rp0, ref = (q["cart0"], q["pay0"], q["cvr0"]) if use_own else (q["cart_m"], q["pay_m"], q["cvr_m"])
        lbl = was if use_own else q["ref"] + " 중앙값"
        if v1 >= MIN_VIEWS and pd.notna(c1) and pd.notna(ref) and ref > 0 and c1 < ref * STEP and wilson(q["주문"], v1)[1] < ref:
            rc = q["cart"] / rc0 if pd.notna(q["cart"]) and pd.notna(rc0) and rc0 > 0 else np.nan
            rp = q["pay"] / rp0 if pd.notna(q["pay"]) and pd.notna(rp0) and rp0 > 0 else np.nan
            if pd.notna(rc) and pd.notna(rp):
                s = "장바구니" if rc <= rp else "결제"
                det = f" · 장바구니율 {_pct(q['cart'])} (기준 {_pct(rc0)}) · 담은 뒤 결제율 {_pct(q['pay'], 0)} (기준 {_pct(rp0, 0)})"
            else:
                s, det = "전환", ""
            cand.append((s, (ref - c1) * v1 * (aov or 0), f"전환율 {_pct(c1, 2)} ({lbl} {_pct(ref, 2)}){det}"))
        cand.sort(key=lambda z: -z[1])
        rows[k] = (*(cand[0] if cand else ("막힘 없음", 0.0, f"조회 {v1:,.0f} · 전환율 {_pct(c1, 2)}")), rc0, rp0, ref, lbl)
    for i, c in enumerate(("s", "imp", "why", "r_cart", "r_pay", "r_cvr", "r_lbl")):
        x[c] = [rows[k][i] for k in x.index]
    x["imp"], x["cmp"] = x["imp"] / h, ~x["acct"].isin(est)
    x["fix"] = [_stage_fix(s, w) for s, w in zip(x["s"], x["win"])]
    y = x.sort_values(["imp", "조회"], ascending=False)
    blk = y[y["s"] != "막힘 없음"]
    cnt = x["s"].value_counts()
    has = x["cart"].notna()
    chg = (_safe(y["조회"], y["조회0"]) - 1).where(y["cmp"])
    tbl = {"막힌 단계": y["s"], "상품명": y["상품명"], "할 일": y["fix"], "놓친 매출/주(추정)": y["imp"], f"조회({was})": y["조회0"], f"조회({now})": y["조회"], "조회 변화": chg}
    if has.any():
        tbl |= {"장바구니 담은 수": y["장바구니"].where(y["cart"].notna()), "장바구니율": y["cart"], "장바구니율 기준": y["r_cart"], "담은 뒤 결제율": y["pay"], "결제율 기준": y["r_pay"]}
    tbl |= {"주문": y["주문"], "구매 전환율": y["cvr"], "전환율 기준": y["r_cvr"], "비교 기준": y["r_lbl"], "주문당 결제액": y["aov"], "광고 클릭": y["광고클릭"], "광고 클릭률": y["ctr"]}
    if y["win"].notna().any():
        tbl["아이템위너"] = y["win"]
    tbl |= {"근거": y["why"], "계정": y["acct"], "ID": _idcol(y, y.index)}
    tbl = pd.DataFrame(tbl).reset_index(drop=True)
    fmt = {"조회 변화": "s0", "장바구니율": "p1", "장바구니율 기준": "p1", "담은 뒤 결제율": "p0", "결제율 기준": "p0", "구매 전환율": "p2", "전환율 기준": "p2", "광고 클릭률": "p2", "아이템위너": "p0"}
    st = list(y["s"])
    hl = {c: [i for i, z in enumerate(st) if z == k] for c, k in ((f"조회({now})", "유입"), ("장바구니율", "장바구니"), ("담은 뒤 결제율", "결제"), ("구매 전환율", "전환")) if c in tbl}
    marks = {k: {"막힌단계": s, "근거": w, "막힘할일": z} for k, s, w, z in zip(x.index, x["s"], x["why"], x["fix"])}
    nos = int((x["s"] != "막힘 없음").mul(x["aov"].isna() & x["aov0"].isna()).sum())
    cau = _cau(bad, f"막힌 상품 중 {nos}개는 판매 자료가 연결되지 않아 놓친 매출을 계정 중앙값 주문당 결제액으로 계산했습니다." if nos else "", NO_CART if not has.any() else (f"{int((~has).sum())}개 상품은 장바구니 자료가 없어(로켓배송 등) 전환율로만 판정했습니다." if (~has).any() else ""), EST_NOTE if est else "",
               "놓친 매출은 기준 수준이었다면 났을 매출로 계산한 추정치입니다. 담은 뒤 결제율은 바로구매 주문도 들어가 100%를 넘을 수 있습니다." if has.any() else "놓친 매출은 기준 수준이었다면 났을 매출로 계산한 추정치입니다.")
    data = x.drop(columns=[c for c in ID_COLS if c in x])
    mode = t1_modes(data)[0]
    v = t1_rows(data, mode, 12)
    if len(blk):
        top = blk.iloc[0]
        sm = ["막힌 단계: " + " · ".join(f"{k} {cnt[k]}개" for k in ("유입", "장바구니", "결제", "전환") if cnt.get(k)) + f" (판정한 {len(x)}개 중)", f"가장 큰 손실: {_n(top['상품명'])} — {top['s']}, {top['why']}"]
        act = [f"{_n(q['상품명'])}: {q['fix']}" for _, q in blk.head(3).iterrows()]
    else:
        sm, act = [f"막힌 상품이 없습니다 (판정한 상품 {len(x)}개)."], []
    res = _res("T1", f"상품별 유입 · 장바구니 · 결제 ({now})", None, tbl, sm, act, cau, bars=([_short(n, 18) for n in v["상품명"]], list(v["imp"]), C_MAIN), marks=marks, fmt=fmt, hl=hl, panels=t1_panels(v, now, was),
               pdf=["막힌 단계", "상품명", "할 일", f"조회({now})", *(["장바구니율", "담은 뒤 결제율"] if has.any() else ["광고 클릭률"]), "구매 전환율", "놓친 매출/주(추정)"])
    res.stage, res.weekly, res.span = data, weekly_funnel(b, ch, d[d["key"].isin(x.index)]), (now, was)
    return res


def _recent(b: Bundle) -> int:
    return min(4, b.n)


def t2_hero(b: Bundle, ch: str) -> Result:
    n = _recent(b)
    d, f, bad, est = _traffic(b, ch, "T2", -(n - 1))
    if f:
        return f
    x = _bench(_tagg(d, -(n - 1), 0).join(_meta(d)).rename(columns={"계정": "acct"}))
    vm = x[x["조회"] > 0].groupby("acct")["조회"].quantile(0.8).rename("vq")
    x = x.join(vm, on="acct")
    x["lo"] = [wilson(o, v)[0] for o, v in zip(x["주문"], x["조회"])]
    x["mg"] = _safe(x["광고후이익"], x["순매출"]).where(x["ok"].fillna(0) >= COST_OK)
    base = x[(x["조회"] >= 50) & (x["주문"] >= 5) & (x["조회"] < x["vq"]) & (x["lo"] > x["cvr_m"])]
    nosale = base[~(base["판매가매출"] > 0)]
    y = base[(base["판매가매출"] > 0) & (base["mg"].fillna(0.05) >= 0.03)].copy()
    cau = _cau(bad, "전환율의 80% 신뢰 구간 아래쪽도 비교 기준(비슷한 가격대 상품의 중앙값)보다 높은 상품만 골라, 조회가 적어 우연히 높게 나온 상품을 뺐습니다.",
               f"인사이트에는 주문이 있는데 판매 자료가 연결되지 않은 {len(nosale)}개는 이익을 알 수 없어 뺐습니다." if len(nosale) else "",
               "" if n >= 4 else f"{n}주 자료뿐이라 4주 이상 파일로 한 번 더 확인하세요.")
    if y.empty:
        thin = len(base) - len(nosale)
        more = f" 전환율은 높지만 광고 후 이익률이 3%보다 낮은 상품이 {thin}개 있습니다." if thin else ""
        return _none("T2", f"조건(주문 5건 이상 · 전환율이 비슷한 가격대 상품보다 확실히 높음 · 이익률 3% 이상)에 맞는 후보가 없습니다.{more}", cau)
    y["gain"] = y["조회"] * 0.5 / n * y["cvr"] * y["aov"]
    y["gp"] = y["gain"] * _safe(y["공헌이익"], y["판매가매출"]).where(y["ok"].fillna(0) >= COST_OK)
    y["ads"] = _safe(y["광고클릭"], y["방문자"]).clip(upper=1)
    y = y.sort_values("gain", ascending=False)
    has = y["cart"].notna().any()
    tbl = {"상품명": y["상품명"], "조회 +50%면 매출/주": y["gain"], "그때 공헌이익/주(추가 광고비 전)": y["gp"], "조회": y["조회"], "주문": y["주문"], "구매 전환율": y["cvr"], "전환율 기준": y["cvr_m"], "기준 대비": _safe(y["cvr"], y["cvr_m"])}
    if has:
        tbl |= {"장바구니 담은 수": y["장바구니"].where(y["cart"].notna()), "장바구니율": y["cart"], "장바구니율 기준": y["cart_m"], "담은 뒤 결제율": y["pay"], "결제율 기준": y["pay_m"]}
    tbl |= {"비교 기준": y["ref"], "주문당 결제액": y["aov"], "광고 후 이익률": y["mg"], "광고 클릭 비중": y["ads"], "4주 매출": y["판매가매출"], "계정": y["acct"], "ID": _idcol(y, y.index)}
    tbl = pd.DataFrame(tbl).rename(columns={"4주 매출": f"{n}주 매출"}).reset_index(drop=True)
    v = y.head(12)
    cols = [panel_col("조회 (아직 적음)", v["조회"], [f"{z:,.0f}" for z in v["조회"]], C_LIGHT)]
    if has:
        cols += [panel_col("장바구니율", v["cart"], [_pct(z) for z in v["cart"]], C_LIGHT, v["cart_m"]), panel_col("담은 뒤 결제율", v["pay"], [_pct(z, 0) for z in v["pay"]], C_LIGHT, v["pay_m"])]
    cols += [panel_col("구매 전환율", v["cvr"], [f"{_pct(c, 2)} ({c / m:.1f}배)" for c, m in zip(v["cvr"], v["cvr_m"])], C_GOOD, v["cvr_m"]),
             panel_col("광고 후 이익률", v["mg"], [_pct(z, 0) for z in v["mg"]], C_LIGHT),
             panel_col("조회 +50%면 매출/주", v["gain"], [f"+{_man(z)}" for z in v["gain"]], C_GOOD)]
    t = y.iloc[0]
    return _res("T2", f"히어로 후보 (최근 {n}주)", None, tbl,
                [f"유입만 늘리면 클 가능성이 높은 상품 {len(y)}개", f"1순위 {_n(t['상품명'])}: 전환율 {_pct(t['cvr'], 2)} ({t['ref']} 중앙값의 {t['cvr'] / t['cvr_m']:.1f}배), 조회 {t['조회']:,.0f}회뿐"],
                [f"{_n(z)}: 단독 캠페인으로 2주 유입 테스트 → 조회 +50%·전환율 유지되면 예산 증액" for z in y["상품명"].head(3)], cau,
                bars=([_short(z, 18) for z in v["상품명"]], list(v["gain"]), C_GOOD), marks={k: {"후보": True} for k in y.index},
                panels=Panels([_short(z, 20) for z in v["상품명"]], cols, [f"<b>{a}</b><br>주문 {o:,.0f}건<br>기준: {r}" for a, o, r in zip(v["상품명"], v["주문"], v["ref"])], "세로선 = 비슷한 가격대 상품의 중앙값. 전환율 막대가 세로선을 넘을수록 유입을 늘릴 가치가 큽니다."),
                fmt={"구매 전환율": "p2", "전환율 기준": "p2", "기준 대비": "x1", "장바구니율": "p1", "장바구니율 기준": "p1", "담은 뒤 결제율": "p0", "결제율 기준": "p0", "광고 후 이익률": "p1", "광고 클릭 비중": "p0"},
                pdf=["상품명", "조회", "주문", "구매 전환율", "전환율 기준", "광고 후 이익률", "조회 +50%면 매출/주"])


def t3_leak(b: Bundle, ch: str, stage: dict | None = None) -> Result:
    """stage: T1이 정한 상품별 막힌 단계. 있으면 그대로 따라 두 질문의 할 일이 엇갈리지 않게 한다."""
    n = _recent(b)
    d, f, bad, est = _traffic(b, ch, "T3", -(n - 1))
    if f:
        return f
    x = _bench(_tagg(d, -(n - 1), 0).join(_meta(d)).rename(columns={"계정": "acct"}))
    q75 = x[x["조회"] > 0].groupby("acct")["조회"].quantile(0.75).rename("vq")
    x = x.join(q75, on="acct")
    x["hi"] = [wilson(o, v)[1] for o, v in zip(x["주문"], x["조회"])]
    y = x[(x["조회"] >= np.maximum(x["vq"], MIN_VIEWS)) & (x["hi"] < x["cvr_m"]) & (x["cvr"] <= x["cvr_m"] * 0.7)].copy()
    has = x["cart"].notna().any()
    cau = _cau(bad, "비싼 상품은 원래 전환율이 낮아, 주문당 결제액이 절반~2배인 같은 계정 상품의 중앙값과 비교했습니다 (5개보다 적으면 가격이 가장 가까운 5개, 판매가를 모르면 계정 전체).", "" if has else NO_CART)
    if y.empty:
        return _none("T3", "조회 상위 25% 상품 중 전환율이 비슷한 가격대 상품보다 확실히 낮은 상품은 없습니다.", cau)
    y["aov2"] = y["aov"].fillna(y["aov_m"]).fillna(0)
    y["loss"] = (y["cvr_m"] - y["cvr"]) * y["조회"] * y["aov2"] / n
    y["ad"] = _safe(y["광고클릭"], y["방문자"]).clip(upper=1)
    y = y.sort_values("loss", ascending=False)

    def where(k, q):
        st = (stage or {}).get(k)
        if st not in ("장바구니", "결제"):
            rc = q["cart"] / q["cart_m"] if pd.notna(q["cart"]) and pd.notna(q["cart_m"]) and q["cart_m"] > 0 else np.nan
            rp = q["pay"] / q["pay_m"] if pd.notna(q["pay"]) and pd.notna(q["pay_m"]) and q["pay_m"] > 0 else np.nan
            st = "" if pd.isna(rc) or pd.isna(rp) else "장바구니" if rc <= rp else "결제"
        return ("광고 증액 멈추고 " if pd.notna(q["ad"]) and q["ad"] >= 0.1 else "") + _stage_fix(st or "전환", q["win"]), st or "전환"
    wh = [where(k, q) for k, q in y.iterrows()]
    y["fix"], y["st"] = [z[0] for z in wh], [z[1] for z in wh]
    tbl = {"새는 단계": y["st"], "상품명": y["상품명"], "할 일": y["fix"], "놓친 매출/주(추정)": y["loss"], "조회": y["조회"]}
    if has:
        tbl |= {"장바구니 담은 수": y["장바구니"].where(y["cart"].notna()), "장바구니율": y["cart"], "장바구니율 기준": y["cart_m"], "담은 뒤 결제율": y["pay"], "결제율 기준": y["pay_m"]}
    tbl |= {"주문": y["주문"], "구매 전환율": y["cvr"], "전환율 기준": y["cvr_m"], "비교 기준": y["ref"], "주문당 결제액": y["aov"], "광고 클릭 비중": y["ad"]}
    if y["win"].notna().any():
        tbl["아이템위너"] = y["win"]
    tbl = pd.DataFrame(tbl | {"계정": y["acct"], "ID": _idcol(y, y.index)}).reset_index(drop=True)
    st1 = list(y["st"])
    v = y.head(12)
    red = lambda k: [C_BAD if z == k else C_LIGHT for z in v["st"]]      # noqa: E731
    cols = [panel_col("조회", v["조회"], [f"{z:,.0f}" for z in v["조회"]], C_LIGHT)]
    if has:
        cols += [panel_col("장바구니율", v["cart"], [_pct(z) for z in v["cart"]], red("장바구니"), v["cart_m"]), panel_col("담은 뒤 결제율", v["pay"], [_pct(z, 0) for z in v["pay"]], red("결제"), v["pay_m"])]
    cols += [panel_col("구매 전환율", v["cvr"], [_pct(z, 2) for z in v["cvr"]], C_BAD if not has else red("전환"), v["cvr_m"]),
             panel_col("광고 클릭 비중", v["ad"], [_pct(z, 0) for z in v["ad"]], C_LIGHT), panel_col("놓친 매출/주", v["loss"], [_man(z) for z in v["loss"]], C_WARN)]
    pan = Panels([_short(z, 20) + (f" · {q}" if has else "") for z, q in zip(v["상품명"], v["st"])], cols, [f"<b>{a}</b><br>주문당 결제액 {_man(c)}<br>기준: {r}" for a, c, r in zip(v["상품명"], v["aov"], v["ref"])],
                 "세로선 = 비슷한 가격대 상품의 중앙값. 빨강 = 가장 많이 뒤처진 단계.")
    return _res("T3", f"유입 대비 안 팔리는 상품 (최근 {n}주)", None, tbl,
                [f"조회는 상위 25%인데 전환율이 낮은 상품 {len(y)}개, 놓친 매출 합계 주 {_man(y['loss'].sum())} (추정)",
                 f"1순위 {_n(y.iloc[0]['상품명'])}: 조회 {y.iloc[0]['조회']:,.0f}회, 전환율 {_pct(y.iloc[0]['cvr'], 2)} ({y.iloc[0]['ref']} 중앙값 {_pct(y.iloc[0]['cvr_m'], 2)})"],
                [f"{_n(a)}: {c}" for a, c in zip(y["상품명"].head(3), y["fix"])], cau,
                bars=([_short(z, 18) for z in v["상품명"]], list(v["loss"]), C_BAD), marks={k: {"누수": f} for k, f in zip(y.index, y["fix"])}, panels=pan,
                hl={c: [i for i, z in enumerate(st1) if z == k] for c, k in (("장바구니율", "장바구니"), ("담은 뒤 결제율", "결제"), ("구매 전환율", "전환")) if c in tbl},
                fmt={"장바구니율": "p1", "장바구니율 기준": "p1", "담은 뒤 결제율": "p0", "결제율 기준": "p0", "구매 전환율": "p2", "전환율 기준": "p2", "광고 클릭 비중": "p0", "아이템위너": "p0"},
                pdf=["새는 단계", "상품명", "할 일", "조회", *(["장바구니율", "담은 뒤 결제율"] if has else []), "구매 전환율", "전환율 기준", "놓친 매출/주(추정)"])


def t4_streak(b: Bundle, ch: str) -> Result:
    d, f, bad, est = _traffic(b, ch, "T4", -min(b.n - 1, 2))
    if f:
        return f
    if b.n < 3:
        return _fail("T4", QUESTIONS["T4"], "연속 하락을 보려면 3주 이상이 필요합니다. 4주나 8주로 다시 받아 주세요.")
    c = b.sheets["자료상태"]
    # 온전하고 추정이 아닌 주만 이어 본다
    good = {(a, int(i)) for a, i, t, e in zip(c["계정"], c["주차순번"], c["유입자료"].astype(str), c["유입추정"].astype(str)) if t == "Y" and e != "Y"}
    accts = {a for a in d["계정"].unique() if all((a, -i) in good for i in range(3))}
    if not accts:
        return _fail("T4", QUESTIONS["T4"], "최근 3주 중 추정 주가 있어 연속 하락을 판정하지 않았습니다. 월 단위 대신 월~일 한 주씩 받은 비즈니스 인사이트를 올려 주세요.")
    d = d[d["계정"].isin(accts)]
    m = _meta(d)
    w = d.groupby(["key", "주차순번"])[["방문자", "조회", "주문", "판매가매출", "장바구니", "장바구니기준방문자", "광고클릭", "위너조회", "위너기준조회"]].sum()
    rows = []
    for k in d["key"].unique():
        a = m.loc[k, "계정"]
        s = w.loc[k]
        idx = []
        for i in range(b.n):
            if (a, -i) not in good:
                break
            idx.append(-i)
        vis = [float(s["방문자"].get(i, 0) or 0) for i in idx]
        nb = [float(s["판매가매출"].get(i, 0) or 0) for i in idx]
        cv = [float(s["주문"].get(i, 0) or 0) / s["조회"].get(i) if s["조회"].get(i, 0) and s["조회"].get(i) >= 50 else np.nan for i in idx]

        def st(z):
            q = 0
            for i in range(len(z) - 1):
                if pd.notna(z[i]) and pd.notna(z[i + 1]) and z[i] < z[i + 1]:
                    q += 1
                else:
                    break
            return q
        sv, sc = st(vis), st(cv)
        dv = vis[0] / vis[sv] - 1 if sv and vis[sv] else 0
        dc = cv[0] / cv[sc] - 1 if sc and cv[sc] else 0
        hv, hc = sv >= 2 and dv <= -0.15 and vis[sv] >= 50, sc >= 2 and dc <= -0.15
        if not (hv or hc):
            continue
        n = max(sv if hv else 0, sc if hc else 0)
        v = "방문자·전환율" if hv and hc else "방문자" if hv else "전환율"
        why = " · ".join(q for q in (f"방문자 {sv}주 연속 {vis[sv]:,.0f} → {vis[0]:,.0f}" if hv else "", f"전환율 {sc}주 연속 {_pct(cv[sc], 2)} → {_pct(cv[0], 2)}" if hc else "") if q)
        g = lambda c, i, s=s: float(s[c].get(i, 0) or 0)      # noqa: E731
        rt = lambda x, y, i: g(x, i) / g(y, i) if g(y, i) else np.nan      # noqa: E731
        rows.append((k, m.loc[k, "상품명"], v, n, why, nb[0] - nb[n], nb[0], a, vis[::-1], vis[n], vis[0], cv[n], cv[0], rt("장바구니", "장바구니기준방문자", -n), rt("장바구니", "장바구니기준방문자", 0), g("광고클릭", -n), g("광고클릭", 0),
                     rt("위너조회", "위너기준조회", -n), rt("위너조회", "위너기준조회", 0), nb[n], _ids(m.loc[k]), cv[::-1]))
    cau = _cau(bad, EST_NOTE if est else "", "2주 이상 연속으로 줄고 합계 15% 이상 빠진 상품만 표시합니다.")
    if not rows:
        return _none("T4", "2주 이상 연속으로 떨어진 상품이 없습니다.", cau)
    fix = {"방문자": "검색 순위·광고 노출·품절 확인", "전환율": "경쟁 가격·리뷰·쿠폰 종료 여부 확인", "방문자·전환율": "가장 먼저 점검: 품절·아이템위너·경쟁 상품 가격"}
    t = pd.DataFrame(rows, columns=["key", "상품명", "떨어진 지표", "연속(주)", "근거", "매출 변화/주", "이번 주 매출", "계정", "방문자 추세", "v0", "v1", "c0", "c1", "k0", "k1", "a0", "a1", "w0", "w1", "nb0", "ID", "cvs"]).sort_values("매출 변화/주")

    def todo(q):
        out = []
        if pd.notna(q["w1"]) and pd.notna(q["w0"]) and q["w1"] <= q["w0"] - 0.05:
            out.append(f"아이템위너 {q['w0']:.0%} → {q['w1']:.0%}: 가격부터 확인")
        if "방문자" in q["떨어진 지표"] and q["a0"] >= 10 and q["a1"] <= q["a0"] * 0.7:
            out.append(f"광고 클릭 {q['a0']:,.0f} → {q['a1']:,.0f}: 예산 소진·목표 ROAS 확인")
        return " · ".join(out) or fix[q["떨어진 지표"]]
    t["할 일"] = t.apply(todo, axis=1)
    v = t.head(12)
    has = t["k1"].notna().any()
    cols = [panel_col("방문자", v["v1"], [f"{a:,.0f} → {c:,.0f}" for a, c in zip(v["v0"], v["v1"])], [C_BAD if "방문자" in z else C_LIGHT for z in v["떨어진 지표"]], v["v0"])]
    if has:
        cols.append(panel_col("장바구니율", v["k1"], [f"{_pct(a)} → {_pct(c)}" for a, c in zip(v["k0"], v["k1"])], C_LIGHT, v["k0"]))
    cols += [panel_col("구매 전환율", v["c1"], [f"{_pct(a)} → {_pct(c)}" for a, c in zip(v["c0"], v["c1"])], [C_BAD if "전환율" in z else C_LIGHT for z in v["떨어진 지표"]], v["c0"]),
             panel_col("광고 클릭", v["a1"], [f"{a:,.0f} → {c:,.0f}" for a, c in zip(v["a0"], v["a1"])], C_LIGHT, v["a0"]),
             panel_col("매출 변화/주", v["매출 변화/주"], [_w(z) for z in v["매출 변화/주"]], [C_BAD if z < 0 else C_GOOD for z in v["매출 변화/주"]])]
    pan = Panels([f"{_short(z, 20)} · {q}주째" for z, q in zip(v["상품명"], v["연속(주)"])], cols, [f"<b>{a}</b><br>{c}" for a, c in zip(v["상품명"], v["근거"])], "막대 = 기준 주, 세로선 = 떨어지기 시작하기 전 주. 빨강 = 연속으로 떨어진 지표.")
    out = {"떨어진 지표": t["떨어진 지표"], "상품명": t["상품명"], "할 일": t["할 일"], "연속(주)": t["연속(주)"], "매출 변화/주": t["매출 변화/주"], "매출(하락 전 주)": t["nb0"], "매출(기준 주)": t["이번 주 매출"], "방문자(하락 전 주)": t["v0"], "방문자(기준 주)": t["v1"]}
    if has:
        out |= {"장바구니율(하락 전 주)": t["k0"], "장바구니율(기준 주)": t["k1"]}
    out |= {"전환율(하락 전 주)": t["c0"], "전환율(기준 주)": t["c1"], "광고 클릭(하락 전 주)": t["a0"], "광고 클릭(기준 주)": t["a1"]}
    if t["w1"].notna().any():
        out |= {"위너(하락 전 주)": t["w0"], "위너(기준 주)": t["w1"]}
    out = pd.DataFrame(out | {"방문자 추세": t["방문자 추세"].map(lambda z: " → ".join(f"{a:,.0f}" for a in z)), "전환율 추세": t["cvs"].map(lambda z: " → ".join(_pct(a) for a in z)), "계정": t["계정"], "ID": t["ID"]}).reset_index(drop=True)
    return _res("T4", "연속 하락 상품", None, out,
                [f"2주 이상 연속 하락 {len(t)}개, 매출 변화 합계 주 {_w(t['매출 변화/주'].sum())}", f"가장 급한 상품: {_n(t.iloc[0]['상품명'])} — {t.iloc[0]['근거']}"],
                [f"{_n(q['상품명'])}: {q['할 일']}" for _, q in t.head(3).iterrows()], cau,
                bars=([_short(z, 18) for z in v["상품명"]], list(v["매출 변화/주"]), C_BAD), marks={k: {"연속하락": n} for k, n in zip(t["key"], t["연속(주)"])}, panels=pan,
                fmt={"장바구니율(하락 전 주)": "p1", "장바구니율(기준 주)": "p1", "전환율(하락 전 주)": "p2", "전환율(기준 주)": "p2", "위너(하락 전 주)": "p0", "위너(기준 주)": "p0"},
                pdf=["떨어진 지표", "상품명", "할 일", "연속(주)", "방문자(하락 전 주)", "방문자(기준 주)", "매출 변화/주"])


def t5_action(b: Bundle, ch: str) -> Result:
    d = _pick(b, "T_조치", "전체")
    if d.empty:
        return _none("T5", "최근 90일에 상품을 지정해 실행한 조치가 없습니다. 운영 성과 관리 '조치 일지'에 상품과 실행일을 적으면 여기서 효과를 확인합니다.")
    d["r"] = _safe(d["후 매출/일"], d["전 매출/일"]) - 1
    d["c"] = _safe(d["대조 후 매출/일"], d["대조 전 매출/일"]) - 1
    d["net"] = (1 + d["r"]) / (1 + d["c"]).replace(0, np.nan) - 1
    d["dp"] = d["후 광고후이익/일"] - d["전 광고후이익/일"]

    def judge(q):
        if q["후 일수"] < 7:
            return "관찰 중"
        if pd.isna(q["net"]):
            return "비교 불가"
        if q["net"] >= 0.15 and q["dp"] >= 0:
            return "유지·확대"
        if q["net"] <= -0.15 and q["dp"] < 0:
            return "되돌리기 검토"
        if q["net"] >= 0.15:
            return "매출만 증가"
        return "뚜렷하지 않음"
    d["v"] = d.apply(judge, axis=1)
    todo = {"유지·확대": "유지하고 비슷한 상품에 적용", "되돌리기 검토": "이전 상태로 되돌리고 2주 재확인", "매출만 증가": "이익이 준 이유(할인·광고비) 확인", "뚜렷하지 않음": "1~2주 더 관찰",
            "관찰 중": "7일이 지난 뒤 판단", "비교 불가": "조치 전 판매가 없어 비교할 수 없음"}
    o = {k: i for i, k in enumerate(todo)}
    d = d.sort_values(["v", "net"], key=lambda s: s.map(o) if s.name == "v" else -s.fillna(-9))
    has = d["후 일수"].fillna(0) > 0
    pc = lambda c: (d[c] / 100).where(has) if c.startswith("후") else d[c] / 100      # noqa: E731
    tbl = pd.DataFrame({"판정": d["v"], "상품명": d["상품명"], "조치": d["유형"].fillna("") + d["변경 후"].fillna("").map(lambda z: f": {z}" if z else ""), "할 일": d["v"].map(todo), "시작일": d["시작일"].astype(str), "후 일수": d["후 일수"],
                        "순효과": d["net"], "매출 변화": d["r"], "같은 기간 다른 상품": d["c"], "이익 변화/일": d["dp"], "매출/일(전)": d["전 매출/일"], "매출/일(후)": d["후 매출/일"], "광고 후 이익/일(전)": d["전 광고후이익/일"], "광고 후 이익/일(후)": d["후 광고후이익/일"],
                        "방문자/일(전)": d["전 방문자/일"], "방문자/일(후)": d["후 방문자/일"], "전환율(전)": pc("전 전환율(%)"), "전환율(후)": pc("후 전환율(%)"), "광고비/일(전)": d["전 광고비/일"], "광고비/일(후)": d["후 광고비/일"],
                        "겹친 조치": d["겹친 조치"], "계정": d["계정"].fillna(""), "ID": [_ids(q) for _, q in d.iterrows()]}).reset_index(drop=True)
    v = d[d["net"].notna() & (d["후 일수"] >= 7)].head(12)
    pan = Panels([f"{_short(a, 16)} · {t}" for a, t in zip(v["상품명"], v["유형"].fillna(""))],
                 [panel_col("매출 변화", v["r"], [fmt_value(z, "s0") for z in v["r"]], C_LIGHT, v["c"]),
                  panel_col("순효과", v["net"], [f"{z:+.0%} · {k}" for z, k in zip(v["net"], v["v"])], [C_GOOD if z >= 0.15 else C_BAD if z <= -0.15 else C_LIGHT for z in v["net"]]),
                  panel_col("광고 후 이익 변화/일", v["dp"], [_w(z) for z in v["dp"]], [C_GOOD if z >= 0 else C_BAD for z in v["dp"].fillna(0)]),
                  panel_col("방문자/일", v["후 방문자/일"], [f"{a:,.0f} → {c:,.0f}" if pd.notna(a) and pd.notna(c) else "-" for a, c in zip(v["전 방문자/일"], v["후 방문자/일"])], C_LIGHT, v["전 방문자/일"])],
                 [f"<b>{a}</b><br>매출 {_pct(r, 0)} · 다른 상품 {_pct(c, 0)}" for a, r, c in zip(v["상품명"], v["r"], v["c"])], "매출 변화의 세로선 = 같은 기간 조치 없는 다른 상품의 변화, 방문자의 세로선 = 조치 전.") if len(v) else None
    cnt = d["v"].value_counts()
    good, badv = d[d["v"] == "유지·확대"], d[d["v"] == "되돌리기 검토"]
    act = [f"{_n(a)} '{t}': {todo['유지·확대']}" for a, t in zip(good["상품명"].head(2), good["유형"])] + [f"{_n(a)} '{t}': {todo['되돌리기 검토']}" for a, t in zip(badv["상품명"].head(2), badv["유형"])]
    ov = int((d["겹친 조치"].fillna(0) > 0).sum())
    return _res("T5", "조치 전후 효과", None, tbl, [f"조치 {len(d)}건: " + " · ".join(f"{k} {cnt[k]}" for k in todo if cnt.get(k))], act,
                " ".join(q for q in ("순효과 = 조치 상품의 매출 변화에서 같은 계정의 조치 없는 상품 흐름을 뺀 값입니다. 인과를 증명하는 실험은 아닙니다.",
                                     f"다른 조치와 기간이 겹친 {ov}건은 어느 조치의 효과인지 나눌 수 없습니다." if ov else "", "계정 전체 기준이라 채널 선택과 상관없이 보여 줍니다.") if q),
                bars=([_short(a, 18) for a in v["상품명"]], list(v["net"] * 100), C_GOOD) if len(v) else None, panels=pan,
                fmt={"순효과": "s0", "매출 변화": "s0", "같은 기간 다른 상품": "s0", "전환율(전)": "p2", "전환율(후)": "p2"}, pdf=["판정", "상품명", "조치", "할 일", "시작일", "순효과", "이익 변화/일"])


# ---------- 광고 점검 ----------
def fair_profit(d: pd.DataFrame) -> pd.DataFrame:
    """광고 이익의 한쪽 쏠림을 바로잡는다.

    운영 성과 관리는 전환이 없는 줄의 광고비는 손해로 넣고, 전환이 있어도 원가·매출을 모르는 줄은 손익에서 뺀다(손익미확인광고비).
    그대로 쓰면 원가가 덜 연결된 상품은 잘 팔려도 손해로 보인다. 그래서 그런 상품은
      - 공헌이익률을 알면: 전환매출 × 공헌이익률 − 광고비로 다시 계산
      - 모르면: 광고 이익을 빈칸으로 두고 '원가·매출 없음'으로 분류한다."""
    d = d.copy()
    cv, sp, p, be = d["전환매출"].fillna(0), d["광고비"].fillna(0), d["광고이익"], d["손익분기ROAS(%)"]
    if "손익미확인광고비" in d:
        gap = (d["손익미확인광고비"].fillna(0) > 0) & (cv > 0)
    else:       # 키워드 표에는 손익미확인광고비가 없다 → 손익분기와 어긋나는 줄만
        gap = (cv > 0) & (p < 0) & (be.isna() | (d["ROAS(%)"] >= be))
    m = d["공헌이익률(%)"] / 100 if "공헌이익률(%)" in d else 100 / be.where(be > 0)
    d["보정"] = np.where(gap, np.where(m.notna(), "다시 계산", "손익 모름"), "")
    d["광고이익"] = p.where(~gap, cv * m - sp)
    if "원인" in d:
        ok = gap & (d["광고이익"] >= 0)
        no = gap & m.isna()
        d.loc[ok, "원인"], d.loc[no, "원인"] = "정상", "원가·매출 없음"
        d.loc[ok, "원인설명"] = "ROAS가 손익분기보다 높습니다."
        d.loc[no, "원인설명"] = "전환매출은 있지만 이 상품의 원가·매출이 연결되지 않아 광고 손익을 판단할 수 없습니다."
    if "손익미확인광고비" in d:
        d["손익미확인광고비"] = np.where(gap, np.where(m.notna(), 0, sp), d["손익미확인광고비"].fillna(0))
    return d


def _ads(b: Bundle, ch: str, sheet: str, key: str):
    n = int(pd.to_numeric(b.sheets["A_상품"]["주수"], errors="coerce").max()) if len(b.sheets["A_상품"]) else _recent(b)
    d = _pick(b, sheet, ch)
    ok, bad, _ = coverage(b, ch, "ad", -(n - 1))
    if d.empty and sheet != "A_키워드":
        return d, _short_data(key, bad, "ad"), bad, n
    return (d if d.empty else fair_profit(d)), None, bad, n


def _lag(b: Bundle, ch: str, bad: list[str]) -> str:
    a = _pick(b, "A_상품", ch)
    s = a["광고비"].sum()
    g = (a["광고비"] * a["집계중비중(%)"].fillna(0)).sum() / s if s else 0
    out = ["광고 자료가 빠진 주가 있어 있는 날짜만으로 계산했습니다: " + " / ".join(bad) + "."] if bad else []
    if g >= 1:
        out.append(f"광고비의 {g:.0f}%는 14일 전환이 아직 집계 중이라 ROAS가 조금 더 오를 수 있습니다.")
    return " ".join(out)


def _prescribe(q) -> str:
    be, cpc = q["손익분기ROAS(%)"], q["최대허용CPC"]
    be_t = f"목표 ROAS를 {math.ceil(be * 1.1 / 10) * 10:,.0f}% 이상으로" if pd.notna(be) else "목표 ROAS를 손익분기 위로"
    return {"CPC 과다": f"{be_t} 올려 클릭 단가 낮추기" + (f" (지금 {q['CPC']:,.0f}원 → {cpc:,.0f}원 이하)" if pd.notna(cpc) and pd.notna(q["CPC"]) and q["CPC"] > cpc else "") + " · 손해 키워드 제외",
            "전환율 낮음": "광고 증액 멈추고 상세페이지 상단·가격·리뷰 점검 · 전환 없는 키워드 제외",
            "주문당 결제액 낮음": "광고 옵션을 묶음 옵션으로 바꾸기",
            "마진 구조": "판매가·원가·쿠폰부터 조정 · 그전까지 광고비 축소",
            "비검색 지면 손실": "비검색 지면 비중 줄이기 (검색 지면은 유지)",
            "전환 없음": "광고 일시 중지 → 가격·상세페이지 점검 후 소액으로 재개",
            "원가·매출 없음": "원가 연결부터 (원가마스터에 옵션 추가)"}.get(str(q["원인"]), "")


def d1_cause(b: Bundle, ch: str) -> Result:
    d, f, bad, n = _ads(b, ch, "A_상품", "D1")
    if f:
        return f
    d["fix"] = d.apply(_prescribe, axis=1)
    marks = {k: {"광고원인": c, "광고처방": x, "광고이익": p, "광고비": s, "집계중": g} for k, c, x, p, s, g in
             zip(d["key"], d["원인"], d["fix"], d["광고이익"], d["광고비"], d["집계중비중(%)"].fillna(0))}
    y = d[(d["광고이익"] < 0) & ~d["원인"].isin(["정상", "판단 보류", "원가·매출 없음"])].sort_values("광고이익")
    hold, unk = d[d["원인"] == "판단 보류"], d[d["원인"] == "원가·매출 없음"]
    cau = " ".join(q for q in (_lag(b, ch, bad), f"클릭이 적은 {len(hold)}개는 판단을 미뤘습니다." if len(hold) else "",
                               f"{int((d['보정'] == '다시 계산').sum())}개는 일부 주문의 원가가 비어 있어 전환매출 × 공헌이익률로 광고 이익을 다시 계산했습니다." if (d["보정"] == "다시 계산").any() else "") if q)
    prof = d["광고이익"].sum()
    us, ds = unk["광고비"].sum(), d["광고비"].sum()
    unk = unk.sort_values("광고비", ascending=False)
    miss = f"손익을 모르는 상품 {len(unk)}개, 광고비 {_man(us)} (전체의 {us / ds:.0%}) — 원가·매출이 연결되지 않아 손해 판정에서 뺐습니다" if len(unk) and ds else ""
    link = f"원가·매출부터 연결: {', '.join(_n(z) for z in unk['상품명'].head(3))} (연결해야 광고 손익이 나옵니다)" if len(unk) and us >= ds * 0.05 else ""
    lost = pd.DataFrame({"상품명": unk["상품명"], "광고비": unk["광고비"], "클릭": unk["클릭"], "전환매출": unk["전환매출"], "ROAS(%)": unk["ROAS(%)"].round(0), "채널": unk["채널"], "계정": unk["계정"], "ID": [_ids(q) for _, q in unk.iterrows()]}).reset_index(drop=True)

    def finish(r):
        if len(lost):
            r.sheets["D1_손익모름"] = lost
            r.extra = ("광고 손익을 모르는 상품 — 원가·매출 연결 필요", lost)
        return r
    if y.empty:
        z = _none("D1", f"광고 손해로 판정된 상품이 없습니다. 손익을 아는 상품의 최근 {n}주 광고 이익 {_man(prof)}.", cau)
        z.marks = marks
        z.summary += [miss] if miss else []
        z.actions += [link] if link else []
        return finish(z)
    tbl = pd.DataFrame({"원인": y["원인"], "상품명": y["상품명"], "할 일": y["fix"], "광고 이익": y["광고이익"], "광고비": y["광고비"], "ROAS": y["ROAS(%)"], "손익분기 ROAS": y["손익분기ROAS(%)"], "노출": y["노출"], "클릭": y["클릭"], "클릭률": y["CTR(%)"],
                        "CPC": y["CPC"], "최대 허용 CPC": y["최대허용CPC"], "주문": y["주문"], "광고 전환율": y["전환율(%)"], "주문당 전환매출": y["주문당전환매출"], "전환매출": y["전환매출"], "공헌이익률": y["공헌이익률(%)"], "비검색 광고비 비중": y["비검색비중(%)"],
                        "설명": y["원인설명"], "계정": y["계정"], "ID": [_ids(q) for _, q in y.iterrows()]}).reset_index(drop=True)
    by = y.groupby("원인")["광고이익"].agg(["sum", "count"]).sort_values("sum")
    pal = {"CPC 과다": C_MAIN, "전환율 낮음": C_WARN, "마진 구조": C_BAD, "전환 없음": "#8a2d2d", "주문당 결제액 낮음": "#7F77DD", "비검색 지면 손실": C_MID}
    v = y.head(12)
    red = lambda *k: [C_BAD if c in k else C_LIGHT for c in v["원인"]]      # noqa: E731
    pan = Panels([f"{_short(z, 18)} · {c}" for z, c in zip(v["상품명"], v["원인"])],
                 [panel_col("광고비", v["광고비"], [_man(z) for z in v["광고비"]], C_LIGHT),
                  panel_col("클릭 단가 → 허용 CPC", v["CPC"], [_vs(a, c, "", "원") for a, c in zip(v["CPC"], v["최대허용CPC"])], red("CPC 과다"), v["최대허용CPC"]),
                  panel_col("광고 전환율", v["전환율(%)"], [fmt_value(z, "r1") for z in v["전환율(%)"]], red("전환율 낮음", "전환 없음")),
                  panel_col("ROAS → 손익분기", v["ROAS(%)"], [_vs(a, c, "r0") for a, c in zip(v["ROAS(%)"], v["손익분기ROAS(%)"])], C_LIGHT, v["손익분기ROAS(%)"]),
                  panel_col("광고 이익", v["광고이익"], [_man(z) for z in v["광고이익"]], [pal.get(c, C_MID) for c in v["원인"]])],
                 [f"<b>{a}</b><br>{c}" for a, c in zip(v["상품명"], v["원인설명"])], "세로선 = 최대 허용 CPC · 손익분기 ROAS. ROAS 막대가 세로선에 못 미치면 팔수록 손해입니다. 빨강 = 손해를 만든 지표. '모름' = 원가가 연결되지 않아 손익분기를 계산할 수 없음.")
    return finish(_res("D1", f"광고 손해 원인 (최근 {n}주)", None, tbl,
                [f"손해 상품 {len(y)}개, 손실 {_man(-y['광고이익'].sum())} (손익을 아는 상품 전체 광고 이익 {_man(prof)})", "원인별 손실: " + " · ".join(f"{k} {_man(-q['sum'])}({q['count']:.0f}개)" for k, q in by.head(4).iterrows()), *([miss] if miss else [])],
                [f"{_n(a)}: {x}" for a, x in zip(y["상품명"].head(3), y["fix"])] + ([link] if link else []), cau,
                bars=([_short(z, 18) for z in v["상품명"]], list(v["광고이익"]), C_BAD), marks=marks, panels=pan,
                fmt={"ROAS": "r0", "손익분기 ROAS": "r0", "클릭률": "r2", "광고 전환율": "r2", "공헌이익률": "r1", "비검색 광고비 비중": "r0"}, pdf=["원인", "상품명", "할 일", "광고비", "ROAS", "손익분기 ROAS", "광고 이익"]))


def d2_shift(b: Bundle, ch: str, hold: set[str] | None = None) -> Result:
    """hold: 증액 대상에서 뺄 상품 (S2에서 늘린 광고비가 이익이 안 된 상품, S1 정리 대상)."""
    d, f, bad, n = _ads(b, ch, "A_상품", "D2")
    if f:
        return f
    d["grp"] = d["계정"].astype(str) + np.where(d["채널"].astype(str).str.contains("로켓"), " 로켓배송", "")   # 로켓 광고비는 윙·그로스와 섞지 않음
    lag = d["집계중비중(%)"].fillna(0)
    give = d[(d["광고이익"] <= -MIN_LOSS) & (d["클릭"] >= MIN_CLK) & (lag <= 50) & ~d["원인"].isin(["원가·매출 없음", "판단 보류"])]
    take = d[(d["광고이익"] > 0) & (d["클릭"] >= MIN_CLK) & (d["ROAS(%)"] >= d["손익분기ROAS(%)"] * 1.5) & (d["손익미확인광고비"].fillna(0) < d["광고비"] * 0.3)]
    held = take[take["key"].isin(hold or set())]
    take = take[~take["key"].isin(hold or set())]
    rows, plan = [], []
    for g in sorted(set(give["grp"]) & set(take["grp"])):
        a, t = give[give["grp"] == g].copy(), take[take["grp"] == g].copy()
        a["cut"], t["room"] = a["광고비"] * SHIFT / n, t["광고비"] * MAX_UP / n
        amt = min(a["cut"].sum(), t["room"].sum())
        if amt < 1000:
            continue
        a["mv"], t["mv"] = a["cut"] / a["cut"].sum() * amt, t["room"] / t["room"].sum() * amt
        a = a.assign(eff=-a["광고이익"] / a["광고비"] * a["mv"]).sort_values("mv", ascending=False)
        t = t.assign(eff=t["광고이익"] / t["광고비"] * t["mv"] * 0.5).sort_values("mv", ascending=False)   # 늘린 광고비는 지금 효율의 절반만 난다고 봄
        plan.append((g, amt, a["eff"].sum() + t["eff"].sum(), a, t))
        for z, k in ((a, "줄이기"), (t, "늘리기")):
            for _, q in z.iterrows():
                rows.append((k, g, q["상품명"], (-1 if k == "줄이기" else 1) * q["mv"], q["광고비"] / n, q["ROAS(%)"], q["손익분기ROAS(%)"], q["광고이익"], q["eff"], q["클릭"], q["CPC"], q["전환율(%)"], _ids(q)))
    cau = " ".join(q for q in (_lag(b, ch, bad), f"가정: 손해 상품 광고비의 최대 {SHIFT:.0%}를 빼서 여유 상품에 최대 {MAX_UP:.0%}까지 더하고, 늘린 광고비 효율은 지금의 절반으로 봤습니다. "
                               "한 번에 옮기지 말고 1주 단위로 나눠 확인하세요. 계정끼리, 로켓배송과 윙·그로스끼리는 섞지 않습니다.",
                               f"최근 늘린 광고비가 이익이 안 됐거나, 유입에 비해 안 팔리거나, 정리 대상인 {len(held)}개는 받을 상품에서 뺐습니다." if len(held) else "") if q)
    if not rows:
        why = "받을 상품(ROAS가 손익분기의 1.5배 이상)이 없습니다. 옮기기보다 줄이는 것이 먼저입니다." if len(give) else "클릭 30회 이상인 손해 상품이 없어 옮길 예산이 없습니다."
        return _none("D2", why, cau)
    t = pd.DataFrame(rows, columns=["방향", "묶음", "상품명", "주 광고비 조정", "지금 주 광고비", "ROAS", "손익분기", f"광고 이익({n}주)", "예상 효과/주", "클릭", "CPC", "광고 전환율", "ID"])
    t.insert(5, "조정 후 주 광고비", t["지금 주 광고비"] + t["주 광고비 조정"])
    t.insert(6, "조정 폭", _safe(t["주 광고비 조정"], t["지금 주 광고비"]))
    t = t[t["주 광고비 조정"].abs() >= 500]
    v = pd.concat([t[t["방향"] == "줄이기"].sort_values("주 광고비 조정").head(7), t[t["방향"] == "늘리기"].sort_values("주 광고비 조정", ascending=False).head(7)])
    vc = [C_BAD if k == "줄이기" else C_GOOD for k in v["방향"]]
    pan = Panels([f"{_short(z, 18)} · {k}" for z, k in zip(v["상품명"], v["방향"])],
                 [panel_col("주 광고비 (세로선 = 지금)", v["조정 후 주 광고비"], [f"{_man(p)} → {_man(q)}" for p, q in zip(v["지금 주 광고비"], v["조정 후 주 광고비"])], C_LIGHT, v["지금 주 광고비"]),
                  panel_col("조정액/주", v["주 광고비 조정"], [_w(z) for z in v["주 광고비 조정"]], vc),
                  panel_col("ROAS → 손익분기", v["ROAS"], [_vs(a, c, "r0") for a, c in zip(v["ROAS"], v["손익분기"])], C_LIGHT, v["손익분기"]),
                  panel_col("예상 효과/주", v["예상 효과/주"], [f"+{_man(z)}" for z in v["예상 효과/주"]], C_GOOD)],
                 [f"<b>{z}</b><br>{g}" for z, g in zip(v["상품명"], v["묶음"])], "빨강 = 줄이기, 초록 = 늘리기. ROAS의 세로선 = 손익분기. 한 번에 옮기지 말고 1주 단위로 나눠 확인하세요.")
    act = []
    for g, amt, eff, a, z in plan:
        act.append(f"{g}: 주 {_man(amt)}을 '{_n(a.iloc[0]['상품명'])}' 등 {len(a)}개에서 '{_n(z.iloc[0]['상품명'])}' 등 {len(z)}개로 (예상 주 +{_man(eff)})")
    return _res("D2", "예산 재배분안", None, t.reset_index(drop=True), [f"총 광고비는 그대로 두고 주 {_man(sum(p[1] for p in plan))}을 옮기면 이익 주 +{_man(sum(p[2] for p in plan))} (추정)",
                                                   f"줄일 상품 {len(give)}개 · 늘릴 여유가 있는 상품 {len(take)}개"], act[:3], cau,
                bars=([_short(z, 18) for z in v["상품명"]], list(v["주 광고비 조정"]), C_MAIN),
                panels=pan, fmt={"조정 폭": "s0", "ROAS": "r0", "손익분기": "r0", "광고 전환율": "r2"}, pdf=["방향", "상품명", "지금 주 광고비", "조정 후 주 광고비", "ROAS", "손익분기", "예상 효과/주"],
                marks={**{k: {"예산": "늘리기"} for k in take["key"]}, **{k: {"예산": "줄이기"} for k in give["key"]}})


def d3_keyword(b: Bundle, ch: str) -> Result:
    d, _, bad, n = _ads(b, ch, "A_키워드", "D3")
    if ch == "로켓배송" or d.empty:
        a = _pick(b, "A_상품", ch)
        rk = len(a) and a["채널"].astype(str).str.contains("로켓").all()
        return _none("D3", "로켓배송 광고는 운영 성과 관리에 키워드별 자료가 저장되지 않아 분석할 수 없습니다. 쿠팡 광고 보고서 원본을 이 분석기에 바로 올리면 '광고 심층 분석'에서 키워드를 볼 수 있습니다."
                     if rk or ch == "로켓배송" else "키워드별 행이 있는 광고 보고서가 없습니다. 쿠팡 광고 보고서를 키워드 포함으로 받아 운영 성과 관리에 올려 주세요.")
    c = d[d["제외후보"].astype(str) == "Y"].copy()
    c["v"] = np.where(c["전환매출"].fillna(0) == 0, "전환 0", "손익분기 절반 이하")
    c = c.sort_values("광고비", ascending=False)
    # 같은 키워드가 여러 캠페인에서 경쟁
    u = d[(d["중복캠페인수"] >= 2) & (d["클릭"] >= 10)]
    dup = []
    for (ac, kw), x in u.groupby(["계정", "키워드"]):
        if len(x) < 2:
            continue
        x = x.sort_values("ROAS(%)", ascending=False)
        if x["광고이익"].iloc[1:].sum() < 0:
            dup.append((kw, ac, x.iloc[0]["캠페인"], ", ".join(x["캠페인"].iloc[1:].astype(str)), x["광고비"].iloc[1:].sum(), x["광고이익"].iloc[1:].sum()))
    dup = pd.DataFrame(dup, columns=["키워드", "계정", "남길 캠페인", "제외할 캠페인", "제외할 쪽 광고비", "제외할 쪽 광고 이익"]).sort_values("제외할 쪽 광고비", ascending=False)
    cau = " ".join(q for q in (_lag(b, ch, bad), "클릭 10회 이상이면서 전환이 없거나, ROAS가 손익분기의 절반보다 낮은 키워드입니다. 상품명 핵심 키워드는 빼기 전에 한 번 더 확인하세요.") if q)
    if c.empty:
        return _none("D3", "제외 후보 키워드가 없습니다.", cau)
    tot = pd.to_numeric(b.info.get("키워드 전체 광고비"), errors="coerce")
    tbl = pd.DataFrame({"이유": c["v"], "키워드": c["키워드"], "캠페인": c["캠페인"], "광고비": c["광고비"], "주 절약": c["광고비"] / n, "클릭": c["클릭"], "CPC": c["CPC"], "주문": c["주문"], "광고 전환율": _safe(c["주문"], c["클릭"]), "전환매출": c["전환매출"],
                        "ROAS": c["ROAS(%)"], "손익분기 ROAS": c["손익분기ROAS(%)"], "광고 이익": c["광고이익"], "같은 키워드 캠페인 수": c["중복캠페인수"], "계정": c["계정"]}).reset_index(drop=True)
    v = c.head(12)
    pan = Panels([f"{str(k)[:16]} · {str(q)[:12]}" for k, q in zip(v["키워드"], v["캠페인"])],
                 [panel_col("광고비", v["광고비"], [_man(z) for z in v["광고비"]], [C_BAD if z == "전환 0" else C_WARN for z in v["v"]]),
                  panel_col("클릭", v["클릭"], [f"{z:,.0f}" for z in v["클릭"]], C_LIGHT), panel_col("클릭 단가", v["CPC"], [f"{z:,.0f}원" for z in v["CPC"]], C_LIGHT),
                  panel_col("주문", v["주문"], [f"{z:,.0f}건" for z in v["주문"]], C_LIGHT),
                  panel_col("ROAS → 손익분기", v["ROAS(%)"], [_vs(a, c, "r0") for a, c in zip(v["ROAS(%)"], v["손익분기ROAS(%)"])], C_LIGHT, v["손익분기ROAS(%)"])],
                 [f"<b>{k}</b><br>{q}<br>{z}" for k, q, z in zip(v["키워드"], v["캠페인"], v["v"])], "ROAS의 세로선 = 손익분기. 빨강 = 전환 0, 주황 = ROAS가 손익분기의 절반 이하.")
    sm = [f"제외 후보 {len(c)}개, 최근 {n}주 광고비 {_man(c['광고비'].sum())}" + (f" (전체의 {c['광고비'].sum() / tot * 100:.0f}%)" if pd.notna(tot) and tot > 0 and ch == "전체" else "") + f" → 주 {_man(c['광고비'].sum() / n)} 절약"]
    if len(dup):
        sm.append(f"캠페인끼리 겹쳐 손해 나는 키워드 {len(dup)}개 (예: '{dup.iloc[0]['키워드']}')")
    act = [f"'{q}' 캠페인에 제외 키워드 등록: " + ", ".join(x["키워드"].astype(str).head(5)) for q, x in sorted(c.groupby("캠페인"), key=lambda z: -z[1]["광고비"].sum())[:2]]
    if len(dup):
        act.append(f"'{dup.iloc[0]['키워드']}'는 '{dup.iloc[0]['남길 캠페인']}'에만 남기고 나머지에서 제외")
    r = _res("D3", "제외 후보 키워드", None, tbl, sm, act, cau, bars=([str(k)[:18] for k in v["키워드"]], list(v["광고비"]), C_BAD), panels=pan,
             fmt={"광고 전환율": "p1", "ROAS": "r0", "손익분기 ROAS": "r0"}, pdf=["이유", "키워드", "캠페인", "광고비", "클릭", "주문", "ROAS"])
    if len(dup):
        r.sheets["D3_겹치는키워드"] = dup.reset_index(drop=True)
        r.extra = ("캠페인끼리 겹치는 키워드 — ROAS가 가장 높은 캠페인에만 남기기", dup.reset_index(drop=True))
    return r


def d4_reduce(b: Bundle, ch: str) -> Result:
    d, f, bad, n = _ads(b, ch, "A_상품", "D4")
    if f:
        return f
    have = d[d["광고없이유지(%)"].notna()]
    if have.empty:
        return _short_data("D4", ["광고 기간의 비즈니스 인사이트 매출이 없어 자연 매출 비중을 계산하지 못했습니다"], "traffic")
    y = have[have["감액후보"].astype(str) == "Y"]
    skip = y["광고이익"].isna() | ((y["광고이익"] > 0) & (y["ROAS(%)"] >= y["손익분기ROAS(%)"] * 1.2))      # 손익을 모르거나, 다시 계산하니 이익이 나는 상품
    nskip, y = int(skip.sum()), y[~skip].copy()
    part = have[have["인사이트포함(%)"].fillna(0) < 99]
    cau = " ".join(q for q in (_lag(b, ch, bad), "후보 조건: 클릭 30회 이상, 매출의 60% 이상이 이 상품 광고 없이 나고, 다른 상품으로 넘어가는 매출이 30%보다 적고, 광고 이익이 없거나 손익분기 근처.",
                               f"인사이트가 광고 기간을 다 덮지 못한 상품 {len(part)}개는 자연 비중이 실제보다 낮게 나올 수 있습니다." if len(part) else "") if q)
    cau += f" 손익을 모르거나 다시 계산하니 이익이 나는 {nskip}개는 뺐습니다." if nskip else ""
    if y.empty:
        return _none("D4", "줄여도 매출이 유지될 만한 상품이 없습니다. 지금 광고비는 매출에 필요한 비용으로 보입니다.", cau)
    y["save"], y["risk"] = y["광고비"] * SHIFT / n, y["직접전환매출"].fillna(0) * SHIFT / n
    y = y.sort_values("save", ascending=False)
    y["net"] = y["save"] - y["risk"] * y["공헌이익률(%)"] / 100
    tbl = pd.DataFrame({"상품명": y["상품명"], "30% 감액 시 절약/주": y["save"], "빠질 수 있는 매출/주": y["risk"], "다 빠져도 남는 이익/주": y["net"], "광고 없이 유지": y["광고없이유지(%)"], "이 상품 광고 매출": y["직접비중(%)"], "자연 매출": y["자연비중(%)"],
                        "다른 상품 광고에서 유입": y["유입비중(%)"], "다른 상품으로 유출": y["유출비중(%)"], f"광고비({n}주)": y["광고비"], "클릭": y["클릭"], "ROAS": y["ROAS(%)"], "손익분기 ROAS": y["손익분기ROAS(%)"], "광고 이익": y["광고이익"], "인사이트 포함": y["인사이트포함(%)"],
                        "계정": y["계정"], "ID": [_ids(q) for _, q in y.iterrows()]}).reset_index(drop=True)
    v = y.head(10)
    lab = [_short(z, 18) for z in v["상품명"]]
    lab = [q + "\u200b" * lab[:i].count(q) for i, q in enumerate(lab)]
    fig = go.Figure()
    for c, nm, col in (("직접비중(%)", "이 상품 광고", C_MID), ("유입비중(%)", "다른 상품 광고에서 유입", C_LIGHT), ("자연비중(%)", "자연", C_GOOD)):
        fig.add_bar(y=lab[::-1], x=v[c][::-1], orientation="h", name=nm, marker_color=col, text=[f"{z:.0f}%" if z >= 8 else "" for z in v[c]][::-1], textposition="inside")
    _layout(fig, max(300, 38 * len(v) + 100), showlegend=True, barmode="stack", xaxis=dict(title="매출 구성", ticksuffix="%", range=[0, 100]), yaxis=dict(automargin=True), legend=dict(orientation="h", y=1.02, yanchor="bottom", x=0))
    return _res("D4", "감액 테스트 후보", fig, tbl, [f"후보 {len(y)}개. 광고비 30%를 줄이면 주 {_man(y['save'].sum())} 절약, 최대 {_man(y['risk'].sum())} 매출이 빠질 수 있습니다",
                                             f"1순위 {_n(y.iloc[0]['상품명'])}: 매출의 {y.iloc[0]['광고없이유지(%)']:.0f}%가 이 광고 없이 발생"],
                [f"{_n(a)}: 2주간 광고비 30% 감액 → 주문 수가 10% 넘게 줄면 원복" for a in y["상품명"].head(3)] + ["조치 일지에 시작일을 적어 두면 다음 파일에서 T5로 효과를 확인할 수 있습니다"], cau,
                bars=(lab, list(v["save"]), C_MAIN), marks={k: {"감액후보": True} for k in y["key"]},
                fmt={c: "r0" for c in ("광고 없이 유지", "이 상품 광고 매출", "자연 매출", "다른 상품 광고에서 유입", "다른 상품으로 유출", "ROAS", "손익분기 ROAS", "인사이트 포함")},
                pdf=["상품명", "광고 없이 유지", "ROAS", "손익분기 ROAS", "30% 감액 시 절약/주", "빠질 수 있는 매출/주", "다 빠져도 남는 이익/주"])


def d5_campaign(b: Bundle, ch: str) -> Result:
    d, f, bad, n = _ads(b, ch, "A_캠페인상품", "D5")
    if f:
        return f
    g = d.groupby(["계정", "캠페인ID"])
    d["cs"], d["cn"], d["cp"] = g["광고비"].transform("sum"), g["key"].transform("nunique"), g["광고이익"].transform("sum")
    d["sh"] = _safe(d["광고비"], d["cs"])
    solo = set(d.loc[d["sh"] >= 0.9, "key"])      # 이미 사실상 단독 캠페인이 있는 상품
    d = d[(d["cn"] >= 2) & (d["광고비"] > 0)]
    lag = d["집계중비중(%)"].fillna(0)
    cost = d["손익미확인광고비"].fillna(0) < d["광고비"] * 0.5
    out = d[(d["광고이익"] <= -MIN_LOSS) & (d["클릭"] >= MIN_CLK) & (lag <= 50) & cost].assign(v="빼기")
    sep = d[(d["sh"] >= 0.5) & (d["sh"] < 0.9) & ~d["key"].isin(solo) & (d["광고이익"] > 0) & (d["ROAS(%)"] >= d["손익분기ROAS(%)"] * 1.2) & (d["클릭"] >= MIN_CLK) & cost].assign(v="단독 분리")
    cau = " ".join(q for q in (_lag(b, ch, bad), f"상품이 2개 이상인 캠페인에서 손실 {MIN_LOSS:,}원 이상만 봤습니다. 예산의 90% 이상을 한 상품이 쓰는 캠페인은 이미 단독 운영으로 봅니다. 빼는 상품이 다른 상품 구매로 이어진 매출은 광고 이익에 이미 넣었습니다.") if q)
    x = pd.concat([out.sort_values("광고이익"), sep.sort_values("광고이익", ascending=False)])
    if x.empty:
        return _none("D5", "캠페인에서 빼거나 단독으로 나눌 상품이 없습니다.", cau)
    todo = {"빼기": "캠페인에서 이 상품 제외 (또는 목표 ROAS가 높은 별도 캠페인으로)", "단독 분리": "단독 캠페인으로 분리해 예산과 데이터를 모으기"}
    tbl = pd.DataFrame({"판정": x["v"], "캠페인": x["캠페인"], "상품명": x["상품명"], "할 일": x["v"].map(todo), "광고 이익": x["광고이익"], "캠페인 전체 이익": x["cp"], "빼면 캠페인 이익": (x["cp"] - x["광고이익"]).where(x["v"] == "빼기"), "광고비": x["광고비"], "캠페인 내 비중": x["sh"],
                        "캠페인 상품 수": x["cn"], "클릭": x["클릭"], "CPC": _safe(x["광고비"], x["클릭"]), "전환매출": x["전환매출"], "ROAS": x["ROAS(%)"], "손익분기 ROAS": x["손익분기ROAS(%)"], "계정": x["계정"], "ID": [_ids(q) for _, q in x.iterrows()]}).reset_index(drop=True)
    v = pd.concat([out.sort_values("광고이익").head(9), sep.sort_values("광고이익", ascending=False).head(4)])
    vc = [C_BAD if k == "빼기" else C_GOOD for k in v["v"]]
    pan = Panels([f"{_short(a, 16)} · {str(c)[:12]}" for a, c in zip(v["상품명"], v["캠페인"])],
                 [panel_col("광고비 (비중)", v["광고비"], [f"{_man(p)} ({_pct(q, 0)})" for p, q in zip(v["광고비"], v["sh"])], C_LIGHT),
                  panel_col("ROAS → 손익분기", v["ROAS(%)"], [_vs(a, c, "r0") for a, c in zip(v["ROAS(%)"], v["손익분기ROAS(%)"])], C_LIGHT, v["손익분기ROAS(%)"]),
                  panel_col("이 상품 광고 이익", v["광고이익"], [f"{_man(p)} · {k}" for p, k in zip(v["광고이익"], v["v"])], vc),
                  panel_col("캠페인 전체 이익", v["cp"], [_man(z) for z in v["cp"]], C_LIGHT)],
                 [f"<b>{a}</b><br>{c}" for a, c in zip(v["상품명"], v["캠페인"])], "ROAS의 세로선 = 손익분기. 빨강 = 캠페인에서 뺄 상품, 초록 = 단독 캠페인으로 나눌 상품.")
    sm = []
    if len(out):
        turn = out.groupby(["계정", "캠페인ID"]).agg(cp=("cp", "first"), ls=("광고이익", "sum"))
        fl = int(((turn["cp"] < 0) & (turn["cp"] - turn["ls"] > 0)).sum())
        sm.append(f"뺄 상품 {len(out)}건, 손실 {_man(-out['광고이익'].sum())}" + (f". 빼면 적자에서 흑자로 바뀌는 캠페인 {fl}개" if fl else ""))
    if len(sep):
        sm.append(f"캠페인 예산의 절반 이상을 쓰면서 이익 나는 상품 {len(sep)}건 → 단독 분리 후보")
    act = [f"'{c}'에서 '{_n(a)}' 제외 (손실 {_man(-p)})" for a, c, p in zip(out.sort_values("광고이익")["상품명"].head(2), out.sort_values("광고이익")["캠페인"], out.sort_values("광고이익")["광고이익"])]
    act += [f"'{_n(a)}' 단독 캠페인 분리 (지금 '{c}')" for a, c in zip(sep["상품명"].head(1), sep["캠페인"])]
    return _res("D5", "캠페인 구성 점검", None, tbl, sm, act, cau, bars=([_short(a, 18) for a in v["상품명"]], list(v["광고이익"]), C_BAD), panels=pan,
                fmt={"캠페인 내 비중": "p0", "ROAS": "r0", "손익분기 ROAS": "r0"}, pdf=["판정", "캠페인", "상품명", "광고비", "ROAS", "광고 이익", "빼면 캠페인 이익"],
                marks={k: {"캠페인": "빼기"} for k in out["key"]})


RUN = {"S1": s1_roles, "S2": s2_adprofit, "S3": s3_depend, "S4": s4_why, "S5": s5_bundle, "T1": t1_stage, "T2": t2_hero, "T3": t3_leak, "T4": t4_streak, "T5": t5_action,
       "D1": d1_cause, "D2": d2_shift, "D3": d3_keyword, "D4": d4_reduce, "D5": d5_campaign}


def keys_of(b: Bundle) -> list[str]:
    return [k for k in RUN if PART_OF[k[0]] in b.parts]


def channels(b: Bundle) -> list[str]:
    c = b.sheets["자료상태"]["채널"].dropna().astype(str)
    return ["전체", *[x for x in ("그로스", "윙", "로켓배송") if x in set(c)]]


def run_all(b: Bundle, ch: str = "전체", p1: Result | None = None) -> tuple[dict[str, Result], Result | None]:
    """한 질문에서 오류가 나도 나머지는 보여 준다. 반환: ({키: 결과}, 역할 판정)"""
    out: dict[str, Result] = {}
    if p1 is None and "상품 손익" in b.parts:
        try:
            p1 = roles(b, ch)
        except Exception as e:
            p1 = _err("P1", e)
    for k in keys_of(b):
        try:
            if k == "S1":
                out[k] = s1_roles(b, ch, p1)
            elif k == "T3":
                out[k] = t3_leak(b, ch, {i: v["막힌단계"] for i, v in getattr(out.get("T1"), "marks", {}).items()})
            elif k == "D2":
                hold = {i for i, v in getattr(out.get("S2"), "marks", {}).items() if v["광고비판정"] == "증액 되돌리기"}
                hold |= {i for i, v in getattr(out.get("S1"), "marks", {}).items() if v["역할"] == "축소·정리"}
                hold |= set(getattr(out.get("T3"), "marks", {}))      # 유입은 많은데 안 팔리는 상품에 유입을 더 사지 않는다
                out[k] = d2_shift(b, ch, hold)
            else:
                out[k] = RUN[k](b, ch)
        except Exception as e:
            out[k] = _err(k, e)
    if "S1" in out and getattr(p1, "error", False):
        out["S1"] = _fail("S1", QUESTIONS["S1"], p1.summary[0])
        out["S1"].error = True
    return out, p1


# ---------- 세 파트를 합친 상품별 표 ----------
def board(b: Bundle, res: dict[str, Result], p1: Result | None) -> tuple[pd.DataFrame, str]:
    """상품마다 역할 · 막힌 단계 · 광고 판정 · 다음 주 할 일 한 가지. 반환: (표, 못 만든 이유)"""
    miss = [k for k in KINDS if k not in b.parts]
    if miss:
        return pd.DataFrame(), f"'{', '.join(miss)}' 파일을 같이 올리면 상품별 할 일을 한 표로 합쳐 드립니다."
    if p1 is None or not p1.ok or not res["S1"].ok:
        if getattr(p1, "error", False) or getattr(res["S1"], "error", False):
            return pd.DataFrame(), "역할 판정에서 프로그램 오류가 나 상품별 할 일을 합치지 못했습니다. " + res["S1"].summary[0]
        return pd.DataFrame(), "판매 자료가 모자라 상품별 할 일을 합치지 않았습니다. " + res["S1"].summary[0]
    ok = coverage(b, "전체", "sale", -min(3, b.n - 1))[0]
    mk: dict[str, dict] = {}
    for r in res.values():
        for k, v in getattr(r, "marks", {}).items():
            mk.setdefault(k, {}).update(v)
    bad = shaky_traffic(b, "전체")
    plan = drop_traffic_todo(p1, bad)
    n = _recent(b)
    none = "막힘 없음" if res["T1"].ok else "유입 자료 부족"
    t1 = res["T1"].table
    rows = []
    for _, d in p1.data[p1.data["account"].isin(ok)].iterrows():
        k = d["item_key"]
        m, q = mk.get(k, {}), plan.get(k)
        role = d["decision"] if d["s4"] else "판매 기록 없음"
        stage, cause, loss = m.get("막힌단계", "조회 적음" if res["T1"].ok else none), m.get("광고원인", "광고 없음"), m.get("광고이익", 0)
        adbad = pd.notna(loss) and loss <= -AD_MOVE and cause not in ("정상", "판단 보류", "원가·매출 없음", "광고 없음") and m.get("집계중", 0) <= 50
        todo, chk, eff = (str(q["할일"]), q["확인"], float(q["효과"])) if q is not None else ("", "", 0.0)
        if todo.startswith("조회 ") and stage in ("막힘 없음", "조회 적음"):
            stage = "유입 (기준 주)"
        elif todo.startswith("전환율 ") and stage in ("막힘 없음", "조회 적음"):
            stage = "전환 (기준 주)"
        ad_eff = -float(loss) / n if adbad else 0.0
        if adbad and role != "발굴" and (not todo or role == "육성" or "광고" in todo or "ROAS" in todo or ad_eff > eff):
            # 광고가 손해면 키울 상품이라도 증액보다 처방이 먼저
            todo, chk, eff = m["광고처방"] + (" → 광고 이익이 나면 증액" if role == "육성" else ""), "광고 이익 0원 이상", max(ad_eff, eff if role != "육성" else 0)
        if role == "육성" and not adbad and m.get("누수"):
            todo, chk = m["누수"].replace("광고 증액 멈추고 ", "증액 전에 ") + " → 전환율이 오르면 증액", "전환율 회복"
        if not todo and stage in ("유입", "장바구니", "결제", "전환") and d["s4"] >= 30000 and "ID" in t1:
            z = t1[(t1["상품명"] == d["item_name"]) & (t1["계정"] == d["account"])]
            if len(z):
                todo, chk = z.iloc[0]["할 일"], "기준 수준 회복"
                eff = float(z.iloc[0]["놓친 매출/주(추정)"]) * (d["cm4"] if pd.notna(d["cm4"]) and d["cm4"] > 0 else 0.2)
        if not todo or (eff < 1000 and not role.startswith("히어로")):
            continue
        if role == "판매 기록 없음":
            todo += " · 판매가 다른 코드로 잡혔는지 확인"
        rows.append({"역할": role, "상품명": d["item_name"], "막힌 단계": stage, "광고 판정": cause, "다음 주 할 일": todo, "확인 기준": chk, "예상 효과/주": eff, "4주 매출": d["s4"], "4주 광고 후 이익": d["p4"],
                     "계정": d["account"], "ID": " · ".join(f"{a} {v}" for a, v in (("등록상품ID", d["product_id"]), ("SKU", d["sku_id"]), ("이카운트", d["ecount_code"])) if v)})
    t = pd.DataFrame(rows)
    if t.empty:
        return t, "다음 주에 손댈 상품이 없습니다."
    t = t.sort_values("예상 효과/주", ascending=False).reset_index(drop=True)
    t.insert(0, "순위", range(1, len(t) + 1))
    return t, ""


def slim_facts(res: dict[str, Result]) -> dict:
    """AI에 보낼 사실: 질문별 요약과 상위 4줄만 (원본 행·ID는 보내지 않음)."""
    return {k: {"질문": r.question, "요약": r.summary, "할일": r.actions, "주의": r.caution,
                "상위": shown(r.table[r.pdf] if getattr(r, "pdf", None) else r.table.drop(columns=[c for c in ("ID", "설명") if c in r.table]), getattr(r, "fmt", None)).head(4).to_dict("records")} for k, r in res.items() if r.ok and len(r.table)}
