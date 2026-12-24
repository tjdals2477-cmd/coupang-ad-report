"""분석 결과 → PDF (A4 세로). 차트는 matplotlib로 다시 그려 이미지로 넣는다.

한글 글꼴: Windows는 맑은 고딕, Streamlit Cloud(리눅스)는 packages.txt의 fonts-nanum(나눔고딕).
"""
from __future__ import annotations

import glob
import io
from datetime import date

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
from fpdf import FPDF  # noqa: E402
from matplotlib import font_manager  # noqa: E402

from .recipes import C_BAD, C_GOOD, C_LIGHT, C_MAIN, C_MID, C_WARN, CAUSE_COLOR, QUAD, QUAD_COLOR, short_names  # noqa: E402

FONT_CANDIDATES = [
    "C:/Windows/Fonts/malgun.ttf",
    "/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
    "/System/Library/Fonts/Supplemental/AppleGothic.ttf",
]
SKY, SKY_BG, INK, SUB = (46, 143, 216), (238, 247, 254), (30, 58, 82), (106, 130, 153)
MINT_BG, MINT_INK = (233, 248, 244), (19, 98, 79)


def _font_path() -> str:
    for p in FONT_CANDIDATES + sorted(glob.glob("/usr/share/fonts/**/Nanum*Gothic*.ttf", recursive=True)):
        if glob.glob(p):
            return p
    raise RuntimeError("PDF용 한글 글꼴을 찾지 못했습니다 (맑은 고딕 / 나눔고딕).")


def _setup_mpl(path: str) -> None:
    font_manager.fontManager.addfont(path)
    name = font_manager.FontProperties(fname=path).get_name()
    plt.rcParams.update({"font.family": name, "axes.unicode_minus": False, "font.size": 10,
                         "axes.edgecolor": "#D3E8F7", "axes.labelcolor": "#1E3A52", "xtick.color": "#4A6378",
                         "ytick.color": "#1E3A52", "axes.grid": True, "grid.color": "#E6F1FA",
                         "axes.spines.top": False, "axes.spines.right": False})


def _png(fig) -> bytes:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=170, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return buf.getvalue()


# ---------- 레시피별 정적 차트 ----------
def _barh(labels, values, color, fmt_fn, height=None):
    fig, ax = plt.subplots(figsize=(7.2, height or 0.5 * len(labels) + 0.8))
    y = np.arange(len(labels))
    ax.barh(y, values, color=color, height=0.6)
    ax.set_yticks(y, labels)
    ax.invert_yaxis()
    ax.grid(axis="y", visible=False)
    mx = max(values) if len(values) else 1
    for i, v in enumerate(values):
        ax.text(v + mx * 0.01, i, fmt_fn(v), va="center", fontsize=9, color="#1E3A52")
    ax.set_xlim(0, mx * 1.22)
    return fig


def _signed_barh(labels, values) -> bytes:
    """고정 질문용: 음수·양수가 섞여도 되는 가로 막대."""
    lab = [str(x).replace("\u200b", "")[:24] for x in labels][:12]
    val = [0.0 if v is None or v != v else float(v) for v in values][:12]
    fig, ax = plt.subplots(figsize=(7.2, 0.42 * len(lab) + 0.8))
    y = np.arange(len(lab))
    ax.barh(y, val, color=[C_GOOD if v >= 0 else C_BAD for v in val], height=0.6)
    ax.set_yticks(y, lab)
    ax.invert_yaxis()
    ax.grid(axis="y", visible=False)
    ax.axvline(0, color="#9AA9BC", lw=1)
    big = max(abs(v) for v in val) if val else 1
    for i, v in enumerate(val):
        ax.text(v, i, f" {v / 10000:,.1f}만 " if big >= 10000 else f" {v:,.0f} ", va="center", ha="left" if v >= 0 else "right", fontsize=9, color="#1E3A52")
    lo, hi = min(val + [0]), max(val + [0])
    pad = (hi - lo or 1) * 0.2
    ax.set_xlim(lo - (pad if lo < 0 else 0), hi + (pad if hi > 0 or lo == 0 else 0))
    ax.set_xticks([])
    return _png(fig)


def _panels(p) -> bytes:
    """상품 × 지표 막대 (화면과 같은 자료)."""
    from .parts import panel_range
    n, m = min(len(p.labels), 12), len(p.cols)
    fig, axes = plt.subplots(1, m, figsize=(9.6, 0.42 * n + 0.9), sharey=True, squeeze=False)
    y = np.arange(n)
    for ax, c in zip(axes[0], p.cols):
        c = dict(c, v=c["v"][:n], r=(c["r"] or [np.nan] * n)[:n])
        lo, hi = panel_range(c)
        v, ref = c["v"], c["r"]
        ax.barh(y, np.nan_to_num(v), color=c["c"][:n], height=0.62)
        for i, (a, b, t) in enumerate(zip(v, ref, c["x"])):
            if b == b:
                ax.plot([b, b], [i - 0.38, i + 0.38], color="#1E3A52", lw=1.6)
            ax.text(max([0.0] + [z for z in (a, b) if z == z]) + (hi - lo) * 0.02, i, t, va="center", fontsize=7)
        ax.set_xlim(lo, hi)
        ax.set_title(c["t"], fontsize=8, loc="left", color="#1E3A52")
        ax.set_xticks([])
        ax.grid(False)
        ax.spines["bottom"].set_visible(False)
        ax.tick_params(axis="y", length=0)
    axes[0][0].set_yticks(y, [str(t).replace("\u200b", "") for t in p.labels[:n]], fontsize=8)
    axes[0][0].invert_yaxis()
    fig.tight_layout(w_pad=0.6)
    return _png(fig)


def _chart(r) -> bytes | None:
    if getattr(r, "panels", None) is not None:
        return _panels(r.panels)
    if getattr(r, "bars", None):
        return _signed_barh(r.bars[0], r.bars[1])
    t = r.table
    if r.key == "A1":  # 캠페인 ROAS + 손익분기선
        sn = short_names(t["캠페인"].tolist(), 22)
        fig = _barh([sn[x] for x in t["캠페인"]], t["ROAS(%)"].fillna(0).tolist(), C_MAIN, lambda v: f"{v:,.0f}%")
        be = r.facts.get("breakeven_roas_pct")
        if be:
            fig.axes[0].axvline(be, color=C_BAD, ls="--", lw=1.2)
        return _png(fig)
    if r.key == "A3" and r.fig is not None:  # 누수 키워드 광고비
        lk = t[t["등급"].str.startswith("누수")].head(10)
        if len(lk):
            return _png(_barh([f"{k} · {c[:8]}" for k, c in zip(lk["키워드"], lk["캠페인"])], lk["광고비"].tolist(), C_BAD,
                              lambda v: f"{v:,.0f}원"))
    if r.key == "R1":
        name, val = t.columns[1], t.columns[2]
        sn = short_names(t[name].tolist(), 26)
        money = "매출" in r.title
        return _png(_barh([sn[x] for x in t[name]], t[val].tolist(), C_MAIN,
                          (lambda v: f"{v / 10000:,.0f}만원") if money else (lambda v: f"{v:,.0f}개")))
    if r.key == "R2":
        sn = short_names(t["상품"].tolist(), 22)
        grades = next((d for k, d in r.sheets.items() if k.startswith("옵션등급")), None)
        fig, ax = plt.subplots(figsize=(7.2, 0.75 * len(t) + 0.8))
        stats = [dict(label=sn[row["상품"]], whislo=row["최소"], q1=row["Q1"], med=row["중앙값"], q3=row["Q3"],
                      whishi=row["최대"], fliers=[]) for _, row in t.iterrows()]
        ax.bxp(stats, vert=False, showfliers=False, patch_artist=True, widths=0.5,
               boxprops=dict(facecolor="#E3F1FC", edgecolor=C_MAIN), medianprops=dict(color=C_MAIN, linewidth=2),
               whiskerprops=dict(color=C_MAIN), capprops=dict(color=C_MAIN))
        if grades is not None:
            gcol = grades.columns[1]
            vcol = grades.columns[3]
            cmap = {"주력": C_GOOD, "보통": C_MID, "점검": C_BAD, "단품": C_MID}
            for i, prod in enumerate(t["상품"], 1):
                d = grades[grades[gcol] == prod]
                ax.scatter(d[vcol], [i] * len(d), c=[cmap[x] for x in d["등급"]], s=28, zorder=3,
                           edgecolors="white", linewidths=0.6)
        ax.invert_yaxis()
        ax.set_xlabel("옵션별 값 (초록=주력 · 주황=점검)")
        return _png(fig)
    if r.key == "R3":
        d = r.sheets.get("포지션_상품별")
        if d is None:
            return None
        qty, amt = r.facts["quantity_col"], r.facts["amount_col"]
        fig, ax = plt.subplots(figsize=(7.2, 4.6))
        tot = d[amt].sum() if amt else 1
        for qn in QUAD.values():
            x = d[d["구역"] == qn]
            ax.scatter(x[qty], x["개당 매출"], s=(np.sqrt(x[amt] / tot) * 420).clip(12, 500) if amt else 30,
                       c=QUAD_COLOR[qn[0]], alpha=0.75, edgecolors="white", linewidths=0.6, label=qn)
        ax.set_xscale("log")
        ax.axvline(r.facts["median_quantity"], color=C_MID, ls="--", lw=1)
        ax.axhline(r.facts["median_unit_price"], color=C_MID, ls="--", lw=1)
        ax.set_xlabel(f"{qty} (로그 눈금)")
        ax.set_ylabel("개당 매출(원)")
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=9)
        return _png(fig)
    if r.key == "R4":
        name = t.columns[0]
        d = t.head(15)
        sn = short_names(d[name].tolist(), 24)
        fig, ax = plt.subplots(figsize=(7.2, 0.36 * len(d) + 0.9))
        y = np.arange(len(d))
        for i, (_, row) in enumerate(d.iterrows()):
            ax.plot([row["이전"], row["최근"]], [i, i], color="#BDEBDF" if row["최근"] >= row["이전"] else "#FAD3CA", lw=5,
                    solid_capstyle="round", zorder=1)
        ax.scatter(d["이전"], y, color=C_LIGHT, s=40, zorder=2, label=r.facts.get("before", "이전"))
        ax.scatter(d["최근"], y, color=C_MAIN, s=40, zorder=3, label=r.facts.get("after", "최근"))
        ax.set_yticks(y, [sn[x] for x in d[name]])
        ax.invert_yaxis()
        ax.grid(axis="y", visible=False)
        ax.legend(loc="lower right", frameon=False, fontsize=9)
        return _png(fig)
    if r.key == "R5":
        d = next(iter(r.sheets.values())).head(len(t))
        name = d.columns[0]
        sn = short_names(d[name].tolist(), 24)
        fig, ax = plt.subplots(figsize=(7.2, 0.45 * len(d) + 1.0))
        y = np.arange(len(d))
        neg = np.zeros(len(d))
        pos = np.zeros(len(d))
        for k in ("유입(노출)", "전환(상세페이지)", "주문당 결제액"):
            v = d[k].to_numpy(dtype=float)
            left = np.where(v < 0, neg, pos)
            ax.barh(y, v, left=left, color=CAUSE_COLOR[k], height=0.6, label=k)
            neg += np.minimum(v, 0)
            pos += np.maximum(v, 0)
        ax.set_yticks(y, [sn[x] for x in d[name]])
        ax.invert_yaxis()
        ax.axvline(0, color="#9AA9BC", lw=1)
        ax.grid(axis="y", visible=False)
        ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v / 10000:,.0f}만"))
        ax.set_xlabel("매출 감소액을 원인별로 나눈 값")
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.16), ncol=3, frameon=False, fontsize=9)
        return _png(fig)
    if r.key == "R7":
        name = t.columns[0]
        sn = short_names(t[name].tolist(), 20)
        labels = [f"{sn[x]} · {v}" for x, v in zip(t[name], t["판정"])]
        fig, ax = plt.subplots(figsize=(7.2, 0.45 * len(t) + 1.0))
        y = np.arange(len(t))
        neg, pos = np.zeros(len(t)), np.zeros(len(t))
        for k, c, lab in (("광고 클릭 증감", C_MAIN, "광고 클릭"), ("자연 조회 증감", "#7CC4F2", "자연 조회")):
            v = t[k].to_numpy(dtype=float)
            ax.barh(y, v, left=np.where(v < 0, neg, pos), color=c, height=0.6, label=lab)
            neg += np.minimum(v, 0)
            pos += np.maximum(v, 0)
        ax.set_yticks(y, labels, fontsize=8.5)
        ax.invert_yaxis()
        ax.axvline(0, color="#9AA9BC", lw=1)
        ax.grid(axis="y", visible=False)
        ax.set_xlabel("조회 변화 = 광고 클릭 변화 + 자연 조회 변화")
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.16), ncol=2, frameon=False, fontsize=9)
        return _png(fig)
    if r.key == "R8":
        name = t.columns[0]
        per = r.facts.get("periods") or []
        val = [c for c in t.columns if c not in (name,)][0]
        fig, ax = plt.subplots(figsize=(7.2, 0.5 * len(t) * max(1, len(per)) * 0.7 + 1.0))
        y = np.arange(len(t))
        if per:
            h = 0.8 / len(per)
            for i, p in enumerate(per):
                ax.barh(y + i * h - 0.4 + h / 2, t[p].astype(float), height=h, color=C_MAIN if i == len(per) - 1 else C_LIGHT, label=p)
            ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.12), ncol=len(per), frameon=False, fontsize=9)
        else:
            ax.barh(y, t[val].astype(float), color=C_MAIN, height=0.6)
        ax.set_yticks(y, [str(x) for x in t[name]])
        ax.invert_yaxis()
        ax.grid(axis="y", visible=False)
        ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: f"{v / 10000:,.0f}만"))
        return _png(fig)
    if r.key == "R6":
        rows = r.facts["rows"]
        name = list(rows[0].keys())[0]
        sn = short_names([x[name] for x in rows], 20)
        cap = max(max(x["매출 순위"], x["판매량 순위"]) for x in rows)
        fig, ax = plt.subplots(figsize=(7.2, 0.45 * len(rows) + 0.8))
        for x in rows:
            y0, y1 = x["판매량 순위"], x["매출 순위"]
            c = C_GOOD if y1 < y0 else C_BAD if y1 > y0 else C_LIGHT
            ax.plot([0, 1], [y0, y1], color=c, lw=2.5, marker="o")
            ax.text(-0.04, y0, f"{sn[x[name]]} {y0}위", ha="right", va="center", fontsize=9)
            ax.text(1.04, y1, f"{y1}위 {sn[x[name]]}", ha="left", va="center", fontsize=9)
        ax.set_xlim(-1.1, 2.1)
        ax.set_ylim(cap + 0.7, 0.3)
        ax.set_xticks([0, 1], ["판매량 순위", "매출 순위"])
        ax.xaxis.tick_top()
        ax.set_yticks([])
        ax.grid(False)
        for s in ax.spines.values():
            s.set_visible(False)
        return _png(fig)
    if r.key in ("W1", "W2", "W3", "W4"):
        return _weekly_chart(r)
    return None


def _weekly_chart(r) -> bytes | None:
    """주간 심층 분석(W1~W4) 정적 차트."""
    man = lambda v: f"{v / 10000:,.0f}만"
    if r.key == "W1" and "W1_주차추이" in r.sheets:
        g = r.sheets["W1_주차추이"]
        fig, ax = plt.subplots(figsize=(7.2, 3.2))
        x = np.arange(len(g))
        ax.bar(x, g["판매가매출"], color=[C_MAIN if s == 0 else "#BFD9EE" for s in g["주차순번"]], width=0.6, label="판매가 매출")
        ax2 = ax.twinx()
        ax2.plot(x, g["광고후이익"], color=C_GOOD, marker="o", lw=2, label="광고 후 이익")
        ax.set_xticks(x, g["주차"])
        ax.yaxis.set_major_formatter(lambda v, _: man(v))
        ax2.yaxis.set_major_formatter(lambda v, _: man(v))
        ax2.grid(False)
        ax.set_title("주차별 매출(막대) · 광고 후 이익(선)", fontsize=10)
        return _png(fig)
    if r.key == "W2":
        t = r.table[~r.table["항목"].str.endswith("률")]
        vals = [float(str(v).rstrip("%")) for v in t["순매출 대비"]]
        return _png(_barh(t["항목"].tolist(), vals, C_BAD, lambda v: f"{v:.1f}%"))
    if r.key == "W3":
        f = r.facts
        lab = ["유입", "전환", "주문당 결제액"]
        val = [f["유입효과"], f["전환효과"], f["주문당 결제액효과"]]
        fig, ax = plt.subplots(figsize=(7.2, 2.4))
        y = np.arange(3)
        ax.barh(y, val, color=[C_GOOD if v >= 0 else C_BAD for v in val], height=0.55)
        ax.set_yticks(y, lab)
        ax.invert_yaxis()
        ax.axvline(0, color="#9AA9BC", lw=1)
        for i, v in enumerate(val):
            ax.text(v, i, f" {'+' if v >= 0 else '-'}{man(abs(v))} ", va="center", ha="left" if v >= 0 else "right", fontsize=9)
        ax.xaxis.set_major_formatter(lambda v, _: man(v))
        ax.set_title(f"매출 변화 {man(f['매출변화'])} 분해", fontsize=10)
        return _png(fig)
    if r.key == "W4" and "W4_상품" in r.sheets:
        d = r.sheets["W4_상품"].head(12)
        sn = short_names(d["상품명"].tolist(), 22)
        return _png(_barh([sn[x] for x in d["상품명"]], (d["판매가매출"] / 10000).tolist(), C_MAIN, lambda v: f"{v:,.0f}만"))
    return None


# ---------- 표 ----------
def _cell(v, col: str) -> str:
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return "-"
    if isinstance(v, (int, np.integer)):
        return f"{v:,}"
    if isinstance(v, (float, np.floating)):
        if any(k in col for k in ("율", "률", "비중", "대비")):
            if "증감" in col:
                return f"{v:+.0%}"
            if abs(v) <= 1.5:
                return f"{v:.1%}"
        return f"{v:,.0f}" if abs(v) >= 10 or float(v).is_integer() else f"{v:,.2f}"
    s = str(v)
    return s if len(s) <= 30 else s[:29] + "…"


class _PDF(FPDF):
    def normalize_text(self, text):  # 맑은 고딕에 없는 수학 빼기 기호(−) → 하이픈
        return super().normalize_text(text.replace("−", "-"))

    def footer(self):
        self.set_y(-12)
        self.set_font("ko", size=8)
        self.set_text_color(*SUB)
        self.cell(0, 6, f"자동 데이터 분석기 · {self.page_no()}", align="C")


def _box(pdf: _PDF, title: str, lines: list[str], bg, ink) -> None:
    if not lines:
        return
    pdf.set_fill_color(*bg)
    pdf.set_draw_color(*bg)
    x, y, w = pdf.l_margin, pdf.get_y(), pdf.epw
    pdf.set_font("ko", size=9.5)
    body = "\n".join(f"· {s}" for s in lines)
    h = 7 + pdf.multi_cell(w - 8, 5.2, body, dry_run=True, output="HEIGHT") + 4
    if y + h > pdf.page_break_trigger:
        pdf.add_page()
        y = pdf.get_y()
    pdf.rect(x, y, w, h, style="F", round_corners=True, corner_radius=3)
    pdf.set_xy(x + 4, y + 2.5)
    pdf.set_text_color(*ink)
    pdf.set_font("ko", size=10, style="B")
    pdf.cell(0, 5, title, new_x="LMARGIN", new_y="NEXT")
    pdf.set_x(x + 4)
    pdf.set_font("ko", size=9.5)
    pdf.multi_cell(w - 8, 5.2, body, new_x="LMARGIN", new_y="NEXT")
    pdf.set_y(y + h + 3)


def build(results, interp: dict, meta: dict) -> bytes:
    fp = _font_path()
    _setup_mpl(fp)
    pdf = _PDF(format="A4")
    pdf.add_font("ko", "", fp)
    bold = fp.replace("malgun.ttf", "malgunbd.ttf").replace("NanumGothic.ttf", "NanumGothicBold.ttf")
    pdf.add_font("ko", "B", bold if glob.glob(bold) else fp)
    pdf.set_auto_page_break(True, margin=16)
    pdf.set_margins(15, 15, 15)

    # 표지
    pdf.add_page()
    pdf.set_fill_color(*SKY_BG)
    pdf.rect(15, 15, pdf.epw, 42, style="F", round_corners=True, corner_radius=5)
    pdf.set_xy(22, 22)
    pdf.set_text_color(*SKY)
    pdf.set_font("ko", "B", 20)
    pdf.cell(0, 10, "데이터 분석 보고서", new_x="LMARGIN", new_y="NEXT")
    pdf.set_x(22)
    pdf.set_text_color(*INK)
    pdf.set_font("ko", size=10)
    info = f"{meta.get('format')} · {meta.get('rows', 0):,}행 · 작성 {date.today():%Y-%m-%d}"
    pdf.cell(0, 6, info, new_x="LMARGIN", new_y="NEXT")
    pdf.set_x(22)
    pdf.set_text_color(*SUB)
    files = ", ".join(meta.get("files", []))
    pdf.multi_cell(pdf.epw - 14, 5, f"파일: {files}" + (f"\n필터: {meta['filter']}" if meta.get("filter") else ""))
    pdf.set_y(64)
    pdf.set_text_color(*INK)
    pdf.set_font("ko", "B", 12)
    pdf.cell(0, 8, "한눈에 보기", new_x="LMARGIN", new_y="NEXT")
    for r in results:
        if not r.ok:
            continue
        t = interp.get(r.key + r.question) or {}
        first = (t.get("summary") or r.summary or [""])[0]
        pdf.set_font("ko", "B", 10)
        pdf.set_text_color(*SKY)
        pdf.multi_cell(0, 5.5, f"Q. {r.question}", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("ko", size=9.5)
        pdf.set_text_color(*INK)
        pdf.multi_cell(0, 5.2, f"   {first}", new_x="LMARGIN", new_y="NEXT")
        pdf.ln(1.5)

    # 결과별
    for r in results:
        pdf.add_page()
        pdf.set_text_color(*INK)
        pdf.set_font("ko", "B", 14)
        pdf.multi_cell(0, 8, r.question, new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("ko", size=9)
        pdf.set_text_color(*SUB)
        pdf.cell(0, 5, r.title, new_x="LMARGIN", new_y="NEXT")
        pdf.ln(2)
        if not r.ok:
            _box(pdf, "분석할 수 없음", r.summary, SKY_BG, INK)
            continue
        img = _chart(r)
        if img:
            w = pdf.epw
            from PIL import Image
            iw, ih = Image.open(io.BytesIO(img)).size
            h = w * ih / iw
            if h > 120:
                h, w = 120, 120 * iw / ih
            if pdf.get_y() + h > pdf.page_break_trigger:
                pdf.add_page()
            pdf.image(io.BytesIO(img), x=pdf.l_margin + (pdf.epw - w) / 2, w=w, h=h)
            pdf.ln(3)
        t = interp.get(r.key + r.question) or {}
        _box(pdf, "AI 해석" if t else "해석", t.get("summary", r.summary), SKY_BG, INK)
        _box(pdf, "할 일", t.get("actions", r.actions), MINT_BG, MINT_INK)
        cau = t.get("caution", r.caution)
        if getattr(r, "panels", None) is not None and r.panels.legend:
            cau = f"{cau} 차트 읽는 법: {r.panels.legend}".strip()
        if cau:
            pdf.set_font("ko", size=8.5)
            pdf.set_text_color(*SUB)
            pdf.multi_cell(0, 4.6, f"주의: {cau}", new_x="LMARGIN", new_y="NEXT")
            pdf.ln(2)
        diag = getattr(r, "diag", None)
        if diag is not None and not diag.empty:
            tab = diag.head(10).copy()
            tab["함께 볼 숫자"] = tab["함께 볼 숫자"].str.replace(" · ", chr(10))
            has_id = "쿠팡 검색 ID" in tab.columns
            if has_id:
                tab["쿠팡 검색 ID"] = tab["쿠팡 검색 ID"].str.replace(" · ", chr(10))
            cols = list(tab.columns)
            pdf.set_font("ko", size=9.5)
            pdf.set_text_color(*INK)
            pdf.cell(0, 6, "품목별 진단표", new_x="LMARGIN", new_y="NEXT")
            pdf.set_font("ko", size=7)
            widths = [26, 27, 17, 22, 25, 36, 33] if has_id else [30, 20, 26, 30, 42, 38]
            with pdf.table(col_widths=widths, text_align="LEFT", headings_style=_heading_style(),
                           line_height=3.9, borders_layout="HORIZONTAL_LINES", cell_fill_color=(250, 253, 255),
                           cell_fill_mode="ROWS") as table:
                table.row(["상품"] + (["쿠팡 검색 ID"] if has_id else []) + ["판정", "매출 변화", "핵심 근거", "함께 볼 숫자", "할 일"])
                for _, row in tab.iterrows():
                    table.row([str(row[c]).replace(chr(0x2212), "-") for c in cols])
            continue
        fixed = getattr(r, "bars", None) is not None      # 고정 질문 표: 글이 길어 숫자 칸이 좁아지지 않게
        tab = r.table.head(8 if fixed else 12)
        if getattr(r, "pdf", None):
            from .parts import shown
            tab = shown(tab[[c for c in r.pdf if c in tab.columns]], r.fmt)
        cols = list(tab.columns)[:8 if getattr(r, "pdf", None) else 7]
        if len(tab) and cols:
            cells = [[_cell(row[c], str(c)) for c in cols] for _, row in tab.iterrows()]
            wl = lambda s: sum(1.7 if ord(ch) > 0x1100 else 1 for ch in s)  # noqa: E731 한글은 더 넓게
            widths = [min(max([wl(str(c))] + [wl(x[i]) for x in cells]), 24 if fixed else 40) + (4 if fixed else 2) for i, c in enumerate(cols)]
            text_cols = [c in ("할 일", "확인할 것", "상품명", "캠페인", "키워드", "조치") or (len(cells[0][i]) > 1 and all(not ch.isdigit() for ch in cells[0][i][:2])) for i, c in enumerate(cols)]
            pdf.set_font("ko", size=7.5)
            pdf.set_text_color(*INK)
            with pdf.table(col_widths=widths, text_align=["LEFT" if tc else "RIGHT" for tc in text_cols],
                           headings_style=_heading_style(), line_height=4.6, borders_layout="HORIZONTAL_LINES",
                           cell_fill_color=(250, 253, 255), cell_fill_mode="ROWS") as table:
                table.row([str(c) for c in cols])
                for x in cells:
                    table.row(x)
    return bytes(pdf.output())


def _heading_style():
    from fpdf.fonts import FontFace
    return FontFace(emphasis="BOLD", color=(255, 255, 255), fill_color=SKY)
