"""자동 데이터 분석기 페이지 — 업로드 → 진단 → 질문 → 차트·해석 → 내보내기.

잠금은 app.py의 require_login이 맡는다. 세션·위젯 키는 다른 페이지와 겹치지 않게 aa_ 접두사.
"""
from __future__ import annotations

import hashlib
import json
import sys
import threading
from pathlib import Path

import pandas as pd
import streamlit as st


def _reload_if_updated() -> None:
    """웹 앱은 새 코드가 올라와도 이미 읽어 둔 분석 모듈을 계속 쓴다. 그러면 새 파일과 옛 파일이 섞여 오류가 나므로,
    파일이 바뀌었으면 분석 모듈을 통째로 다시 읽고 옛 계산 결과도 비운다."""
    stamp = tuple(sorted((p.name, p.stat().st_mtime_ns) for p in (Path(__file__).resolve().parent.parent / "analyzer").glob("*.py")))
    with sys.__dict__.setdefault("_aa_lock", threading.Lock()):
        old = getattr(sys, "_aa_stamp", None)
        if old == stamp:
            return
        if old is not None:
            for k in [k for k in sys.modules if k == "analyzer" or k.startswith("analyzer.")]:
                del sys.modules[k]
            st.cache_data.clear()
        sys._aa_stamp = stamp


_reload_if_updated()

from analyzer.recipes import _man  # noqa: E402
from analyzer import ad_deep, ai, combine, export_excel, export_pdf, formats, link, loader, mart, parts, portfolio, profiler, recipes, weekly  # noqa: E402

APP_VERSION = "0.6.0"
st.markdown("""<style>
.card{background:#fff;border:1px solid #D3E8F7;border-radius:20px;padding:14px 18px;margin:4px 0;
      box-shadow:0 2px 12px rgba(46,143,216,.07);height:118px;display:flex;flex-direction:column;justify-content:center;overflow:hidden}
.k{color:#6A8299;font-size:13px;margin-bottom:2px}.v{font-size:17px;font-weight:700;color:#1E5F92;line-height:1.35}
.stats{display:grid;grid-template-columns:repeat(3,1fr);gap:6px;margin-top:4px}
.stats div{background:#F2F8FD;border-radius:12px;padding:4px 8px;text-align:center}
.stats .sk{display:block;color:#6A8299;font-size:11.5px}.stats .sv{display:block;font-size:15px;font-weight:700;color:#1E5F92;white-space:nowrap}
table.dg{width:100%;border-collapse:separate;border-spacing:0;font-size:13.5px;margin-top:6px;border:1px solid #D3E8F7;border-radius:16px;overflow:hidden}
table.dg th{background:#EAF5FD;color:#1E3A52;text-align:left;padding:9px 10px;font-weight:700;white-space:nowrap}
table.dg td{padding:9px 10px;border-top:1px solid #E6F1FA;vertical-align:top;word-break:keep-all;line-height:1.5}
table.dg td.nm{font-weight:600;color:#1E3A52;min-width:150px}
table.dg td.mo{white-space:nowrap}
table.dg .more div{color:#4F6A82;font-size:12.5px}
table.dg td.ids{min-width:190px}
table.dg td.ids div{font-family:Consolas,"D2Coding",monospace;font-size:12.5px;color:#1E5F92;white-space:nowrap}
table.dg td.ids .lb{display:inline-block;min-width:52px;font-family:inherit;font-size:11px;color:#6A8299}
table.dg td.ids div.on{font-family:inherit;font-size:11.5px;color:#6A8299;white-space:normal;padding-left:52px;margin-bottom:2px}
table.dg td.more{min-width:190px}
.bdg{display:inline-block;border-radius:999px;padding:2px 10px;font-weight:700;font-size:12.5px;white-space:nowrap}
.card,.sum,.act,.cau{word-break:keep-all;overflow-wrap:anywhere}
.sum{background:#EEF7FE;border-radius:18px;padding:14px 18px;line-height:1.75}
.act{background:#E9F8F4;border-radius:18px;padding:12px 18px;margin-top:10px;color:#13624F;line-height:1.7}
.cau{color:#7A8DA0;font-size:13px;margin-top:8px;padding-left:6px}
.head{background:#1E5F92;color:#fff;border-radius:18px;padding:14px 20px;font-size:17px;font-weight:700;line-height:1.5;word-break:keep-all}
.block-container{max-width:1600px !important}
.pf-head{font-size:17px;font-weight:700;color:#1E3A52;margin:6px 0 12px;line-height:1.5;word-break:keep-all}
.dc-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:10px;margin:4px 0 14px}
.dc{background:#fff;border:1px solid #E1ECF5;border-left:5px solid var(--c);border-radius:14px;padding:10px 12px;line-height:1.35}
.dc .t{font-size:12.5px;font-weight:700;color:var(--c)}
.dc .n{font-size:24px;font-weight:800;color:#1E3A52}.dc .n small{font-size:13px;font-weight:600;color:#6A8299;margin-left:2px}
.dc .s{font-size:12px;color:#4F6A82}.dc .up{color:#0F8A5F;font-weight:700}.dc .dn{color:#C0392B;font-weight:700}
.mix{display:flex;height:34px;border-radius:10px;overflow:hidden;margin:4px 0 4px;border:1px solid #E1ECF5}
.mix div{display:flex;align-items:center;justify-content:center;color:#fff;font-size:12px;font-weight:700;white-space:nowrap;overflow:hidden}
.mix-l{font-size:12px;color:#6A8299;margin-bottom:16px}
.ac-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(300px,1fr));gap:12px;margin:6px 0 10px}
.ac{background:#fff;border:1px solid #E1ECF5;border-top:4px solid var(--c);border-radius:16px;padding:12px 14px;display:flex;flex-direction:column;gap:6px;word-break:keep-all}
.ac .top{display:flex;justify-content:space-between;align-items:center}
.ac .rk{font-size:12px;color:#7A8DA0;font-weight:700}
.ac .nm{font-weight:700;color:#1E3A52;font-size:14.5px;line-height:1.4}
.ac .id{font-size:11px;color:#7A8DA0}
.ac .ef{font-size:22px;font-weight:800;color:#0F8A5F}.ac .ef small{font-size:12px;color:#6A8299;font-weight:600}
.ac .do{font-size:13.5px;color:#1E3A52;line-height:1.55}
.ac .why{font-size:12px;color:#6A8299;line-height:1.5}
.ac .ck{font-size:12.5px;background:#F2F8FD;border-radius:10px;padding:6px 9px;color:#1E5F92;margin-top:auto}
.shift{background:#FFF6E5;border-radius:18px;padding:12px 18px;margin-top:10px;color:#7A5A00;line-height:1.7;word-break:keep-all}
</style>""", unsafe_allow_html=True)


@st.cache_data(show_spinner=False, ttl=3600, max_entries=16)
def load_cached(name: str, data: bytes) -> list[loader.Sheet]:
    return loader.load(name, data)


@st.cache_data(show_spinner="광고 보고서 정리 중…", ttl=3600, max_entries=4)
def ads_prepared(sig: tuple, _groups) -> pd.DataFrame:
    parts = [link.prepare_ads(combine.stack(g)[0]) for g in _groups]
    return pd.concat(parts, ignore_index=True)


@st.cache_data(show_spinner=False, ttl=3600, max_entries=16)
def ai_suggest_cached(summary_json: str, valid: tuple) -> dict | None:
    return ai.suggest(json.loads(summary_json), set(valid))


@st.cache_data(show_spinner=False, ttl=3600, max_entries=16)
def ai_interpret_cached(question: str, facts_json: str, notes: tuple) -> dict | None:
    return ai.interpret(question, json.loads(facts_json), list(notes))


SAMPLES = Path(__file__).parent.parent / "samples"  # 로컬 전용 (레포 제외)


class _Local:
    """업로드 파일과 같은 모양(name, getvalue)의 로컬 파일."""
    def __init__(self, p: Path):
        self.name, self._p = p.name, p

    def getvalue(self) -> bytes:
        return self._p.read_bytes()


def show_fig(r, key: str) -> None:
    """차트 표시. 점을 줄인 산점도는 '전체 상품 보기' 토글로 전체 차트를 볼 수 있게."""
    fig = r.fig
    if getattr(r, "fig_all", None) is not None:
        if st.toggle("전체 상품 보기", key=f"aa_all_{key}", help="기본은 효율 상위·하위만 보여 줍니다. 켜면 매출 상위 상품까지 모두 찍습니다."):
            fig = r.fig_all
    st.plotly_chart(fig, use_container_width=True, config={"displaylogo": False})


def card(k: str, v: str) -> str:
    return f'<div class="card"><div class="k">{k}</div><div class="v">{v}</div></div>'


def stat_card(k: str, items: list[tuple[str, str]]) -> str:
    cells = "".join(f'<div><span class="sk">{a}</span><span class="sv">{b}</span></div>' for a, b in items)
    return f'<div class="card"><div class="k">{k}</div><div class="stats">{cells}</div></div>'


BADGE = {"대량 주문": ("#FFF4D6", "#7A5A00"), "판매 중단": ("#F1EFE8", "#444441"), "아이템위너": ("#FAECE7", "#993C1D"), "광고": ("#E3F0FC", "#185FA5"),
         "유입": ("#E3F0FC", "#185FA5"), "자연": ("#E1F5EE", "#0F6E56"), "상세": ("#FCEFD9", "#854F0B"),
         "전환": ("#FCEFD9", "#854F0B"), "주문당 결제액": ("#EEEDFE", "#3C3489")}


def diag_html(d: pd.DataFrame) -> str:
    from html import escape
    name = d.columns[0]
    has_id = "쿠팡 검색 ID" in d.columns
    head = "".join(f"<th>{c}</th>" for c in ["상품"] + (["쿠팡 검색 ID"] if has_id else []) +
                   ["판정", "매출 변화", "핵심 근거", "함께 볼 숫자", "할 일"])
    rows = []
    for _, x in d.iterrows():
        bg, fg = next((v for k, v in BADGE.items() if k in x["판정"]), ("#F1EFE8", "#444441"))
        more = "".join(f"<div>· {escape(m)}</div>" for m in str(x["함께 볼 숫자"]).split(" · ") if m)
        idc = ""
        if has_id:
            lines = []
            for m in str(x["쿠팡 검색 ID"]).split(" · "):
                if m.startswith("등록상품 "):
                    lines += [f'<div><span class="lb">등록상품</span> {escape(v)}</div>' for v in m[5:].split(", ")]
                elif m.startswith("옵션 "):
                    oid, _, on = m[3:].partition(" (")
                    lines.append(f'<div><span class="lb">옵션</span> {escape(oid)}</div>')
                    if on:
                        lines.append(f'<div class="on">{escape(on.rstrip(")"))}</div>')
                else:
                    lines.append(f"<div>{escape(m)}</div>")
            idc = '<td class="ids">' + "".join(lines) + "</td>"
        rows.append(f'<tr><td class="nm">{escape(str(x[name]))}</td>{idc}'
                    f'<td><span class="bdg" style="background:{bg};color:{fg}">{escape(x["판정"])}</span></td>'
                    f'<td class="mo">{escape(x["매출 변화"])}</td><td><b>{escape(x["핵심 근거"])}</b></td>'
                    f'<td class="more">{more}</td><td>{escape(x["할 일"])}</td></tr>')
    return f'<table class="dg"><tr>{head}</tr>{"".join(rows)}</table>'


# ---------- 광고 심층 분석 ----------
@st.cache_data(show_spinner="광고 데이터 정리 중…", ttl=3600, max_entries=4)
def ad_deep_prepared(sig: tuple, _groups) -> tuple[pd.DataFrame, int]:
    ad = pd.concat([ad_deep.prepare(combine.stack(g)[0]) for g in _groups], ignore_index=True)
    n = len(ad)
    if len(_groups) > 1:  # 같은 기간 파일을 두 번 올린 경우
        ad = ad.drop_duplicates().reset_index(drop=True)
    return ad, n - len(ad)


@st.cache_data(show_spinner=False, ttl=3600, max_entries=16)
def ai_ads_cached(ov_json: str, facts_json: str, be: float) -> dict | None:
    return ai.interpret_ads(json.loads(ov_json), json.loads(facts_json), be)


def render_ad_deep(ad_groups, use_ai: bool) -> None:
    sig = tuple((s.file, s.sheet, len(s.df)) for g in ad_groups for s in g)
    ad, dup = ad_deep_prepared(sig, ad_groups)
    ov = ad_deep.overview(ad)
    st.header("광고 심층 분석")
    st.caption("파일: " + ", ".join(dict.fromkeys(s.label for g in ad_groups for s in g))
               + (f" · 겹치는 행 {dup:,}개 제외" if dup else ""))
    c = st.columns(4)
    c[0].markdown(card("기간", f"{ov['from']} ~ {ov['to']}" if ov["from"] else "날짜 없음"), unsafe_allow_html=True)
    c[1].markdown(stat_card("광고비 · 매출", [("광고비", _man(ov["cost"])), ("매출", _man(ov["revenue"])),
                                            ("ROAS", f"{ov['roas_pct']:.0f}%")]), unsafe_allow_html=True)
    c[2].markdown(stat_card("클릭 · 주문", [("클릭", f"{ov['clicks']:,.0f}"), ("주문", f"{ov['orders']:,.0f}"),
                                          ("전환율", f"{ov['cvr']:.1%}")]), unsafe_allow_html=True)
    c[3].markdown(stat_card("단가", [("CPC", f"{ov['cpc']:,.0f}원"), ("캠페인", f"{ov['campaigns']}개"),
                                   ("행", f"{len(ad):,}")]), unsafe_allow_html=True)

    with st.form("aa_ad_form"):
        f = st.columns([1, 1, 2])
        be = f[0].number_input("손익분기 ROAS (%)", min_value=50, max_value=3000, step=10,
                               value=int(st.session_state.get("aa_be", 400)),
                               help="광고비를 써도 남는 게 0이 되는 ROAS. = 100 ÷ 광고 전 이익률(%). 예: 이익률 25% → 400%")
        mc = f[1].number_input("최소 클릭 (표본 기준)", min_value=1, max_value=200, step=1,
                               value=int(st.session_state.get("aa_minclk", 10)), help="이보다 클릭이 적은 키워드는 판정하지 않습니다.")
        keys = f[2].multiselect("분석 항목", list(ad_deep.CATALOG), default=list(ad_deep.CATALOG),
                                format_func=lambda k: f"{k} {ad_deep.CATALOG[k]}")
        with st.expander("이익률로 손익분기 ROAS 계산"):
            m = st.number_input("광고 전 이익률 (%) — 판매가에서 원가·수수료·배송비를 뺀 비율", 1.0, 90.0, 25.0, 0.5)
            st.caption(f"→ 손익분기 ROAS = 100 ÷ {m:g}% = **{100 / m * 100:,.0f}%** (위 칸에 넣어 주세요)")
        st.form_submit_button("적용", type="primary")
    st.session_state.aa_be, st.session_state.aa_minclk = be, mc

    results = ad_deep.run_all(ad, keys, float(be), int(mc))
    ok = [r for r in results if r.ok and r.key != "A7"]
    t = None
    if use_ai and ok:
        facts = {r.key: r.facts for r in ok}
        ov_j = json.dumps(ov, ensure_ascii=False, default=str)
        f_j = json.dumps(facts, ensure_ascii=False, default=str)
        with st.spinner("AI가 광고 결과를 해석하는 중…"):
            t = ai_ads_cached(ov_j, f_j, float(be))
        sent = st.session_state.setdefault("aa_sent", [])
        title = f"광고 심층 해석 · 손익분기 {be}%"
        if not any(x[0] == title for x in sent):
            sent.append((title, ai.ads_payload(ov, facts, float(be))))
        if t is None:
            st.caption("AI 해석을 받지 못해 규칙 해석으로 보여 줍니다.")

    interp = {}
    if t:
        st.markdown(f'<div class="head">{t["headline"]}</div>', unsafe_allow_html=True)
        if t.get("budget_shift"):
            st.markdown(f'<div class="shift"><b>광고비 재배분</b><div>{t["budget_shift"]}</div></div>', unsafe_allow_html=True)
        for r in list(results) + ([p1] if p1 is not None else []):
            if r.key in t["sections"]:
                interp[r.key + r.question] = t["sections"][r.key]
        if t.get("priorities"):
            pr = pd.DataFrame(t["priorities"]).rename(columns={"action": "할 일", "target": "대상", "why": "근거", "impact": "기대 효과"})
            pr.insert(0, "순위", range(1, len(pr) + 1))
            for r in results:
                if r.key == "A7":
                    interp[r.key + r.question] = {"summary": [t["headline"], t.get("budget_shift", "")],
                                                  "actions": [f"{x['대상']}: {x['할 일']}" for _, x in pr.iterrows()], "caution": ""}
                    r.sheets["A7_AI_우선순위"] = pr

    for r in results:
        with st.container(border=True):
            st.subheader(f"{r.key} · {r.question}")
            if not r.ok:
                st.warning(r.summary[0])
                continue
            x = interp.get(r.key + r.question, {})
            left, right = st.columns([3, 2]) if r.fig is not None else (None, st.container())
            if left is not None:
                with left:
                    st.plotly_chart(r.fig, use_container_width=True, config={"displaylogo": False})
            with right:
                lines = "".join(f"<div>· {y}</div>" for y in x.get("summary", r.summary) if y)
                st.markdown(f'<div class="sum"><b>{"AI 해석" if x else "규칙 해석"}</b>{lines}</div>', unsafe_allow_html=True)
                acts = x.get("actions", r.actions)
                if acts:
                    st.markdown('<div class="act"><b>할 일</b>' + "".join(f"<div>· {y}</div>" for y in acts) + "</div>",
                                unsafe_allow_html=True)
                cau = x.get("caution", r.caution)
                if cau:
                    st.markdown(f'<div class="cau">주의: {cau}</div>', unsafe_allow_html=True)
            if "A7_AI_우선순위" in r.sheets:
                st.markdown("**AI 우선순위**")
                st.dataframe(r.sheets["A7_AI_우선순위"], hide_index=True, use_container_width=True)
            with st.expander("표 보기 (전체 숫자)", expanded=r.key == "A7"):
                st.dataframe(r.table, hide_index=True, use_container_width=True)

    st.header("내보내기")
    meta = dict(format=f"쿠팡 광고 심층 분석 · 손익분기 ROAS {be}%", files=[s.file for g in ad_groups for s in g][:1],
                rows=len(ad), filter="")
    daily = ad_deep._agg(ad, "camp").reset_index().rename(columns={"camp": "캠페인", **ad_deep.RENAME})
    d1, d2 = st.columns(2)
    with d1:
        st.download_button("📗 엑셀 다운로드 (제외 키워드 시트 포함)", export_excel.build(results, daily, interp, meta),
                           file_name="광고_심층분석.xlsx", use_container_width=True,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with d2:
        try:
            psig = (sig, be, mc, tuple(keys), bool(t))
            if st.session_state.get("aa_ad_pdf_sig") != psig:
                with st.spinner("PDF 만드는 중…"):
                    st.session_state.aa_ad_pdf = export_pdf.build(results, interp, meta)
                st.session_state.aa_ad_pdf_sig = psig
            st.download_button("📄 PDF 보고서 다운로드", st.session_state.aa_ad_pdf, file_name="광고_심층분석.pdf",
                               mime="application/pdf", use_container_width=True)
        except Exception as e:
            st.warning(f"PDF를 만들지 못했습니다: {e}")
    if st.session_state.get("aa_sent"):
        with st.expander("AI에 보낸 내용 보기"):
            for title, body in st.session_state.aa_sent:
                st.markdown(f"**{title}**")
                st.code(body[:6000], language="json")


# ---------- 주간 심층 분석 (운영 성과 관리 패키지) ----------
@st.cache_data(show_spinner="주간 분석 패키지 읽는 중…", ttl=3600, max_entries=8)
def pack_cached(name: str, data: bytes):
    p = weekly.load_pack(data)
    return p, weekly.run_all(p)


@st.cache_data(show_spinner="분석 마트(DuckDB) 만드는 중…", ttl=3600, max_entries=4)
def mart_cached(packs: tuple, hists: tuple, base_name: str):
    """packs = ((이름, 바이트), …), hists = (바이트, …). 기준 패키지 범위로 선택과 집중(P1)을 계산."""
    loaded = [(n, weekly.load_pack(b)) for n, b in packs]
    m = mart.build(loaded, list(hists))
    try:
        p = dict(loaded)[base_name]
        accts = sorted(set(p.sheets["02_상품"]["계정"].astype(str)) | set(p.sheets["01_계정"]["계정"].astype(str)))
        a = p.sheets["01_계정"]
        as_of = pd.to_datetime(a.loc[a["주차순번"] == 0, "주차시작"].iloc[0]).date()
        try:
            p1 = portfolio.p1_portfolio(m, as_of, accts, p.account or "전체")
        except Exception as e:
            p1 = recipes._fail("P1", portfolio.QUESTION, f"계산 중 오류: {e}")
        return p1, m.summary(), m.export_bytes()
    finally:
        m.close()


@st.cache_data(show_spinner=False, ttl=3600, max_entries=16)
def ai_weekly_cached(meta_json: str, facts_json: str) -> dict | None:
    return ai.interpret_weekly(json.loads(meta_json), json.loads(facts_json))


def _fmt_table(t: pd.DataFrame) -> pd.DataFrame:
    t = t.copy()
    for c in t.columns:
        if pd.api.types.is_float_dtype(t[c]) or pd.api.types.is_integer_dtype(t[c]):
            t[c] = t[c].map(lambda v: "" if pd.isna(v) else f"{v:,.0f}")
    return t


P_COLOR = {"히어로 지키기": "#1E5F92", "히어로 경보": "#C0392B", "육성": "#0F8A5F", "발굴": "#6C5CC4", "개선": "#C77C00",
           "축소·정리": "#8a2d2d", "유지": "#7A8DA0"}


def _badge(x: str) -> str:
    c = P_COLOR.get(x, "#7A8DA0")
    return f'<span class="bdg" style="background:{c}1A;color:{c}">{x}</span>'


PIPE = ["히어로 지키기", "히어로 경보", "육성", "발굴", "개선", "축소·정리", "유지"]


def _pipe(stt: pd.DataFrame) -> pd.DataFrame:
    return stt.assign(_o=stt["결정"].map({k: i for i, k in enumerate(PIPE)})).sort_values("_o")


def _decision_cards(stt: pd.DataFrame) -> str:
    out = []
    for _, r in _pipe(stt).iterrows():
        c = P_COLOR.get(r["결정"], "#7A8DA0")
        ch = ""
        if pd.notna(r["지난주상품수"]):
            d = int(r["상품수"] - r["지난주상품수"])
            ch = (f"<span class='up'>▲{d}</span>" if d > 0 else f"<span class='dn'>▼{-d}</span>" if d < 0 else "") + (" 지난주 대비" if d else "지난주와 같음")
        act = f"할 일 {int(r['할일수'])} · 주 +{_man(r['효과합'])}" if r["할일수"] else "할 일 없음"
        out.append(f"<div class='dc' style='--c:{c}'><div class='t'>{r['결정']}</div>"
                   f"<div class='n'>{int(r['상품수'])}<small>개</small></div>"
                   f"<div class='s'>매출 {r['매출비중']*100:.1f}% · 이익 {_man(r['4주광고후이익'])}</div>"
                   f"<div class='s'>{ch}</div><div class='s'>{act}</div></div>")
    return "<div class='dc-grid'>" + "".join(out) + "</div>"


def _mix_bar(stt: pd.DataFrame) -> str:
    seg = []
    x = _pipe(stt[stt["매출비중"] > 0])
    for _, r in x.iterrows():
        w = r["매출비중"] * 100
        c = P_COLOR.get(r["결정"], "#7A8DA0")
        lab = f"{r['결정']} {w:.0f}%" if w >= 9 else (f"{w:.0f}%" if w >= 3 else "")
        seg.append(f"<div style='width:{w:.2f}%;background:{c}' title='{r['결정']} {w:.1f}%'>{lab}</div>")
    return ("<div style='font-size:13px;font-weight:700;color:#1E3A52'>최근 4주 매출 구성</div>"
            f"<div class='mix'>{''.join(seg)}</div><div class='mix-l'>"
            + " ".join(f"<span style='white-space:nowrap;margin-right:12px'><span style='display:inline-block;width:10px;height:10px;"
                       f"border-radius:3px;background:{P_COLOR.get(r['결정'], '#7A8DA0')};margin-right:4px'></span>"
                       f"{r['결정']} {r['매출비중']*100:.1f}%</span>" for _, r in x.iterrows()) + "</div>")


def _spark(vals, color: str = "#1E5F92", w: int = 96, h: int = 30) -> str:
    """판매량 추세 미니 그래프 (SVG). 오래된 주 → 기준 주."""
    try:
        v = [float(x) for x in vals]
    except Exception:
        return ""
    if len(v) < 2:
        return ""
    hi = max(v) or 1
    pts = [(i * (w - 6) / (len(v) - 1) + 3, h - 4 - (x / hi) * (h - 8)) for i, x in enumerate(v)]
    path = " ".join(f"{x:.1f},{y:.1f}" for x, y in pts)
    lx, ly = pts[-1]
    return (f"<div title='주별 판매량: {' → '.join(f'{x:,.0f}' for x in v)}' style='text-align:right'>"
            f"<svg width='{w}' height='{h}'><polyline points='{path}' fill='none' stroke='{color}' stroke-width='2' "
            f"stroke-linejoin='round'/><circle cx='{lx:.1f}' cy='{ly:.1f}' r='3' fill='{color}'/></svg>"
            f"<div style='font-size:10.5px;color:#7A8DA0'>판매량 {v[0]:,.0f}→{v[-1]:,.0f}</div></div>")


def _action_cards(v: pd.DataFrame) -> str:
    out = []
    for _, r in v.iterrows():
        c = P_COLOR.get(r["결정"], "#7A8DA0")
        out.append(f"<div class='ac' style='--c:{c}'><div class='top'>{_badge(r['결정'])}<span class='rk'>#{r['순위']}</span></div>"
                   f"<div class='nm'>{r['상품명']}<div class='id'>{r.get('ID', '')}</div></div>"
                   f"<div style='display:flex;justify-content:space-between;align-items:flex-end'>"
                   f"<div class='ef'>+{_man(r['효과'])}<small> /주 추정</small></div>{_spark(r.get('추세'), c)}</div>"
                   f"<div class='do'>{r['할일']}</div><div class='why'>근거: {r['근거']}</div>"
                   f"<div class='ck'>✔ 다음 주 확인: {r['확인']}</div></div>")
    return "<div class='ac-grid'>" + "".join(out) + "</div>"


def render_portfolio(p1, msum: dict, mbytes: bytes, scope: str, base: str) -> None:
    with st.container(border=True):
        st.subheader(f"P1 · 선택과 집중 — {portfolio.QUESTION}")
        st.caption(f"분석 마트: 이력 {msum['주수']}주 ({msum['처음']} ~ {msum['마지막']}) · 상품 {msum['상품수']:,}개 · "
                   f"계정 {', '.join(msum['계정'])}. 이력이 길수록 판정이 정확해집니다.")
        if not p1.ok:
            st.warning(p1.summary[0])
            return
        pl = getattr(p1, "plan", pd.DataFrame())
        stt = getattr(p1, "stats", pd.DataFrame())
        tr0 = getattr(p1, "trans", pd.DataFrame())
        # 한 줄 방향
        head = []
        if len(stt):
            hero = stt[stt["결정"].isin(["히어로 지키기", "히어로 경보"])]
            if len(hero):
                head.append(f"히어로 {int(hero['상품수'].sum())}개가 매출 {hero['매출비중'].sum()*100:.0f}%")
        if len(pl):
            head.append(f"다음 주 할 일 {len(pl)}개 · 추정 주 +{_man(pl['효과'].sum())}")
        if len(tr0):
            head.append(f"승격 {int((tr0[''] == '▲').sum())} · 강등 {int((tr0[''] == '▼').sum())}")
        if head:
            st.markdown(f'<div class="pf-head">{" · ".join(head)}</div>', unsafe_allow_html=True)
        if len(stt):
            st.markdown(_decision_cards(stt), unsafe_allow_html=True)
            st.markdown(_mix_bar(stt), unsafe_allow_html=True)
        if len(pl):
            st.markdown("#### 다음 주 할 일 — 추정 효과(이익) 큰 순")
            kinds = ["전체"] + [k for k in portfolio.ORDER if k in set(pl["결정"])]
            k = st.segmented_control("결정", kinds, default="전체", key="aa_plan_kind", label_visibility="collapsed")
            v = pl if not k or k == "전체" else pl[pl["결정"] == k]
            st.markdown(_action_cards(v.head(6)), unsafe_allow_html=True)
            with st.expander(f"할 일 전체 표 ({len(v)}개)", expanded=False):
                rows = "".join(
                    f"<tr><td>{r['순위']}</td><td>{_badge(r['결정'])}</td><td class='nm'>{r['상품명']}"
                    f"<div style='font-size:11.5px;color:#6A8299;font-weight:400'>{r.get('ID', '')}</div></td>"
                    f"<td style='min-width:230px'>{r['할일']}</td><td style='min-width:170px'>{r['근거']}</td>"
                    f"<td class='mo'>{_man(r['효과'])}</td><td style='min-width:140px'>{r['확인']}</td></tr>"
                    for _, r in v.iterrows())
                st.markdown("<div style='overflow-x:auto'><table class='dg'><tr><th>#</th><th>결정</th><th>상품</th><th>할 일</th><th>근거</th>"
                            f"<th>효과/주</th><th>다음 주 확인</th></tr>{rows}</table></div>", unsafe_allow_html=True)
        with st.expander("판정 요약 (규칙)", expanded=False):
            st.markdown("".join(f"<div>· {y}</div>" for y in p1.summary), unsafe_allow_html=True)
        tr = getattr(p1, "trans", pd.DataFrame())
        if len(tr):
            st.markdown(f"#### 단계 이동 — 지난주 대비 승격 {int((tr[''] == '▲').sum())} · 강등 {int((tr[''] == '▼').sum())}")
            if getattr(p1, "fig_flow", None) is not None:
                st.plotly_chart(p1.fig_flow, use_container_width=True, config={"displaylogo": False})
                st.caption("초록 = 승격, 빨강 = 강등. 단계가 바뀐 상품만 그립니다.")
            with st.expander(f"승격·강등 상품 목록 {len(tr)}개", expanded=False):
                t = tr.copy()
                t["지난주"] = t["지난주"].map(_badge)
                t["이번 주"] = t["이번 주"].map(_badge)
                rows = "".join(f"<tr><td style='color:{'#0F8A5F' if r[''] == '▲' else '#C0392B'}'>{r['']}</td>"
                               f"<td class='nm'>{r['상품명']}</td><td style='white-space:nowrap'>{r['지난주']} → {r['이번 주']}</td><td>{r['근거']}</td></tr>"
                               for _, r in t.iterrows())
                st.markdown(f"<div style='overflow-x:auto'><table class='dg'><tr><th></th><th>상품</th><th>단계</th><th>근거</th></tr>{rows}</table></div>",
                            unsafe_allow_html=True)
        show_fig(p1, "P1")
        st.markdown(f'<div class="cau">판정 기준: {p1.caution}</div>', unsafe_allow_html=True)
        b = p1.table.copy()
        kinds = ["전체"] + [k for k in portfolio.ORDER if k in set(b["결정"])]
        k2 = st.segmented_control("보드", kinds, default="전체", key="aa_board_kind", label_visibility="collapsed")
        if k2 and k2 != "전체":
            b = b[b["결정"] == k2]
        first = ["결정", "상품명", "판매량 추세", "근거", "문제"]
        b = b[[c for c in first if c in b] + [c for c in b.columns if c not in first]]
        b["4주 매출"] = b["4주 매출"].map(_man)
        b["판매량"] = b["판매량"].map(lambda x: f"{x:,.0f}")
        st.markdown(f"**선택과 집중 보드** — 유지를 뺀 {len(b)}개")
        st.dataframe(b, hide_index=True, use_container_width=True,
                     column_config={"판매량 추세": st.column_config.LineChartColumn("판매량 추세", help="오래된 주 → 기준 주 (상품마다 자기 범위로 그려 모양만 비교)")})
        st.download_button("🗄️ 분석 이력 받기 (.duckdb) — 다음 주에 패키지와 같이 올리세요", mbytes,
                           file_name=f"분석이력_{scope}_{base}.duckdb", mime="application/octet-stream",
                           use_container_width=True, key="aa_mart_dl")


def render_weekly(f, use_ai: bool, packs=(), hists=()) -> None:
    try:
        p, results = pack_cached(f.name, f.getvalue())
    except Exception as e:
        st.error(f"{f.name}: 주간 분석 패키지를 읽지 못했습니다 ({e})")
        return
    try:
        p1, msum, mbytes = mart_cached(tuple((x.name, x.getvalue()) for x in packs) or ((f.name, f.getvalue()),),
                                       tuple(h.getvalue() for h in hists), f.name)
    except Exception as e:
        st.error(f"분석 마트를 만들지 못했습니다 ({e})")
        p1, msum, mbytes = None, None, None
    g = weekly.acct_total(p)
    b = g[g["주차순번"] == 0].iloc[0]
    st.header(f"주간 심층 분석 · {p.account or '전체'} · {p.base}")
    st.caption(f"파일: {f.name} · 비교 {p.n}주 ({p.weeks[0]} ~ {p.weeks[-1]}) · " + p.info.get("계정별 마지막 자료", ""))
    pv = g[g["주차순번"] == -1]
    pv = pv.iloc[0] if len(pv) else None
    chg = (lambda col: weekly._sgn(weekly._chg(b[col], pv[col]))) if pv is not None else (lambda col: "-")
    c = st.columns(4)
    c[0].markdown(stat_card("매출", [("판매가", _man(b["판매가매출"])), ("전주 대비", chg("판매가매출")), ("판매량", f"{b['판매량']:,.0f}")]),
                  unsafe_allow_html=True)
    c[1].markdown(stat_card("이익", [("광고 후", _man(b["광고후이익"])), ("전주 대비", chg("광고후이익")),
                                   ("영업이익", _man(b["영업이익"]) if pd.notna(b["영업이익"]) else "-")]), unsafe_allow_html=True)
    c[2].markdown(stat_card("광고", [("광고비", _man(b["광고비"])), ("광고비율", weekly._pct(b["광고비율"])), ("전주 대비", chg("광고비"))]),
                  unsafe_allow_html=True)
    c[3].markdown(stat_card("유입 · 전환", [("조회", f"{b['조회']:,.0f}"), ("전환율", weekly._pct(b["구매전환율"], 2)),
                                          ("주문당 결제액", f"{b['주문당 결제액']:,.0f}" if pd.notna(b["주문당 결제액"]) else "-")]), unsafe_allow_html=True)

    ok = [r for r in results if r.ok] + ([p1] if p1 is not None and p1.ok else [])
    t = None
    if use_ai and ok:
        meta = {"계정": p.account, "기준주": p.base, "전주": p.prev, "비교주수": p.n, "주의": p.notes}
        facts = {r.key: r.facts for r in ok}
        m_j, f_j = json.dumps(meta, ensure_ascii=False), json.dumps(facts, ensure_ascii=False, default=str)
        with st.spinner("AI가 주간 결과를 해석하는 중…"):
            t = ai_weekly_cached(m_j, f_j)
        sent = st.session_state.setdefault("aa_sent", [])
        title = f"주간 해석 · {p.account} · {p.base}"
        if not any(x[0] == title for x in sent):
            sent.append((title, ai.weekly_payload(meta, facts)))
        if t is None:
            st.caption("AI 해석을 받지 못해 규칙 해석으로 보여 줍니다.")
    interp = {}
    if t:
        st.markdown(f'<div class="head">{t["headline"]}</div>', unsafe_allow_html=True)
        for r in list(results) + ([p1] if p1 is not None else []):
            if r.key in t["sections"]:
                interp[r.key + r.question] = t["sections"][r.key]
        if t.get("priorities"):
            pr = pd.DataFrame(t["priorities"]).rename(columns={"action": "할 일", "target": "대상", "why": "근거", "impact": "기대 효과"})
            pr.insert(0, "순위", range(1, len(pr) + 1))
            st.markdown("**다음 주 우선순위 (AI)**")
            st.dataframe(pr, hide_index=True, use_container_width=True)
            results[0].sheets["AI_우선순위"] = pr

    if p1 is not None:
        x = interp.get("P1" + portfolio.QUESTION)
        if x and x.get("summary"):
            st.markdown('<div class="act"><b>AI 해석 · 선택과 집중</b>' + "".join(f"<div>· {y}</div>" for y in x["summary"]) + "</div>",
                        unsafe_allow_html=True)
        render_portfolio(p1, msum, mbytes, p.account or "전체", str(p.base).replace(" ", ""))
        st.markdown("### 근거 — 계정·손익·원인·상품")

    for r in results:
        with st.container(border=True):
            st.subheader(f"{r.key} · {weekly.CATALOG[r.key]} — {r.question}")
            if not r.ok:
                st.warning(r.summary[0])
                continue
            x = interp.get(r.key + r.question, {})
            left, right = st.columns([3, 2])
            with left:
                show_fig(r, r.key)
            with right:
                lines = "".join(f"<div>· {y}</div>" for y in x.get("summary", r.summary) if y)
                st.markdown(f'<div class="sum"><b>{"AI 해석" if x else "규칙 해석"}</b>{lines}</div>', unsafe_allow_html=True)
                acts = x.get("actions", r.actions)
                if acts:
                    st.markdown('<div class="act"><b>할 일</b>' + "".join(f"<div>· {y}</div>" for y in acts) + "</div>",
                                unsafe_allow_html=True)
                cau = x.get("caution", r.caution)
                if cau:
                    st.markdown(f'<div class="cau">주의: {cau}</div>', unsafe_allow_html=True)
            if "W4_급상승" in r.sheets:
                up = r.sheets["W4_급상승"].copy()
                st.markdown(f"**판매량 급상승 상품 {len(up)}개** — 매출이 작아도 판매량이 갑자기 늘어난 상품 (잠재력 순)")
                pots = ["전체"] + list(dict.fromkeys(up["잠재력"]))
                pk = st.segmented_control("잠재력", pots, default="전체", key="aa_rise_pot", label_visibility="collapsed")
                if pk and pk != "전체":
                    up = up[up["잠재력"] == pk]
                for c in ("광고비율", "광고 후 이익률"):
                    up[c] = up[c].map(lambda v: weekly._pct(v))
                up["배수"] = up["배수"].map(lambda v: "신규" if pd.isna(v) else f"{v:.1f}배")
                up["판매량 증가"] = up["판매량 증가"].map(lambda v: f"+{v:,.0f}")
                up["판매가매출"] = up["판매가매출"].map(_man)
                st.dataframe(up, hide_index=True, use_container_width=True)
            with st.expander("표 보기 (전체 숫자)", expanded=r.key == "W1"):
                st.dataframe(_fmt_table(r.table), hide_index=True, use_container_width=True)

    st.header("내보내기")
    meta = dict(format=f"주간 심층 분석 · {p.account} · {p.base} · 비교 {p.n}주", files=[f.name], rows=len(p.sheets["02_상품"]), filter="")
    results = ([p1] if p1 is not None and p1.ok else []) + list(results)
    d1, d2 = st.columns(2)
    with d1:
        st.download_button("📗 엑셀 다운로드", export_excel.build(results, p.sheets["01_계정"], interp, meta),
                           file_name=f"주간심층분석_{p.account}_{p.base}.xlsx", use_container_width=True,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with d2:
        try:
            psig = (f.name, len(f.getvalue()), bool(t), len(hists), len(packs))
            if st.session_state.get("aa_wk_pdf_sig") != psig:
                with st.spinner("PDF 만드는 중…"):
                    st.session_state.aa_wk_pdf = export_pdf.build(results, interp, meta)
                st.session_state.aa_wk_pdf_sig = psig
            st.download_button("📄 PDF 보고서 다운로드", st.session_state.aa_wk_pdf, file_name=f"주간심층분석_{p.account}_{p.base}.pdf",
                               mime="application/pdf", use_container_width=True)
        except Exception as e:
            st.warning(f"PDF를 만들지 못했습니다: {e}")
    if st.session_state.get("aa_sent"):
        with st.expander("AI에 보낸 내용 보기"):
            for title, body in st.session_state.aa_sent:
                st.markdown(f"**{title}**")
                st.code(body[:6000], language="json")


# ---------- 고정 질문 15개 (운영 성과 관리 '분석기용 받기') ----------
@st.cache_data(show_spinner=False, ttl=3600, max_entries=32)
def file_kind(name: str, data: bytes) -> tuple[str, str]:
    """('pack'|'part'|'view'|'', 보기용 엑셀이면 어느 탭인지)"""
    if not name.lower().endswith(".xlsx"):
        return "", ""
    if parts.is_part(data):
        return "part", ""
    if weekly.is_pack(data):
        return "pack", ""
    v = parts.view_only_kind(data)
    return ("view", v) if v else ("", "")


@st.cache_data(show_spinner="분석기용 파일 읽는 중…", ttl=3600, max_entries=16)
def part_cached(name: str, data: bytes) -> parts.Bundle:
    return parts.load_part(data, name)


@st.cache_data(show_spinner=False, ttl=3600, max_entries=8)
def pack_bundle_cached(name: str, data: bytes) -> parts.Bundle | None:
    return parts.from_pack(weekly.load_pack(data), name)


@st.cache_data(show_spinner="고정 질문 계산 중…", ttl=3600, max_entries=16)
def questions_cached(sig: tuple, ch: str, _b, _p1):
    res, p1 = parts.run_all(_b, ch, _p1)
    bd, why = parts.board(_b, res, p1)
    return res, bd, why


@st.cache_data(show_spinner="엑셀 만드는 중…", ttl=3600, max_entries=8)
def questions_excel(sig: tuple, ch: str, _results, _data, _interp, meta: dict) -> bytes:
    return export_excel.build(_results, _data, _interp, meta)


WIDE = {"할 일", "다음 주 할 일", "근거", "설명", "확인할 것", "방문자 추세", "전환율 추세", "ID"}


def show_table(t: pd.DataFrame, fmt: dict | None = None, hl: dict | None = None, key: str | None = None) -> None:
    """숫자는 숫자로 두고 보이는 모양만 꾸민다 → 열 제목을 누르면 크기순으로 정렬된다. hl = {열: 강조할 행 번호}"""
    fmt, t = fmt or {}, t.reset_index(drop=True)
    num = [c for c in t.columns if c in fmt or pd.api.types.is_numeric_dtype(t[c])]
    s = t.style.format({c: (lambda v, k=fmt.get(c, ""): parts.fmt_value(v, k)) for c in num})
    for c, ix in (hl or {}).items():
        if c in t.columns and ix:
            s = s.map(lambda _: "background-color:#FBE3DC;color:#8a2d2d;font-weight:700", subset=pd.IndexSlice[list(ix), [c]])
    cfg = {c: st.column_config.Column(width="large") for c in t.columns if c in WIDE}
    if "상품명" in t.columns and len(t.columns) > 8:
        cfg["상품명"] = st.column_config.Column(width="medium", pinned=True)
    st.dataframe(s, hide_index=True, use_container_width=True, column_config=cfg, key=key)


def _chart(fig, key: str) -> None:
    st.plotly_chart(fig, use_container_width=True, config={"displaylogo": False}, key=key)


@st.fragment
def stage_view(r, key: str) -> None:
    """T1 전용: 볼 상품을 고르고, 상품 하나의 유입 → 장바구니 → 결제를 주차별로 본다."""
    x, (now, was) = r.stage, r.span
    modes = parts.t1_modes(x)
    m = st.segmented_control("볼 상품", modes, default=modes[0], key=f"aa_t1_mode_{key}") or modes[0]
    v = parts.t1_rows(x, m)
    p = parts.t1_panels(v, now, was)
    _chart(parts.panels_fig(p), f"aa_t1_fig_{key}")
    st.markdown(f'<div class="cau">{p.legend}</div>', unsafe_allow_html=True)
    st.markdown("**상품 하나 자세히 보기**")
    order = [*v.index, *[k for k in x.sort_values("조회", ascending=False).index if k not in set(v.index)]]
    k = st.selectbox("상품", order, key=f"aa_t1_item_{key}_{m}", label_visibility="collapsed",
                     format_func=lambda i: f"{x.at[i, '상품명']} · {x.at[i, 'acct']}" + ("" if x.at[i, "s"] == "막힘 없음" else f" · {x.at[i, 's']} 막힘"))
    q, w = x.loc[k], r.weekly[r.weekly["key"] == k]
    left, right = st.columns(2)
    with left:
        _chart(parts.item_fig(w), f"aa_t1_one_{key}")
        if w["추정"].any():
            st.caption("빗금 = 월 단위 인사이트를 날짜로 나눈 추정 주")
    with right:
        st.dataframe(parts.item_steps(q, now, was), hide_index=True, use_container_width=True, key=f"aa_t1_steps_{key}")
        st.caption(f"장바구니율 = 담은 수 ÷ 방문자 · 결제율 = 주문 ÷ 담은 수 · 전환율 = 주문 ÷ 조회 · 비교 상품 = {q['ref']}의 중앙값")
        st.markdown(f'<div class="act"><b>{"막힌 단계: " + q["s"] if q["s"] != "막힘 없음" else "막힌 단계 없음"}</b><div>· {q["why"]}</div>' + (f'<div>· {q["fix"]}</div>' if q["fix"] else "") + "</div>", unsafe_allow_html=True)


@st.fragment
def pick_view(r, key: str) -> None:
    """S4 전용: 상품 하나의 이익 변화 원인."""
    title, items = r.pick
    k = st.selectbox(title, list(items), key=f"aa_pick_{key}")
    q = items[k]
    _chart(parts.waterfall(q["was"], q["now"], q["a"], q["e"], q["z"]), f"aa_pick_fig_{key}")


def _sig(b: parts.Bundle) -> tuple:
    return (*b.key, tuple(sorted(b.made.items())), tuple(b.files))


def render_board(bd: pd.DataFrame, why: str) -> None:
    with st.container(border=True):
        st.subheader("상품별 역할 · 막힌 단계 · 할 일 한 가지")
        if bd.empty:
            st.info(why)
            return
        st.markdown(f'<div class="pf-head">다음 주 할 일 {len(bd)}개 · 추정 효과 큰 순</div>', unsafe_allow_html=True)
        kinds = ["전체", *[k for k in [*portfolio.ORDER, "판매 기록 없음"] if k in set(bd["역할"])]]
        k = st.segmented_control("역할", kinds, default="전체", key="aa_q_role", label_visibility="collapsed")
        v = bd if not k or k == "전체" else bd[bd["역할"] == k]
        cards = v.head(6).rename(columns={"역할": "결정", "다음 주 할 일": "할일", "예상 효과/주": "효과", "확인 기준": "확인"})
        cards["근거"] = "막힌 단계 " + cards["막힌 단계"] + " · 광고 " + cards["광고 판정"] + " · 4주 이익 " + cards["4주 광고 후 이익"].map(_man)
        st.markdown(_action_cards(cards), unsafe_allow_html=True)
        with st.expander(f"전체 표 ({len(v)}개)", expanded=False):
            show_table(v)
        st.caption("상품마다 가장 먼저 할 일 하나만 골랐습니다. 효과는 추정치이고, 주 1,000원보다 작은 일은 뺐습니다.")


def render_question(r, interp: dict, key: str = "") -> None:
    with st.container(border=True):
        st.subheader(f"{r.key} · {r.question}")
        if not r.ok:
            (st.error if getattr(r, "error", False) else st.warning)(r.summary[0])
            return
        x = interp.get(r.key + r.question, {})
        lines = "".join(f"<div>· {y}</div>" for y in x.get("summary", r.summary) if y)
        box = f'<div class="sum"><b>{"AI 설명" if x else "결론"}</b>{lines}</div>'
        acts = x.get("actions", r.actions)
        act = '<div class="act" style="margin-top:0"><b>다음 주 할 일</b>' + "".join(f"<div>· {y}</div>" for y in acts) + "</div>" if acts else ""
        cau = f'<div class="cau">주의: {r.caution}</div>' if r.caution else ""
        pan = getattr(r, "panels", None)
        if pan is not None:          # 지표를 나란히 놓은 차트는 폭을 다 쓴다: 결론 → 차트 → 근거 표
            if act:
                left, right = st.columns(2)
                left.markdown(box, unsafe_allow_html=True)
                right.markdown(act, unsafe_allow_html=True)
            else:
                st.markdown(box, unsafe_allow_html=True)
            if getattr(r, "stage", None) is not None:
                stage_view(r, key)
            else:
                _chart(r.fig, f"aa_q_fig_{r.key}")
                st.markdown(f'<div class="cau">{pan.legend}</div>', unsafe_allow_html=True)
            st.markdown(cau, unsafe_allow_html=True)
        elif r.fig is None:
            st.markdown(box + act + cau, unsafe_allow_html=True)
        else:
            left, right = st.columns([3, 2])
            with left:
                _chart(r.fig, f"aa_q_fig_{r.key}")
            with right:
                st.markdown(box + act.replace(' style="margin-top:0"', "") + cau, unsafe_allow_html=True)
            if getattr(r, "pick", None):
                pick_view(r, key)
        if len(r.table):
            with st.expander(f"근거 표 ({len(r.table)}개 상품·항목 · {len(r.table.columns)}개 지표)", expanded=False):
                st.caption("열 제목을 누르면 크기순으로 정렬됩니다.")
                show_table(r.table, getattr(r, "fmt", None), getattr(r, "hl", None))
        extra = getattr(r, "extra", None)
        if extra:
            with st.expander(f"{extra[0]} ({len(extra[1])}개)", expanded=False):
                show_table(extra[1])


def render_questions(bundles: list, use_ai: bool, p1_of: dict | None = None) -> None:
    """bundles: 계정·기준 주·주수가 같은 것끼리 이미 합친 묶음. p1_of: 묶음 키 → 주간 화면의 역할 판정."""
    if len(bundles) > 1:
        st.info("계정·기준 주·주수가 다른 파일이 섞여 있어 합치지 않았습니다. 볼 묶음을 골라 주세요.")
        i = st.radio("분석할 묶음", range(len(bundles)), horizontal=True, key="aa_q_bundle",
                     format_func=lambda j: f"{bundles[j].account} · {bundles[j].base} · {bundles[j].n}주 ({', '.join(bundles[j].parts)})")
    else:
        i = 0
    b = bundles[min(i, len(bundles) - 1)]
    st.header(f"고정 질문 · {b.account} · {b.base}")
    st.caption(f"파일: {', '.join(b.files)} · {b.n}주 자료 (비교: 최근 {b.n // 2}주와 그 전 {b.n // 2}주)")
    for x in b.notes:
        st.caption("ℹ️ " + x)
    lack = [k for k in parts.KINDS if k not in b.parts]
    st.markdown(" ".join(f"<span class='bdg' style='background:{'#E1F5EE' if k in b.parts else '#F1EFE8'};color:{'#0F6E56' if k in b.parts else '#6b6a64'}'>"
                         f"{'✓' if k in b.parts else '○'} {k}</span>" for k in parts.KINDS), unsafe_allow_html=True)
    if lack:
        st.caption(f"운영 성과 관리의 {' · '.join(lack)} 탭에서도 '분석기용 받기'를 눌러 같이 올리면 상품별 할 일을 한 표로 합쳐 드립니다.")
    chs = parts.channels(b)
    ch = "전체"
    if len(chs) > 2:
        ch = st.segmented_control("채널", chs, default=b.channel if b.channel in chs else "전체", key=f"aa_q_ch_{b.account}_{b.start}_{b.n}") or "전체"
    sig = _sig(b)
    p1 = (p1_of or {}).get(b.key) if ch == "전체" else None
    res, bd, why = questions_cached((*sig, p1 is not None), ch, b, p1)
    render_board(bd, why)

    interp: dict = {}
    for tab, k in zip(st.tabs(b.parts), b.parts):
        with tab:
            rs = [r for key, r in res.items() if parts.PART_OF[key[0]] == k]
            facts = parts.slim_facts({r.key: r for r in rs})
            if use_ai and facts and st.toggle("AI 설명 보기", key=f"aa_q_ai_{k}", help="규칙으로 계산한 요약과 상위 4줄만 보냅니다. 숫자와 판정은 바뀌지 않습니다."):
                meta = {"계정": b.account, "기준주": b.base, "비교주수": b.n, "채널": ch, "탭": k}
                with st.spinner("AI가 설명을 쓰는 중…"):
                    t = ai_weekly_cached(json.dumps(meta, ensure_ascii=False), json.dumps(facts, ensure_ascii=False, default=str))
                if t is None:
                    st.caption("AI 설명을 받지 못해 규칙 결론으로 보여 줍니다.")
                else:
                    st.markdown(f'<div class="head">{t["headline"]}</div>', unsafe_allow_html=True)
                    interp.update({r.key + r.question: t["sections"][r.key] for r in rs if r.key in t["sections"]})
            for r in rs:
                render_question(r, interp, f"{b.account}_{b.start}_{b.n}_{ch}")

    st.header("내보내기")
    out = list(res.values())
    if len(bd):
        out = [recipes.Result("B0", "상품별 역할 · 막힌 단계 · 할 일 한 가지", "세 파트를 합친 다음 주 할 일", None, bd.drop(columns="ID"), {},
                              [f"{q['순위']}. {q['상품명'][:40]} [{q['역할']}] {q['다음 주 할 일']}" for _, q in bd.head(8).iterrows()], [], "", sheets={"다음주할일": bd})] + out
    meta = dict(format=f"고정 질문 · {b.account} · {b.base} · {b.n}주 · 채널 {ch}", files=b.files, rows=sum(len(x) for x in b.sheets.values()), filter="")
    name = f"고정질문_{b.account}_{b.start}_{b.n}주" + ("" if ch == "전체" else f"_{ch}")
    d1, d2 = st.columns(2)
    esig = (*sig, tuple(sorted(interp)))
    with d1:
        st.download_button("📗 엑셀 다운로드", questions_excel(esig, ch, out, b.sheets["자료상태"], interp, meta), file_name=name + ".xlsx", use_container_width=True,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="aa_q_xl")
    with d2:
        have = st.session_state.get("aa_q_pdf_sig") == (esig, ch)
        if not have and st.button("📄 PDF 보고서 만들기", use_container_width=True, key="aa_q_pdf_go"):
            try:
                with st.spinner("PDF 만드는 중…"):
                    st.session_state.aa_q_pdf = export_pdf.build(out, interp, meta)
                st.session_state.aa_q_pdf_sig = (esig, ch)
                have = True
            except Exception as e:
                st.warning(f"PDF를 만들지 못했습니다: {e}")
        if have:
            st.download_button("📄 PDF 보고서 다운로드", st.session_state.aa_q_pdf, file_name=name + ".pdf", mime="application/pdf", use_container_width=True, key="aa_q_pdf_dl")


# ---------- 사이드바 ----------
with st.sidebar:
    st.subheader("📊 자동 데이터 분석기")
    ok, why = ai.available()
    st.caption(f"AI 해석: {'켜짐 · ' + why if ok else '꺼짐 (' + why + ') — 규칙 기반으로 동작'}")
    use_ai = st.toggle("AI 사용", value=ok, disabled=not ok,
                       help="민감한 자료는 끄면 규칙 기반으로만 분석합니다. 켜져 있어도 원본 행은 보내지 않습니다.")
    files = st.file_uploader("엑셀·CSV (여러 개 가능)", type=["xlsx", "xlsm", "xls", "csv", "tsv", "duckdb"],
                             accept_multiple_files=True)
    # 로컬 전용: samples/ 폴더가 있으면 바로 불러오기 (레포에는 올리지 않음)
    if SAMPLES.exists() and not files:
        picks = st.multiselect("샘플 불러오기 (로컬)", sorted(p.name for p in SAMPLES.iterdir() if p.is_file()))
        files = [_Local(SAMPLES / p) for p in picks]
    st.caption(f"v{APP_VERSION}")

if not files:
    st.header("파일을 올려 주세요")
    st.markdown("**운영 성과 관리에서 왔다면** 상품 손익 · 트래픽 분석 · 광고 점검 탭의 **분석기용 받기** 파일 3개를 한꺼번에 올려 주세요. "
                "고정 질문 15개와 상품별 할 일이 바로 나옵니다. 1개만 올려도 그 탭의 질문 5개를 봅니다.")
    st.markdown("다른 파일은 양식이 자유입니다. 같은 양식 파일 여러 개(예: 지난달·이번 달)는 자동으로 합치고 기간 비교도 합니다.")
    st.stop()

# 운영 성과 관리 '주간 분석 패키지'는 전용 화면으로
hists = [f for f in files if f.name.lower().endswith(".duckdb")]
files = [f for f in files if not f.name.lower().endswith(".duckdb")]
kind_of = [file_kind(f.name, f.getvalue()) for f in files]
packs = [f for f, k in zip(files, kind_of) if k[0] == "pack"]
part_files = [f for f, k in zip(files, kind_of) if k[0] == "part"]
views = [(f, k[1]) for f, k in zip(files, kind_of) if k[0] == "view"]
if views:
    st.warning("보기용 엑셀이라 고정 질문에 쓸 수 없습니다: " + ", ".join(f"{f.name} ({k})" for f, k in views)
               + ". 주별 자료가 들어 있는 **분석기용 받기** 파일을 올려 주세요. 같은 탭의 '엑셀' 버튼 옆에 있습니다.")
    files = [f for f, k in zip(files, kind_of) if k[0] != "view"]
    if not files:
        st.stop()
if packs or part_files:
    rest = [f.name for f, k in zip(files, kind_of if not views else [k for k in kind_of if k[0] != "view"]) if not k[0]]
    if rest:
        st.caption(f"운영 성과 관리 파일이 아닌 {len(rest)}개는 이번 화면에서 쓰지 않았습니다: {', '.join(rest)}")
    bundles = []
    for f in part_files:
        try:
            bundles.append(part_cached(f.name, f.getvalue()))
        except Exception as e:
            st.error(f"{f.name}: 읽지 못했습니다 — {e}")
    if packs:
        pi = len(packs) - 1 if len(packs) > 1 else 0
        if len(packs) > 1:
            st.caption("패키지 여러 개는 분석 마트에 모두 쌓이고, 고른 패키지의 기준 주로 분석합니다.")
            pi = st.radio("기준 패키지", range(len(packs)), index=pi, format_func=lambda i: packs[i].name, horizontal=True, key="aa_pack")
        try:
            pb = pack_bundle_cached(packs[pi].name, packs[pi].getvalue())
        except Exception:
            pb = None      # 패키지를 못 읽는 이유는 주간 화면이 알려 준다
        if pb is not None:
            same = [x for x in bundles if x.key == pb.key]
            bundles = [x for x in bundles if x.key != pb.key] + [pb]
            if same:
                st.caption("같은 주의 주간 분석 패키지가 있어 분석기용 파일 대신 패키지 자료를 씁니다. 내용은 같습니다.")
        mode = st.segmented_control("화면", ["고정 질문 15개", "주간 심층 분석"], default="고정 질문 15개" if bundles else "주간 심층 분석", key="aa_q_mode") or "주간 심층 분석"
        if mode == "주간 심층 분석":
            render_weekly(packs[pi], use_ai, packs, hists)
            st.stop()
        if not bundles:
            st.info("이 패키지는 고정 질문이 생기기 전에 받은 파일입니다. 운영 성과 관리에서 주간 분석 패키지를 다시 받거나, 각 탭의 '분석기용 받기' 파일을 올려 주세요.")
            st.stop()
        p1_of = {}
        if pb is not None:
            try:
                p1_of[pb.key] = mart_cached(tuple((x.name, x.getvalue()) for x in packs), tuple(h.getvalue() for h in hists), packs[pi].name)[0]
            except Exception:
                pass       # 이력을 못 읽으면 이 파일만으로 역할을 판정
        merged = parts.merge(bundles)
        render_questions(sorted(merged, key=lambda x: pb is not None and x.key == pb.key, reverse=True), use_ai, p1_of)
        st.stop()
    if bundles:
        render_questions(parts.merge(bundles), use_ai)
    st.stop()
if hists and not files:
    st.header("분석 이력만 올라왔습니다")
    st.markdown("이번 주 **주간 분석 패키지(.xlsx)** 를 같이 올려 주세요. 이력은 패키지와 합쳐서 판정합니다.")
    st.stop()

# ---------- 1. 진단 ----------
sheets: list[loader.Sheet] = []
for f in files:
    try:
        sheets += load_cached(f.name, f.getvalue())
    except Exception as e:
        st.error(f"{f.name}: 읽지 못했습니다 ({e})")
if not sheets:
    st.stop()

groups = combine.group_sheets(sheets)
ad_groups = [g for g in groups if link.is_ads(g[0].df)]
main_groups = [g for g in groups if not link.is_ads(g[0].df)] or groups
if ad_groups:
    mode = st.radio("분석 모드", ["광고 심층 분석", "일반 분석"], horizontal=True, key="aa_mode",
                    help="광고 보고서(Wing 원본 또는 ⑤ 광고보고서 .xlsm)를 올리면 캠페인 손익·지면·키워드·교차 전환·일자·전환 지연을 깊게 봅니다. "
                         "판매 파일과 연결하려면 '일반 분석'.")
    if mode == "광고 심층 분석":
        render_ad_deep(ad_groups, use_ai)
        st.stop()
st.header("1. 데이터 진단")
if len(main_groups) > 1:
    opts = [f"{g[0].label}" + (f" 외 {len(g) - 1}개 (같은 양식)" if len(g) > 1 else "") for g in main_groups]
    gi = st.radio("분석할 데이터", range(len(main_groups)), format_func=lambda i: opts[i], horizontal=True)
else:
    gi = 0
group = main_groups[gi]
if ad_groups and main_groups is not groups:
    st.caption(f"광고 보고서 {sum(len(g) for g in ad_groups)}개는 아래 '판매 + 광고 연결'에서 함께 씁니다.")

labels = None
if len(group) > 1:
    with st.expander("기간 이름 (앞 = 이전, 뒤 = 최근)", expanded=False):
        labels = [st.text_input(s.label, combine.period_label(s.file), key=f"aa_lab{gi}{i}") for i, s in enumerate(group)]
df_all, period = combine.stack(group, labels)

cols = formats.apply_known_roles(df_all, profiler.profile(df_all))
auto = formats.build_schema(df_all, cols, period)

c = st.columns(4)
c[0].markdown(card("인식한 양식", auto.format_label), unsafe_allow_html=True)
c[1].markdown(card("파일", f"{len(group)}개" + (" → 합산" if period else "")), unsafe_allow_html=True)
c[2].markdown(card("행 수", f"{len(df_all):,}"), unsafe_allow_html=True)
dropped = sum(s.dropped_total_rows for s in group)
c[3].markdown(card("자동 제외", f"총계 행 {dropped}개"), unsafe_allow_html=True)
auto.notes = list(dict.fromkeys(n for s in group for n in s.notes)) + auto.notes
for n in auto.notes:
    st.caption("· " + n)

names = list(df_all.columns)


def pick(label: str, default: str | None, allow_none: bool = True, key: str = "") -> str | None:
    opts = (["(없음)"] if allow_none else []) + names
    idx = opts.index(default) if default in opts else 0
    v = st.selectbox(label, opts, index=idx, key=key)
    return None if v == "(없음)" else v


with st.expander("분석 기준 열 · 열 역할 (자동 판별, 고칠 수 있음)"):
    a = st.columns(3)
    with a[0]:
        g_col = pick("상품(묶음) 열", auto.group, False, "aa_g")
        i_col = pick("옵션(하위 항목) 열", auto.item, key="aa_i")
    with a[1]:
        amt = pick("금액 열", auto.amount, key="aa_a")
        qty = pick("수량 열", auto.quantity, key="aa_q")
    with a[2]:
        vw = pick("조회 열", auto.views, key="aa_v")
        od = pick("주문 열", auto.orders, key="aa_o")
    role_df = pd.DataFrame([{"열": x["name"], "역할": profiler.ROLES.get(x["role"], x["role"]),
                             "고유값": x["unique"], "빈칸": x["nulls"]} for x in cols])
    st.dataframe(role_df, hide_index=True, use_container_width=True, height=260)

schema = formats.Schema(**{**auto.as_dict(), "group": g_col, "item": i_col, "amount": amt, "quantity": qty,
                           "views": vw, "orders": od})
schema.notes = auto.notes

f1, f2 = st.columns([1, 2])
text_cols = [x["name"] for x in cols if x["role"] in ("group", "category", "item", "text")]
with f1:
    fcol = st.selectbox("필터 열 (선택)", ["(필터 없음)"] + text_cols,
                        index=(1 + text_cols.index(schema.group)) if schema.group in text_cols else 0)
with f2:
    fval = st.text_input("포함 단어 (예: 브랜드명)", "") if fcol != "(필터 없음)" else ""
df = df_all
filter_desc = ""
if fval:
    df = df_all[df_all[fcol].astype(str).str.contains(fval, case=False, na=False, regex=False)]
    filter_desc = f"{fcol}에 '{fval}' 포함 → {len(df):,}행"
    st.caption(filter_desc)
if df.empty:
    st.warning("필터 결과가 없습니다.")
    st.stop()

# ---------- 판매 + 광고 연결 ----------
linked, link_sig = None, ""
if ad_groups and main_groups is not groups:
    st.subheader("판매 + 광고 연결")
    if not (schema.period and schema.views and link.option_col(df_all)):
        st.caption("연결하려면 판매 파일이 '옵션 ID'와 '조회'가 있는 옵션별 인사이트이고, 기간이 2개 이상이어야 합니다.")
    elif st.toggle("광고 보고서 연결", value=True, key="aa_link_on"):
        sig = tuple((s.file, s.sheet, len(s.df)) for g in ad_groups for s in g)
        ads = ads_prepared(sig, ad_groups)
        periods = [str(p) for p in pd.unique(df_all[schema.period])]
        rng0 = link.default_ranges(periods, ads)
        if not rng0:
            st.warning("광고 보고서에서 날짜를 찾지 못했습니다.")
        else:
            if not all(link.month_of(p) for p in periods):
                st.caption("판매 기간 이름에 'N월'이 없어 광고 기간을 마지막 날부터 30일씩으로 잡았습니다. 판매 파일 기간에 맞게 고쳐 주세요.")
            rc = st.columns(len(periods))
            rng = {}
            for i, p in enumerate(periods):
                v = rc[i].date_input(f"{p} ↔ 광고 기간", value=rng0[p], key=f"aa_rng{i}", format="YYYY-MM-DD")
                if isinstance(v, (tuple, list)) and len(v) == 2:
                    rng[p] = (v[0], v[1])
            if len(rng) == len(periods):
                linked = link.link(df_all, df, schema, ads, rng)
                link_sig = str(sorted((k, str(v)) for k, v in rng.items()))
            if linked is not None:
                lt = linked.table.groupby("기간", sort=False)[["광고 노출", "광고 클릭", "광고비", "광고 매출"]].sum()
                k = st.columns(4)
                k[0].markdown(card("연결률 (광고 노출 기준)", f"{linked.match_imp:.0%}"), unsafe_allow_html=True)
                for j, (pname, row) in enumerate(lt.iterrows()):
                    if j < 3:
                        roas = row["광고 매출"] / row["광고비"] if row["광고비"] else 0
                        k[j + 1].markdown(stat_card(f"{pname} 광고", [("노출", f"{row['광고 노출'] / 10000:,.0f}만"),
                                                                     ("광고비", f"{row['광고비'] / 10000:,.0f}만"),
                                                                     ("ROAS", f"{roas:.0%}")]), unsafe_allow_html=True)
                if linked.match_imp < 0.8:
                    st.warning("광고 노출의 20% 이상이 판매 파일 옵션과 연결되지 않았습니다. 같은 계정·기간 파일인지 확인해 주세요.")

# ---------- 2. 질문 ----------
st.header("2. 무엇이 궁금한가요?")
rule_qs = recipes.suggest(df, schema, linked)
valid = tuple(sorted({q["recipe"] for q in rule_qs}))
top_table = None
if schema.group and (schema.amount or schema.quantity):
    top_table = recipes.group_totals(df, schema).sort_values(schema.amount or schema.quantity, ascending=False)
summary = profiler.ai_summary(df, profiler.profile(df, {x["name"]: x["role"] for x in cols}),
                              schema.format_label, [s.file for s in group], top_table)
data_key = hashlib.md5((json.dumps(summary, ensure_ascii=False, default=str) + link_sig).encode()).hexdigest()

if st.session_state.get("aa_data_key") != data_key:
    st.session_state.update(aa_data_key=data_key, aa_questions=None, aa_results=None, aa_interp={}, aa_sent=[])

if st.session_state.aa_questions is None:
    qs, desc = rule_qs, ""
    if use_ai and valid:
        with st.spinner("AI가 데이터를 보고 질문을 고르는 중…"):
            out = ai_suggest_cached(json.dumps(summary, ensure_ascii=False, default=str), valid)
        st.session_state.aa_sent.append(("질문 제안", ai.suggest_payload(summary)))
        if out:
            qs, desc = out["questions"], out.get("dataset_description", "")
    st.session_state.aa_questions = [dict(q, on=i < 3) for i, q in enumerate(qs)]
    st.session_state.aa_desc = desc

if st.session_state.get("aa_desc"):
    st.info(st.session_state.aa_desc)

for i, q in enumerate(st.session_state.aa_questions):
    meta = recipes.CATALOG[q["recipe"]]
    q["on"] = st.checkbox(f"**{q['question']}**  ·  {meta['chart']}", value=q["on"], key=f"aa_q{data_key}{i}",
                          help=q.get("reason"))

nq1, nq2 = st.columns([4, 1])
with nq1:
    new_q = st.text_input("직접 질문 (예: 지난달보다 줄어든 상품은?)", key="aa_newq", label_visibility="collapsed",
                          placeholder="직접 질문 입력 (예: 지난달보다 줄어든 상품은?)")
with nq2:
    if st.button("질문 추가", use_container_width=True) and new_q:
        m = recipes.match_question(new_q)
        if m and m["recipe"] in valid:
            st.session_state.aa_questions.append(dict(m, on=True))
            st.rerun()
        else:
            st.warning("이 데이터로 답할 수 있는 분석을 찾지 못했어요. 다른 말로 물어봐 주세요.")

# ---------- 3. 결과 ----------
if st.button("분석하기", type="primary"):
    chosen = [q for q in st.session_state.aa_questions if q["on"]]
    res = []
    for q in chosen:
        r = recipes.run(q["recipe"], df, schema, q.get("kind"), linked=linked)
        r.question = q["question"]
        res.append(r)
    st.session_state.aa_results = res

results = st.session_state.get("aa_results")
if results:
    st.header("3. 차트와 해석")
    for r in results:
        with st.container(border=True):
            st.subheader(r.question)
            if not r.ok:
                st.warning(r.summary[0])
                continue
            key = r.key + r.question
            t = st.session_state.aa_interp.get(key)
            if t is None and use_ai:
                with st.spinner("해석 작성 중…"):
                    fj = json.dumps(r.facts, ensure_ascii=False, default=str)
                    t = ai_interpret_cached(r.question, fj, tuple(schema.notes))
                st.session_state.aa_sent.append((f"해석 · {r.question}", ai.interpret_payload(r.question, r.facts, schema.notes)))
                st.session_state.aa_interp[key] = t or {}
            t = t or {}
            left, right = st.columns([3, 2])
            with left:
                if r.fig is not None:
                    st.plotly_chart(r.fig, use_container_width=True, config={"displaylogo": False})
            with right:
                src = "AI 해석" if t else "규칙 해석"
                lines = "".join(f"<div>· {x}</div>" for x in t.get("summary", r.summary))
                st.markdown(f'<div class="sum"><b>{src}</b>{lines}</div>', unsafe_allow_html=True)
                acts = t.get("actions", r.actions)
                if acts:
                    st.markdown('<div class="act"><b>할 일</b>' + "".join(f"<div>· {x}</div>" for x in acts) + "</div>",
                                unsafe_allow_html=True)
                cau = t.get("caution", r.caution)
                if cau:
                    st.markdown(f'<div class="cau">주의: {cau}</div>', unsafe_allow_html=True)
            diag = getattr(r, "diag", None)
            if diag is not None and not diag.empty:
                st.markdown("**품목별 진단표** — 판정 · 근거 · 할 일을 한 줄에", help="핵심 근거 = 판정을 내린 결정적 숫자, 함께 볼 숫자 = 같이 확인할 지표")
                st.markdown(diag_html(diag), unsafe_allow_html=True)
            with st.expander("표 보기 (전체 숫자)"):
                tv, _ = export_excel.with_ids(r.table.reset_index(drop=True), r)
                idcols = [c for c in tv.columns if export_excel.ID_COL.search(str(c))]
                for c in idcols:
                    tv[c] = tv[c].map(export_excel._id_text)
                st.dataframe(tv, hide_index=True, use_container_width=True,
                             column_config={c: st.column_config.TextColumn(c, help="복사해서 쿠팡 Wing 검색창에 붙여 넣기") for c in idcols})

    # ---------- 4. 내보내기 ----------
    st.header("4. 내보내기")
    meta = dict(format=schema.format_label, files=[s.file for s in group], rows=len(df), filter=filter_desc)
    d1, d2 = st.columns(2)
    with d1:
        xls = export_excel.build(results, df, st.session_state.aa_interp, meta)
        st.download_button("📗 엑셀 다운로드", xls, file_name="자동분석_결과.xlsx", use_container_width=True,
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with d2:
        try:
            sig = (id(results), len(st.session_state.aa_interp), filter_desc)
            if st.session_state.get("aa_pdf_sig") != sig:  # 결과가 바뀔 때만 다시 만든다
                with st.spinner("PDF 만드는 중…"):
                    st.session_state.aa_pdf = export_pdf.build(results, st.session_state.aa_interp, meta)
                st.session_state.aa_pdf_sig = sig
            pdf = st.session_state.aa_pdf
            st.download_button("📄 PDF 보고서 다운로드", pdf, file_name="자동분석_보고서.pdf", mime="application/pdf",
                               use_container_width=True)
        except Exception as e:  # 글꼴 등 환경 문제는 이유만 보여 준다
            st.warning(f"PDF를 만들지 못했습니다: {e}")

if st.session_state.get("aa_sent"):
    with st.expander("AI에 보낸 내용 보기"):
        for title, body in st.session_state.aa_sent:
            st.markdown(f"**{title}**")
            st.code(body[:6000], language="json")
