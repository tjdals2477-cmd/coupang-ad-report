"""자동 데이터 분석기 페이지 — 업로드 → 진단 → 질문 → 차트·해석 → 내보내기.

잠금은 app.py의 require_login이 맡는다. 세션·위젯 키는 다른 페이지와 겹치지 않게 aa_ 접두사.
"""
from __future__ import annotations

import hashlib
import json
from pathlib import Path

import pandas as pd
import streamlit as st

from analyzer.recipes import _man
from analyzer import ad_deep, ai, combine, export_excel, export_pdf, formats, link, loader, profiler, recipes

APP_VERSION = "0.2.0"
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


def card(k: str, v: str) -> str:
    return f'<div class="card"><div class="k">{k}</div><div class="v">{v}</div></div>'


def stat_card(k: str, items: list[tuple[str, str]]) -> str:
    cells = "".join(f'<div><span class="sk">{a}</span><span class="sv">{b}</span></div>' for a, b in items)
    return f'<div class="card"><div class="k">{k}</div><div class="stats">{cells}</div></div>'


BADGE = {"대량 주문": ("#FFF4D6", "#7A5A00"), "판매 중단": ("#F1EFE8", "#444441"), "아이템위너": ("#FAECE7", "#993C1D"), "광고": ("#E3F0FC", "#185FA5"),
         "유입": ("#E3F0FC", "#185FA5"), "자연": ("#E1F5EE", "#0F6E56"), "상세": ("#FCEFD9", "#854F0B"),
         "전환": ("#FCEFD9", "#854F0B"), "객단가": ("#EEEDFE", "#3C3489")}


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
        for r in results:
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


# ---------- 사이드바 ----------
with st.sidebar:
    st.subheader("📊 자동 데이터 분석기")
    ok, why = ai.available()
    st.caption(f"AI 해석: {'켜짐 · ' + why if ok else '꺼짐 (' + why + ') — 규칙 기반으로 동작'}")
    use_ai = st.toggle("AI 사용", value=ok, disabled=not ok,
                       help="민감한 자료는 끄면 규칙 기반으로만 분석합니다. 켜져 있어도 원본 행은 보내지 않습니다.")
    files = st.file_uploader("엑셀·CSV (여러 개 가능)", type=["xlsx", "xlsm", "xls", "csv", "tsv"],
                             accept_multiple_files=True)
    # 로컬 전용: samples/ 폴더가 있으면 바로 불러오기 (레포에는 올리지 않음)
    if SAMPLES.exists() and not files:
        picks = st.multiselect("샘플 불러오기 (로컬)", sorted(p.name for p in SAMPLES.iterdir() if p.is_file()))
        files = [_Local(SAMPLES / p) for p in picks]
    st.caption(f"v{APP_VERSION}")

if not files:
    st.header("파일을 올려 주세요")
    st.markdown("양식은 자유입니다. 같은 양식 파일 여러 개(예: 지난달·이번 달)는 자동으로 합치고 기간 비교도 합니다.")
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
