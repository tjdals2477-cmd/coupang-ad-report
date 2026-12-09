"""자동 데이터 분석기 페이지 — 업로드 → 진단 → 질문 → 차트·해석 → 내보내기.

잠금은 app.py의 require_login이 맡는다. 세션·위젯 키는 다른 페이지와 겹치지 않게 aa_ 접두사.
"""
from __future__ import annotations

import hashlib
import json
from pathlib import Path

import pandas as pd
import streamlit as st

from analyzer import ai, combine, export_excel, export_pdf, formats, loader, profiler, recipes

APP_VERSION = "0.1.0"
st.markdown("""<style>
.card{background:#fff;border:1px solid #D3E8F7;border-radius:20px;padding:14px 18px;margin:4px 0;
      box-shadow:0 2px 12px rgba(46,143,216,.07)}
.k{color:#6A8299;font-size:13px}.v{font-size:18px;font-weight:700;color:#1E5F92;line-height:1.35}
.card,.sum,.act,.cau{word-break:keep-all;overflow-wrap:anywhere}
.sum{background:#EEF7FE;border-radius:18px;padding:14px 18px;line-height:1.75}
.act{background:#E9F8F4;border-radius:18px;padding:12px 18px;margin-top:10px;color:#13624F;line-height:1.7}
.cau{color:#7A8DA0;font-size:13px;margin-top:8px;padding-left:6px}
</style>""", unsafe_allow_html=True)


@st.cache_data(show_spinner=False, ttl=3600, max_entries=16)
def load_cached(name: str, data: bytes) -> list[loader.Sheet]:
    return loader.load(name, data)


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
st.header("1. 데이터 진단")
if len(groups) > 1:
    opts = [f"{g[0].label}" + (f" 외 {len(g) - 1}개 (같은 양식)" if len(g) > 1 else "") for g in groups]
    gi = st.radio("분석할 데이터", range(len(groups)), format_func=lambda i: opts[i], horizontal=True)
else:
    gi = 0
group = groups[gi]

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

# ---------- 2. 질문 ----------
st.header("2. 무엇이 궁금한가요?")
rule_qs = recipes.suggest(df, schema)
valid = tuple(sorted({q["recipe"] for q in rule_qs}))
top_table = None
if schema.group and (schema.amount or schema.quantity):
    top_table = recipes.group_totals(df, schema).sort_values(schema.amount or schema.quantity, ascending=False)
summary = profiler.ai_summary(df, profiler.profile(df, {x["name"]: x["role"] for x in cols}),
                              schema.format_label, [s.file for s in group], top_table)
data_key = hashlib.md5(json.dumps(summary, ensure_ascii=False, default=str).encode()).hexdigest()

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
        r = recipes.run(q["recipe"], df, schema, q.get("kind"))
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
            with st.expander("표 보기"):
                st.dataframe(r.table, hide_index=True, use_container_width=True)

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
