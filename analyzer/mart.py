"""분석 마트 (DuckDB) — 주간 분석 패키지를 상품×주 테이블로 쌓는다.

- 테이블·열 이름은 영문 snake_case (빅쿼리로 그대로 옮길 수 있게).
- 여러 패키지·이전 이력 파일(.duckdb)을 합칠 수 있다. 같은 (주차, 계정)은 새 패키지가 덮어쓴다.
- 이력 파일은 export_bytes()로 내려받아 다음 주에 패키지와 같이 올린다.
"""
from __future__ import annotations

import os
import tempfile
from datetime import datetime

import duckdb
import pandas as pd

from .weekly import Pack, item_key

SCHEMA_VERSION = 2  # 2: fact_item_week.mkt_spend (외부 마케팅비)

# 패키지 시트 열 → 마트 열
ACCT_MAP = {"판매가매출": "gross_sales", "순매출": "net_sales", "원가": "cogs", "판매수수료": "commission",
            "물류비": "logistics", "기타비용": "other_cost", "공헌이익": "contribution", "광고비": "ad_spend",
            "광고후이익": "profit_after_ad", "디스플레이·기타": "display_cost", "영업이익": "op_profit",
            "판매량": "units", "주문수": "orders", "방문자": "visitors", "조회": "views", "장바구니": "carts",
            "인사이트주문": "insight_orders"}
ITEM_MAP = {"판매가매출": "gross_sales", "순매출": "net_sales", "판매량": "units", "주문수": "orders", "원가": "cogs",
            "판매수수료": "commission", "물류비": "logistics", "공헌이익": "contribution", "광고비": "ad_spend",
            "광고전환매출": "ad_sales", "광고후이익": "profit_after_ad", "마케팅비": "mkt_spend"}
TRAF_MAP = {"방문자": "visitors", "조회": "views", "장바구니": "carts", "주문": "insight_orders",
            "광고노출": "ad_impr", "광고클릭": "ad_clicks"}
ADITEM_MAP = {"광고비": "ad_spend", "노출": "impr", "클릭": "clicks", "전환매출": "ad_sales",
              "직접전환매출": "direct_sales", "광고이익": "ad_profit"}
CAMP_MAP = {"광고비": "ad_spend", "노출": "impr", "클릭": "clicks", "전환매출": "ad_sales", "직접전환매출": "direct_sales",
            "주문": "orders", "광고이익": "ad_profit"}
KW_MAP = {"광고비": "ad_spend", "노출": "impr", "클릭": "clicks", "주문": "orders", "전환매출": "ad_sales",
          "광고이익": "ad_profit"}
ID_MAP = {"등록상품ID": "product_id", "옵션ID": "option_id", "SKU ID": "sku_id", "이카운트 코드": "ecount_code", "품목ID": "item_id"}

DDL = """
CREATE TABLE IF NOT EXISTS meta (k VARCHAR PRIMARY KEY, v VARCHAR);
CREATE TABLE IF NOT EXISTS packs (loaded_at TIMESTAMP, generated_at VARCHAR, scope VARCHAR, base_week DATE, n_weeks INTEGER, file VARCHAR);
CREATE TABLE IF NOT EXISTS fact_account_week (
  week_start DATE, week_label VARCHAR, account VARCHAR, channel VARCHAR,
  gross_sales DOUBLE, net_sales DOUBLE, cogs DOUBLE, commission DOUBLE, logistics DOUBLE, other_cost DOUBLE,
  contribution DOUBLE, ad_spend DOUBLE, profit_after_ad DOUBLE, display_cost DOUBLE, op_profit DOUBLE,
  units DOUBLE, orders DOUBLE, visitors DOUBLE, views DOUBLE, carts DOUBLE, insight_orders DOUBLE, traffic_estimated BOOLEAN);
CREATE TABLE IF NOT EXISTS fact_item_week (
  week_start DATE, week_label VARCHAR, account VARCHAR, item_key VARCHAR, item_name VARCHAR,
  product_id VARCHAR, option_id VARCHAR, sku_id VARCHAR, ecount_code VARCHAR, item_id VARCHAR,
  gross_sales DOUBLE, net_sales DOUBLE, units DOUBLE, orders DOUBLE, cogs DOUBLE, commission DOUBLE, logistics DOUBLE,
  contribution DOUBLE, ad_spend DOUBLE, ad_sales DOUBLE, profit_after_ad DOUBLE, mkt_spend DOUBLE,
  visitors DOUBLE, views DOUBLE, carts DOUBLE, insight_orders DOUBLE, winner_pct DOUBLE, ad_impr DOUBLE, ad_clicks DOUBLE);
CREATE TABLE IF NOT EXISTS fact_ad_item_week (
  week_start DATE, account VARCHAR, item_key VARCHAR, item_name VARCHAR,
  ad_spend DOUBLE, impr DOUBLE, clicks DOUBLE, ad_sales DOUBLE, direct_sales DOUBLE, ad_profit DOUBLE,
  breakeven_roas DOUBLE, max_cpc DOUBLE, campaigns VARCHAR);
CREATE TABLE IF NOT EXISTS fact_campaign_week (
  week_start DATE, account VARCHAR, campaign_id VARCHAR, campaign VARCHAR,
  ad_spend DOUBLE, impr DOUBLE, clicks DOUBLE, ad_sales DOUBLE, direct_sales DOUBLE, orders DOUBLE, ad_profit DOUBLE,
  breakeven_roas DOUBLE, nonsearch_pct DOUBLE, n_items DOUBLE);
CREATE TABLE IF NOT EXISTS fact_keyword_week (
  week_start DATE, account VARCHAR, campaign VARCHAR, keyword VARCHAR, placement VARCHAR,
  ad_spend DOUBLE, impr DOUBLE, clicks DOUBLE, orders DOUBLE, ad_sales DOUBLE, ad_profit DOUBLE,
  breakeven_roas DOUBLE, negative_candidate VARCHAR, dup_campaigns DOUBLE);
CREATE TABLE IF NOT EXISTS action_log (
  account VARCHAR, item_key VARCHAR, item_name VARCHAR, start_date DATE, status VARCHAR, type VARCHAR,
  before_value VARCHAR, after_value VARCHAR, reason VARCHAR, expected VARCHAR, verdict VARCHAR, memo VARCHAR,
  sales_per_day_before DOUBLE, sales_per_day_after DOUBLE, profit_per_day_before DOUBLE, profit_per_day_after DOUBLE);
"""
FACTS = ["fact_account_week", "fact_item_week", "fact_ad_item_week", "fact_campaign_week", "fact_keyword_week"]

# 마트 열 한글 이름 (화면·질문하기용)
KO = {"week_start": "주차시작", "week_label": "주차", "account": "계정", "item_name": "상품명", "gross_sales": "판매가매출",
      "net_sales": "순매출", "units": "판매량", "views": "조회", "insight_orders": "인사이트주문", "ad_spend": "광고비",
      "profit_after_ad": "광고후이익", "contribution": "공헌이익", "cogs": "원가", "winner_pct": "아이템위너(%)"}


def _n(s: pd.Series) -> pd.Series:
    return pd.to_numeric(s, errors="coerce")


def _s(df: pd.DataFrame, col: str) -> pd.Series:
    return df[col].fillna("").astype(str) if col in df else pd.Series("", index=df.index)


class Mart:
    """DuckDB 마트. 임시 파일에 만들고, 내보낼 때 파일 바이트를 그대로 준다."""

    def __init__(self):
        fd, self.path = tempfile.mkstemp(suffix=".duckdb")
        os.close(fd)
        os.remove(self.path)
        self.con = duckdb.connect(self.path)
        self.con.execute(DDL)
        self.con.execute("INSERT OR REPLACE INTO meta VALUES ('schema_version', ?)", [str(SCHEMA_VERSION)])
        self.notes: list[str] = []

    # ---------- 적재 ----------
    def add_history(self, data: bytes) -> int:
        """이전에 내려받은 이력 파일을 합친다. 반환: 들어온 상품×주 행 수."""
        fd, p = tempfile.mkstemp(suffix=".duckdb")
        with os.fdopen(fd, "wb") as fh:
            fh.write(data)
        try:
            self.con.execute(f"ATTACH '{p}' AS h (READ_ONLY)")
            v = self.con.execute("SELECT v FROM h.meta WHERE k='schema_version'").fetchone()
            if not v or int(v[0]) > SCHEMA_VERSION:
                raise ValueError("분석 이력 파일 버전이 맞지 않습니다.")
            n = 0
            # 같은 (주차, 계정)은 나중에 들어온 이력이 이긴다
            for t in FACTS:
                self.con.execute(f"DELETE FROM {t} USING (SELECT DISTINCT week_start, account FROM h.{t}) k "
                                 f"WHERE {t}.week_start=k.week_start AND {t}.account=k.account")
            self.con.execute("DELETE FROM action_log WHERE account IN (SELECT DISTINCT account FROM h.action_log)")
            for t in FACTS + ["packs", "action_log"]:
                cols = [r[0] for r in self.con.execute(f"DESCRIBE {t}").fetchall()]
                have = {r[0] for r in self.con.execute(f"DESCRIBE h.{t}").fetchall()}
                sel = ", ".join(c if c in have else f"NULL AS {c}" for c in cols)
                self.con.execute(f"INSERT INTO {t} SELECT {sel} FROM h.{t}")
                if t == "fact_item_week":
                    n = self.con.execute("SELECT count(*) FROM h.fact_item_week").fetchone()[0]
            self.con.execute("DETACH h")
            return n
        finally:
            try:
                os.remove(p)
            except OSError:
                pass

    def add_pack(self, p: Pack, file: str = "") -> None:
        """패키지를 넣는다. 같은 (주차, 계정)의 기존 행은 지운다(새 패키지 우선)."""
        sh = p.sheets
        acc = sh["01_계정"].copy()
        wk_label = dict(zip(pd.to_datetime(acc["주차시작"]).dt.date, acc["주차"]))

        # 01 계정
        a = pd.DataFrame({"week_start": pd.to_datetime(acc["주차시작"]).dt.date, "week_label": acc["주차"],
                          "account": acc["계정"].astype(str), "channel": acc["채널"].astype(str)})
        for ko, en in ACCT_MAP.items():
            a[en] = _n(acc[ko]) if ko in acc else None
        a["traffic_estimated"] = _s(acc, "유입추정").eq("Y")
        keys = a[["week_start", "account"]].drop_duplicates()

        # 02 + 03 상품
        s, t = sh["02_상품"].copy(), sh["03_트래픽"].copy()
        frames = []
        for df, mp in ((s, ITEM_MAP), (t, TRAF_MAP)):
            if df.empty:
                continue
            x = pd.DataFrame({"week_start": pd.to_datetime(df["주차시작"]).dt.date, "account": df["계정"].astype(str),
                              "item_key": item_key(df), "item_name": df["상품명"].astype(str)})
            for ko, en in ID_MAP.items():
                x[en] = _s(df, ko)
            for ko, en in mp.items():
                x[en] = _n(df[ko]) if ko in df else 0.0
            if mp is TRAF_MAP:
                x["winner_pct"] = _n(df["아이템위너(%)"]) if "아이템위너(%)" in df else None
            frames.append(x)
        it = pd.DataFrame()
        if frames:
            allx = pd.concat(frames, ignore_index=True)
            num = list(ITEM_MAP.values()) + list(TRAF_MAP.values())
            for c in num:
                if c not in allx:
                    allx[c] = 0.0
            if "winner_pct" not in allx:
                allx["winner_pct"] = None
            g = ["week_start", "account", "item_key"]
            first = allx.sort_values("item_name").groupby(g, as_index=False)[["item_name"] + list(ID_MAP.values())].agg(
                lambda v: next((z for z in v if z not in ("", "nan")), ""))
            sums = allx.groupby(g, as_index=False)[num].sum(min_count=1).fillna(0)
            win = allx.groupby(g, as_index=False)["winner_pct"].mean()
            it = first.merge(sums, on=g).merge(win, on=g)
            it["week_label"] = it["week_start"].map(wk_label)
            it = it[["week_start", "week_label", "account", "item_key", "item_name", *ID_MAP.values(),
                     *ITEM_MAP.values(), "visitors", "views", "carts", "insight_orders", "winner_pct", "ad_impr", "ad_clicks"]]

        # 05 광고 상품
        ai = sh["05_광고상품"].copy()
        adi = pd.DataFrame()
        if len(ai):
            adi = pd.DataFrame({"week_start": pd.to_datetime(ai["주차시작"]).dt.date, "account": ai["계정"].astype(str),
                                "item_key": item_key(ai), "item_name": ai["상품명"].astype(str)})
            for ko, en in ADITEM_MAP.items():
                adi[en] = _n(ai[ko]).fillna(0) if ko in ai else 0.0
            adi["breakeven_roas"] = _n(ai.get("손익분기ROAS(%)", pd.Series(index=ai.index, dtype=float)))
            adi["max_cpc"] = _n(ai.get("최대허용CPC", pd.Series(index=ai.index, dtype=float)))
            adi["campaigns"] = _s(ai, "캠페인별 광고비")

        # 04 캠페인 · 06 키워드
        cp = sh["04_광고캠페인"].copy()
        camp = pd.DataFrame()
        if len(cp):
            camp = pd.DataFrame({"week_start": pd.to_datetime(cp["주차시작"]).dt.date, "account": cp["계정"].astype(str),
                                 "campaign_id": _s(cp, "캠페인ID").str.replace(r"\.0$", "", regex=True),
                                 "campaign": _s(cp, "캠페인")})
            for ko, en in CAMP_MAP.items():
                camp[en] = _n(cp[ko]).fillna(0) if ko in cp else 0.0
            camp["breakeven_roas"] = _n(cp.get("손익분기ROAS(%)", pd.Series(index=cp.index, dtype=float)))
            camp["nonsearch_pct"] = _n(cp.get("비검색비중(%)", pd.Series(index=cp.index, dtype=float)))
            camp["n_items"] = _n(cp.get("상품수", pd.Series(index=cp.index, dtype=float)))
        kw = sh["06_키워드"].copy()
        kwd = pd.DataFrame()
        if len(kw):
            kwd = pd.DataFrame({"week_start": pd.to_datetime(kw["주차시작"]).dt.date, "account": kw["계정"].astype(str),
                                "campaign": _s(kw, "캠페인"), "keyword": _s(kw, "키워드"), "placement": _s(kw, "지면")})
            for ko, en in KW_MAP.items():
                kwd[en] = _n(kw[ko]).fillna(0) if ko in kw else 0.0
            kwd["breakeven_roas"] = _n(kw.get("손익분기ROAS(%)", pd.Series(index=kw.index, dtype=float)))
            kwd["negative_candidate"] = _s(kw, "제외후보")
            kwd["dup_campaigns"] = _n(kw.get("중복캠페인수", pd.Series(index=kw.index, dtype=float)))

        # 07 조치 (계정 단위로 통째 교체)
        lg = sh["07_조치"].copy()
        act = pd.DataFrame()
        if len(lg):
            act = pd.DataFrame({"account": lg["계정"].astype(str), "item_key": item_key(lg), "item_name": _s(lg, "상품명"),
                                "start_date": pd.to_datetime(lg["시작일"], errors="coerce").dt.date,
                                "status": _s(lg, "상태"), "type": _s(lg, "유형"), "before_value": _s(lg, "변경 전"),
                                "after_value": _s(lg, "변경 후"), "reason": _s(lg, "이유"), "expected": _s(lg, "예상 효과"),
                                "verdict": _s(lg, "판단"), "memo": _s(lg, "결과 메모"),
                                "sales_per_day_before": _n(lg.get("전 매출/일")), "sales_per_day_after": _n(lg.get("후 매출/일")),
                                "profit_per_day_before": _n(lg.get("전 광고후이익/일")),
                                "profit_per_day_after": _n(lg.get("후 광고후이익/일"))})

        con = self.con
        con.register("_k", keys)
        for tname in FACTS:
            con.execute(f"DELETE FROM {tname} USING _k WHERE {tname}.week_start=_k.week_start AND {tname}.account=_k.account")
        con.unregister("_k")
        for tname, df in (("fact_account_week", a), ("fact_item_week", it), ("fact_ad_item_week", adi),
                          ("fact_campaign_week", camp), ("fact_keyword_week", kwd)):
            if len(df):
                con.register("_d", df)
                cols = ", ".join(df.columns)
                con.execute(f"INSERT INTO {tname} ({cols}) SELECT {cols} FROM _d")
                con.unregister("_d")
        accts = sorted(set(a["account"]))
        if accts:
            con.execute("DELETE FROM action_log WHERE account IN (SELECT unnest(?))", [accts])
        if len(act):
            con.register("_d", act)
            con.execute(f"INSERT INTO action_log ({', '.join(act.columns)}) SELECT {', '.join(act.columns)} FROM _d")
            con.unregister("_d")
        base = acc.loc[acc["주차순번"] == 0, "주차시작"]
        con.execute("INSERT INTO packs VALUES (?, ?, ?, ?, ?, ?)",
                    [datetime.now(), p.info.get("생성 시각", ""), p.account or "전체",
                     pd.to_datetime(base.iloc[0]).date() if len(base) else None, p.n, file])

    # ---------- 조회 ----------
    def q(self, sql: str, params: list | None = None) -> pd.DataFrame:
        return self.con.execute(sql, params or []).df()

    def weeks(self, accounts: list[str] | None = None) -> list:
        w = "WHERE account IN (SELECT unnest(?))" if accounts else ""
        return [r[0] for r in self.con.execute(
            f"SELECT DISTINCT week_start FROM fact_item_week {w} ORDER BY 1", [accounts] if accounts else []).fetchall()]

    def summary(self) -> dict:
        r = self.con.execute("SELECT count(DISTINCT week_start), min(week_start), max(week_start), count(DISTINCT item_key), "
                             "count(*) FROM fact_item_week").fetchone()
        accts = [x[0] for x in self.con.execute("SELECT DISTINCT account FROM fact_item_week ORDER BY 1").fetchall()]
        return {"주수": r[0], "처음": str(r[1]) if r[1] else "", "마지막": str(r[2]) if r[2] else "", "상품수": r[3],
                "행수": r[4], "계정": accts}

    def export_bytes(self) -> bytes:
        self.con.execute("CHECKPOINT")
        fd, out = tempfile.mkstemp(suffix=".duckdb")
        os.close(fd)
        os.remove(out)
        try:
            self.con.execute(f"ATTACH '{out}' AS o")
            for t in ["meta", "packs", "action_log", *FACTS]:
                self.con.execute(f"CREATE TABLE o.{t} AS SELECT * FROM {t}")
            self.con.execute("DETACH o")
            with open(out, "rb") as fh:
                return fh.read()
        finally:
            try:
                os.remove(out)
            except OSError:
                pass

    def close(self) -> None:
        try:
            self.con.close()
        finally:
            for x in (self.path, self.path + ".wal"):
                try:
                    os.remove(x)
                except OSError:
                    pass


def build(packs: list[tuple[str, Pack]], histories: list[bytes] = ()) -> Mart:
    """이력 파일 → 패키지(생성 시각 순) 순서로 쌓는다. 같은 주·계정은 나중 것이 이긴다."""
    m = Mart()
    for h in histories:
        m.add_history(h)
    for name, p in sorted(packs, key=lambda x: x[1].info.get("생성 시각", "")):
        m.add_pack(p, name)
    return m
