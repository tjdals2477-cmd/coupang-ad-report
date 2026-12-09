"""파일 읽기: 헤더 행 탐지, 빈 행/열 정리, 숫자 변환, 총계 행 제거."""
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field

import pandas as pd

from . import orders

TOTAL_WORDS = re.compile(r"^\s*(합\s*계|총\s*계|소\s*계|total|sum|grand total)\s*$", re.I)
NUM_CLEAN = re.compile(r"[,\s₩원$개건]")


@dataclass
class Sheet:
    file: str
    sheet: str
    df: pd.DataFrame
    header_row: int = 0
    dropped_total_rows: int = 0
    percent_cols: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    kind: str = ""          # "orders" = 주문 내역을 합산한 표

    @property
    def label(self) -> str:
        return f"{self.file} · {self.sheet}" if self.sheet else self.file


def _read_raw(name: str, data: bytes) -> dict[str, pd.DataFrame]:
    low = name.lower()
    if low.endswith((".csv", ".txt", ".tsv")):
        sep = "\t" if low.endswith(".tsv") else None
        for enc in ("utf-8-sig", "cp949", "euc-kr", "latin-1"):
            try:
                df = pd.read_csv(io.BytesIO(data), header=None, sep=sep, engine="python",
                                 encoding=enc, dtype=str)
                return {"": df}
            except (UnicodeDecodeError, pd.errors.ParserError):
                continue
        raise ValueError("CSV 인코딩을 읽을 수 없습니다.")
    head = data[:2048].removeprefix(b"\xef\xbb\xbf").lstrip().lower()
    if head.startswith(b"<") or b"<table" in head:  # 쇼핑몰 관리툴의 'xls' = HTML 표
        for enc in ("utf-8", "cp949"):
            try:
                tables = pd.read_html(io.StringIO(data.decode(enc)), header=None, thousands=None)
                out = {}
                for i, tb in enumerate(tables):
                    if not isinstance(tb.columns, pd.RangeIndex):  # <th> 제목 줄을 다시 첫 행으로
                        tb = pd.DataFrame([list(tb.columns)] + tb.astype(object).values.tolist())
                    out[f"표{i + 1}" if len(tables) > 1 else ""] = tb.astype(object)
                return out
            except (UnicodeDecodeError, ValueError):
                continue
    try:
        sheets = pd.read_excel(io.BytesIO(data), sheet_name=None, header=None, dtype=object)
    except ImportError as e:  # .xls 읽기 모듈(xlrd) 없음
        raise ValueError("옛 엑셀(.xls) 읽기 모듈이 없습니다. 엑셀에서 '다른 이름으로 저장 → .xlsx' 후 올려 주세요.") from e
    return {k: v for k, v in sheets.items()}


def _find_header(raw: pd.DataFrame, scan: int = 15) -> int:
    """위쪽 제목·빈 줄을 건너뛰고, 글자 칸이 가장 많은 행을 헤더로 본다."""
    best, best_score = 0, -1.0
    width = raw.shape[1]
    for i in range(min(scan, len(raw))):
        row = raw.iloc[i]
        filled = row.notna().sum()
        if filled < max(2, width * 0.5):
            continue
        texts = sum(isinstance(v, str) and not _to_number(v)[1] for v in row if pd.notna(v))
        score = texts + filled * 0.1
        if score > best_score:
            best, best_score = i, score
    return best


def _to_number(v) -> tuple[float | None, bool]:
    """문자열 숫자 변환. 반환: (값, 변환성공). '12.5%' → 0.125"""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v), True
    if not isinstance(v, str):
        return None, False
    s = v.strip()
    if not s:
        return None, False
    pct = s.endswith("%")
    s = NUM_CLEAN.sub("", s.rstrip("%"))
    if s.startswith("(") and s.endswith(")"):
        s = "-" + s[1:-1]
    try:
        x = float(s)
    except ValueError:
        return None, False
    return (x / 100 if pct else x), True


def _dedupe(cols) -> list[str]:
    seen: dict[str, int] = {}
    out = []
    for i, c in enumerate(cols):
        name = str(c).strip() if pd.notna(c) and str(c).strip() else f"열{i + 1}"
        name = re.sub(r"\s+", " ", name)
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 0
        out.append(name)
    return out


def _convert_numeric(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    pct_cols = []
    for c in df.columns:
        s = df[c]
        if pd.api.types.is_numeric_dtype(s):
            continue
        nonnull = s.dropna()
        if nonnull.empty:
            continue
        # 날짜는 그대로 둔다
        if pd.api.types.is_datetime64_any_dtype(s) or nonnull.map(lambda x: hasattr(x, "year")).mean() > 0.8:
            df[c] = pd.to_datetime(s, errors="coerce")
            continue
        sv = nonnull.astype(str).str.strip()
        if sv.str.fullmatch(r"0?\d{10,}").mean() > 0.9:  # 주문번호·송장번호 같은 긴 번호는 글자로
            df[c] = s.map(lambda v: str(v).strip() if pd.notna(v) else None)
            continue
        if sv.str.contains("오전|오후").mean() > 0.8:
            d = orders.parse_dates(nonnull)
            if d.notna().mean() > 0.9:
                df[c] = orders.parse_dates(s)
                continue
        parsed = nonnull.map(_to_number)
        ok = parsed.map(lambda t: t[1])
        if ok.mean() >= 0.9:
            df[c] = s.map(lambda v: _to_number(v)[0] if pd.notna(v) else None).astype(float)
            if nonnull.astype(str).str.strip().str.endswith("%").mean() > 0.5:
                pct_cols.append(c)
        else:
            dt = pd.to_datetime(nonnull.astype(str), errors="coerce", format="mixed")
            if dt.notna().mean() >= 0.9 and nonnull.astype(str).str.contains(r"\d{4}[-./]\d{1,2}").mean() > 0.8:
                df[c] = pd.to_datetime(s.astype(str), errors="coerce", format="mixed")
            else:
                df[c] = s.map(lambda v: str(v).strip() if pd.notna(v) else None)
    # 정수로 떨어지는 실수 열은 정수형(결측 허용)으로
    for c in df.select_dtypes("float").columns:
        v = df[c].dropna()
        if len(v) and (v == v.round()).all() and c not in pct_cols and v.abs().max() < 2**53:
            try:
                df[c] = df[c].astype("Int64")
            except (TypeError, ValueError):
                pass
    return df, pct_cols


def _drop_total_rows(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """총계 행: 첫 글자 열이 '합계/총계' 이거나, 글자 열이 모두 비었는데
    숫자 열 값이 나머지 행 합계와 같은 행."""
    num = df.select_dtypes("number").columns
    txt = [c for c in df.columns if c not in num and not pd.api.types.is_datetime64_any_dtype(df[c])]
    date_cols = [c for c in df.columns if pd.api.types.is_datetime64_any_dtype(df[c])]
    if not len(num):
        return df, 0
    drop = []
    for idx in df.index:
        row = df.loc[idx]
        labeled_total = any(isinstance(row[c], str) and TOTAL_WORDS.match(row[c]) for c in txt[:3])
        keys_empty = all(pd.isna(row[c]) for c in txt + date_cols) if (txt or date_cols) else False
        if not (labeled_total or keys_empty):
            continue
        rest = df.drop(index=[idx] + drop)
        hits = 0
        checked = 0
        for c in num:
            v = row[c]
            if pd.isna(v):
                continue
            checked += 1
            tot = rest[c].sum(skipna=True)
            if tot and abs(float(v) - float(tot)) <= abs(float(tot)) * 0.01 + 1e-9:
                hits += 1
        if labeled_total or (checked and hits / checked >= 0.5):
            drop.append(idx)
    return df.drop(index=drop), len(drop)


def load(name: str, data: bytes) -> list[Sheet]:
    out = []
    for sheet_name, raw in _read_raw(name, data).items():
        raw = raw.dropna(how="all").dropna(axis=1, how="all")
        if raw.empty or raw.shape[1] < 2:
            continue
        raw = raw.reset_index(drop=True)
        h = _find_header(raw)
        df = raw.iloc[h + 1:].copy()
        df.columns = _dedupe(raw.iloc[h].tolist())
        df = df.dropna(how="all").reset_index(drop=True)
        if df.empty:
            continue
        notes, kind = [], ""
        conv = orders.convert(df)
        if conv is not None:
            df, notes = conv
            kind = "orders"
        else:
            pii = [c for c in df.columns if orders.PII.search(str(c))]
            if pii:
                df = df.drop(columns=pii)
                notes.append(f"개인정보로 보이는 열 {len(pii)}개는 분석에서 뺌: " + ", ".join(pii[:6]))
        df, pct = _convert_numeric(df)
        df, n_total = _drop_total_rows(df)
        out.append(Sheet(file=name, sheet=str(sheet_name), df=df.reset_index(drop=True),
                         header_row=h, dropped_total_rows=n_total, percent_cols=pct, notes=notes, kind=kind))
    return out
