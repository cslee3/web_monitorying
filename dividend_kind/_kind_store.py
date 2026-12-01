# -*- coding: utf-8 -*-
"""
_kind_store.py — KIND 배당결정 공시 수집 (DB 없이 CSV를 저장소로).

용도: **외부망에서 KIND 배당정보 수집**(독립 도구). 폐쇄망과 무관 —
     폐쇄망 실시간 수집은 web_monitor의 DART 스택이 별도로 담당한다.
  - dividend_export.csv 를 읽어 '가장 최신 공시일시'를 보고,
    거기서 2영업일 전부터 오늘까지 KIND에서 배당결정 공시를 긁는다.
  - 이미 있는 acptno 는 건너뛰고, 새 것만 본문 파싱해 합쳐 CSV를 다시 쓴다.
  - SQLite/xlsx 없음. **평면 단일 CSV(dividend_export.csv, utf-8-sig)** 가 저장소이자 산출물.
  - 파생컬럼 '구분'(MM/ARB)·'자회사공시'도 포함.

requires: _kind_dividend.py, ../dividend/mm_obligation_stocks.py(공용 종목목록), pandas
"""

import os
import re
import sys
import time
import datetime as dt

import pandas as pd

import _kind_dividend as kd

# 공통 저장형태(컬럼·정규화·MM/ARB) — DART 스택과 동일한 형태로 저장하기 위해 공유
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                os.pardir, 'dividend'))
import dividend_record as _dr

BASE_DIR  = os.path.dirname(os.path.abspath(__file__))
CSV_PATH  = os.path.join(BASE_DIR, "dividend_export.csv")    # 평면(DB 적재용)
XLSX_PATH = os.path.join(BASE_DIR, "dividend_export.xlsx")   # 연도탭+색칠(조회용)

BUFFER_BDAYS = 2             # CSV 최신 공시일자에서 2영업일 전부터 재조회(누락/순서 방어)
START_DATE   = "2026-01-01"  # CSV가 비었을 때 최초 시작일

# '배당 결정' 류만 (배당락·주주명부폐쇄 등 제외 + 본문 파싱 비용 절약)
DECISION_KEYWORDS = ("배당 결정", "배당결정", "금전배당", "주식배당")

# 공시제목에 이 문구가 있으면 수집에서 제외 (본문 파싱도 하지 않음)
#  · 부동산투자회사(REIT) 배당 — 관심 종목군 아님
#  · 자회사의 주요경영사항 — 지주사가 자회사 배당을 대신 공시한 건(지주사 본인 배당 아님)
#  · 아래 3종 — '주식배당' 문구만 걸린 비(非)배당결정 공시(배당값이 없어 빈칸으로 저장됨)
#      추가상장(주식배당) / 주식선물·옵션 투자유의안내 / 주식선물·옵션 시장조치안내
EXCLUDE_KEYWORDS = _dr.EXCLUDE_KEYWORDS

# 원천 컬럼(18) — 이 뒤에 파생컬럼 구분/자회사공시가 붙어 총 20열로 CSV 출력
COLUMNS = _dr.COLUMNS
DERIVED = _dr.DERIVED

_SUBSIDIARY_MARK = _dr.SUBSIDIARY_MARK


# ── DART 기준 접수번호·원문링크 매핑 ─────────────────────────────────────────
# 세부내용(배당금·기준일 등)은 KIND 파싱을 그대로 쓰고, **acptno·원문URL만 DART 기준**으로
# 통일한다. 두 시스템이 접수번호가 달라 같은 공시가 중복 저장되던 문제를 없애기 위함.
# DART 목록은 기간 단위로 **한 번만** 조회하므로 비용이 작다(종목코드 조회는 생략).
USE_DART_REF = True


def _norm_name(s):
    """회사명 매칭용 정규화 — 공백·(주)·주식회사 제거."""
    return re.sub(r"\s+|\(주\)|주식회사", "", str(s or ""))


def _dart_ref_index(from_date, to_date, verbose=True):
    """DART 목록 1회 조회 → {(회사명정규화, 날짜): [(acptno, 원문URL), ...]}.
    실패하면 빈 dict (그 경우 KIND 자체 접수번호를 그대로 쓴다)."""
    if not USE_DART_REF:
        return {}
    try:
        import dart_web as _dart
        df = _dart.fetch_dividend_disclosures(from_date, to_date, verbose=False,
                                              resolve_codes=False)
    except Exception as e:                      # noqa: BLE001
        if verbose:
            print(f"[collect] DART 참조 조회 실패({e}) — KIND 접수번호 사용")
        return {}
    idx = {}
    for r in df.itertuples():
        idx.setdefault((_norm_name(r.회사명), str(r.공시일시)[:10]), []).append(
            (str(r.acptno), str(r.원문URL)))
    if verbose:
        print(f"[collect] DART 참조 {len(df)}건 확보(접수번호·원문링크 통일용)")
    return idx


def _apply_dart_ref(listing, idx):
    """KIND 목록의 acptno·원문URL 을 DART 기준으로 교체(매칭된 건만).
    같은 회사·같은 날짜에 여러 건이면 순서대로 하나씩 소진한다."""
    if listing.empty or not idx:
        return listing
    listing = listing.copy()
    # 본문 조회는 KIND 접수번호로만 된다. acptno 를 DART 것으로 덮어쓰기 전에 보존.
    listing["kind_acptno"] = listing["acptno"].astype(str)
    pool = {k: list(v) for k, v in idx.items()}
    acpts, urls, hit = [], [], 0
    for r in listing.itertuples():
        key = (_norm_name(r.회사명), str(r.공시일시)[:10])
        if pool.get(key):
            a, u = pool[key].pop(0)
            acpts.append(a); urls.append(u); hit += 1
        else:
            acpts.append(str(r.acptno)); urls.append(str(r.원문URL))
    listing["acptno"], listing["원문URL"] = acpts, urls
    listing.attrs["dart_ref_hit"] = hit
    return listing


def _minus_business_days(d, n):
    """d(date)에서 영업일(주말 제외) n일 뒤로. 공휴일은 안 세므로 실제론 더 넓게 잡혀 안전."""
    cur, step = d, 0
    while step < n:
        cur -= dt.timedelta(days=1)
        if cur.weekday() < 5:
            step += 1
    return cur


# %% ── CSV 저장소 읽기 ────────────────────────────────────────────────────────
def load_data(path=CSV_PATH):
    """dividend_export.csv → (DataFrame[COLUMNS], 최신 공시일시). 없으면 (빈df, None)."""
    if not os.path.exists(path):
        return pd.DataFrame(columns=COLUMNS), None
    try:
        df = pd.read_csv(path, dtype=str, keep_default_na=False)
    except Exception:                       # noqa: BLE001 (열려있음 등)
        return pd.DataFrame(columns=COLUMNS), None
    man = df["manual"] if "manual" in df.columns else pd.Series([""] * len(df))
    df = df.reindex(columns=COLUMNS)        # 파생컬럼 제외, 순서 정렬
    # 시작점(최신 공시일시)은 손으로 넣은 행·오늘 이후 날짜를 빼고 센다
    #  (미래 날짜 수동 행이 있으면 조회 구간이 뒤집혀 새 공시를 못 잡는다)
    today_end = dt.date.today().strftime("%Y-%m-%d") + " 23:59:59"
    is_man = [_dr.manual_flag(m, u) == "Y" for m, u in zip(man, df["source_url"])]
    ser = df["disclosed_at"].astype(str)
    ser = ser[(ser.str.strip() != "") & (ser <= today_end) & ~pd.Series(is_man, index=df.index)]
    wm = ser.max() if len(ser) else None
    return df, wm


# %% ── 수집 (CSV 보고 2영업일 전부터) ────────────────────────────────────────
def collect(as_of=None, from_date=None, verbose=True):
    """
    CSV 최신 공시일자에서 2영업일(BUFFER_BDAYS) 전부터 오늘까지 KIND 크롤 → CSV 갱신.
      - from_date 주면 그걸 시작일로(과거 백필). 없으면 CSV 기준 2영업일 전.
      - as_of  주면 그 날짜까지(기본 오늘).
      - 이미 있는 acptno 는 스킵. 새 것만 본문 파싱해 합쳐 다시 쓴다.
    """
    existing, wm = load_data()
    to_date = kd._norm_date(as_of) if as_of else dt.date.today().strftime("%Y-%m-%d")
    if from_date is not None:
        from_date = kd._norm_date(from_date)
    elif wm:
        base = dt.datetime.strptime(str(wm)[:10], "%Y-%m-%d").date()
        from_date = _minus_business_days(base, BUFFER_BDAYS).strftime("%Y-%m-%d")
    else:
        from_date = START_DATE

    if verbose:
        print(f"[collect] CSV 최신={wm or '(없음)'} → 조회 {from_date} ~ {to_date}")

    session = kd.make_session()
    listing = kd.fetch_dividend_disclosures(from_date, to_date, keyword="배당", verbose=verbose)
    if not listing.empty:
        mask = listing["공시제목"].str.contains("|".join(DECISION_KEYWORDS), regex=True)
        listing = listing[mask]

    # 제외 필터 — 부동산투자회사(REIT)·자회사 대신공시는 수집하지 않음(본문 파싱도 생략)
    if not listing.empty:
        n0 = len(listing)
        drop = listing["공시제목"].str.replace(r"\s+", "", regex=True).str.contains(
            "|".join(k.replace(" ", "") for k in EXCLUDE_KEYWORDS), regex=True)
        listing = listing[~drop]
        if verbose and n0 != len(listing):
            print(f"[collect] 제외(부동산투자회사·자회사공시) {n0 - len(listing)}건")

    # 접수번호·원문링크를 DART 기준으로 교체 — **중복판정 전에** 적용해야
    # 이미 DART 워처가 넣어둔 건과 접수번호가 맞아 중복 저장되지 않는다.
    if not listing.empty:
        listing = _apply_dart_ref(listing, _dart_ref_index(from_date, to_date, verbose))
        if verbose:
            print(f"[collect] DART 접수번호 매칭 {listing.attrs.get('dart_ref_hit', 0)}"
                  f"/{len(listing)}건")

    have = set(existing["acptno"].astype(str)) if len(existing) else set()
    todo = [r for _, r in listing.iterrows() if str(r["acptno"]) not in have]
    if verbose:
        print(f"[collect] 대상 {len(listing)}건 중 신규 {len(todo)}건 본문 수집")

    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    new_rows = []
    for i, r in enumerate(todo, 1):
        try:
            # acptno 는 DART 로 교체됐을 수 있으므로 KIND 원본 번호로 조회
            d = kd.parse_dividend_detail(session, r.get("kind_acptno") or r["acptno"])
        except Exception as e:              # noqa: BLE001
            if verbose:
                print(f"   ! {r['회사명']} 본문 파싱 실패: {e}")
            d = {}
        # 공통 저장형태로 생성 (DART 스택과 동일 — dividend_record.build_record)
        new_rows.append(_dr.build_record(r, d, now,
                                         ticker=kd.kind_code_to_ticker(r["KIND코드"])))
        if verbose and (i % 10 == 0 or i == len(todo)):
            print(f"   .. {i}/{len(todo)}")
        time.sleep(0.25)

    merged = pd.concat([existing, pd.DataFrame(new_rows, columns=COLUMNS)], ignore_index=True)
    merged = merged.drop_duplicates(subset="acptno", keep="last")
    merged = merged.sort_values("disclosed_at").reset_index(drop=True)
    # 정정공시는 새 행으로 두지 않고 원본 행에 덮어쓴다 (DART 스택과 같은 규칙)
    merged = _dr.merge_amendments(merged, verbose=verbose).reset_index(drop=True)
    export_csv(merged)      # 평면 CSV (DB 적재용)
    export_excel(merged)    # 연도탭 엑셀 (조회용)
    if verbose:
        print(f"[collect] 신규 {len(new_rows)}건 / 총 {len(merged)}건")
    return {"new": len(new_rows), "total": len(merged), "from": from_date, "to": to_date}


# %% ── 파생컬럼(MM/ARB/자회사) + CSV 내보내기 ───────────────────────────────
def _ticker_A(code):
    """종목코드 출력형식 — 공통 모듈(dividend_record.to_ticker)과 같은 규칙.
    숫자로만 된 코드만 'A'+6자리(선행 0 유지), 영문이 섞인 값은 그대로 둔다."""
    return _dr.to_ticker(code)


def _codes_for_year(year):
    """MM 의무·ARB 차익 종목 목록은 **dividend/mm_obligation_stocks.py 하나로 통일**(단일 원본).
    KIND 전용 복제본(_kind_mm_obligation_stocks.py)은 제거됨 — 목록이 갈리지 않도록."""
    try:
        import sys
        _p = os.path.join(os.path.dirname(BASE_DIR), "dividend")   # web_monitor/dividend
        if _p not in sys.path:
            sys.path.insert(0, _p)
        import mm_obligation_stocks as m
        return m.codes_for(year)
    except Exception:                       # noqa: BLE001
        return set(), set()


def add_category(df):
    """파생컬럼 '구분'(연도별 MM/ARB)·'자회사공시'(Y) 추가. 자회사공시는 MM/ARB 예외(공란)."""
    if "stock_code" not in df.columns:
        return df
    df = df.copy()
    years  = df["disclosed_at"].astype(str).str[:4].tolist() if "disclosed_at" in df.columns else [""] * len(df)
    is_sub = [_SUBSIDIARY_MARK in str(t) for t in df["title"]] if "title" in df.columns else [False] * len(df)
    cache = {}
    def _sets(y):
        if y not in cache:
            cache[y] = _codes_for_year(y)
        return cache[y]
    cats = []
    for y, c, sub in zip(years, df["stock_code"].astype(str), is_sub):
        if sub:
            cats.append("")
            continue
        code_d = c.strip().upper()          # 'A005930' → '005930' (선두 A만 제거, 영문코드 보존)
        if code_d.startswith("A"):
            code_d = code_d[1:]
        mm, arb = _sets(y)
        cats.append("ARB" if code_d in arb else ("MM" if code_d in mm else ""))
    df["category"] = cats
    df["is_subsidiary"] = ["Y" if s else "" for s in is_sub]
    df["manual"] = [_dr.manual_flag(m, u) for m, u in zip(
        df["manual"] if "manual" in df.columns else [""] * len(df),
        df["source_url"] if "source_url" in df.columns else [""] * len(df))]
    df["stock_code"] = df["stock_code"].map(_ticker_A)   # 출력형식 A+6자리(선행 0 유지)
    return df


def export_csv(df, out_path=CSV_PATH):
    """평면 단일 CSV로 내보낸다(원천 18열 + 파생 구분/자회사공시). utf-8-sig, DB bulk load용.

    **CSV 생성은 이 KIND 스택에서만 한다**(단일 생성원). 같은 내용을 두 곳에 쓴다:
      1) dividend_kind\\dividend_export.csv  — 이 스택의 저장소
      2) dividend\\dividend_export.csv       — DART/DB 적재용(db_initializer 가 읽는 경로,
                                               폐쇄망 번들에도 이 파일이 들어간다)
    """
    df = add_category(df)
    df.to_csv(out_path, index=False, encoding="utf-8-sig")
    print(f"exported: {out_path} ({len(df)} rows, {len(df.columns)}열)")

    # 동일 CSV 사본 → dividend 폴더 (경로가 기본값일 때만, 사용자가 out_path 지정 시엔 생략)
    if os.path.abspath(out_path) == os.path.abspath(CSV_PATH):
        try:
            mirror_dir = os.path.join(os.path.dirname(BASE_DIR), "dividend")
            if os.path.isdir(mirror_dir):
                mirror = os.path.join(mirror_dir, "dividend_export.csv")
                df.to_csv(mirror, index=False, encoding="utf-8-sig")
                print(f"exported(mirror): {mirror}")
            else:
                print(f"[skip mirror] dividend 폴더 없음: {mirror_dir}")
        except Exception as e:                  # noqa: BLE001
            print(f"[skip mirror] 복사 실패: {e}")
    return out_path


def _write_year_sheet(xw, df, sheet_name, yellow, green):
    df.to_excel(xw, index=False, sheet_name=sheet_name)
    ws = xw.sheets[sheet_name]
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        letter = col[0].column_letter
        width = max((sum(2 if ord(ch) > 0x2000 else 1 for ch in str(c.value))
                     for c in col if c.value is not None), default=8)
        ws.column_dimensions[letter].width = min(max(width + 2, 10), 45)
    ncols = df.shape[1]
    mm_hi = arb_hi = 0
    if "category" in df.columns:
        for i, g in enumerate(df["category"].astype(str)):
            if g == "ARB":
                fill = green
            elif g == "MM":
                fill = yellow
            else:
                continue
            for c in range(1, ncols + 1):
                ws.cell(row=i + 2, column=c).fill = fill
            if fill is green:
                arb_hi += 1
            else:
                mm_hi += 1
    return mm_hi, arb_hi


def export_excel(df, out_path=XLSX_PATH):
    """연도별 탭 엑셀(조회용). 마지막에 구분(MM노랑/ARB초록)·자회사공시 컬럼."""
    from openpyxl.styles import PatternFill
    df = add_category(df)
    yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    green  = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    if "disclosed_at" in df.columns:
        df = df.assign(_yr=df["disclosed_at"].astype(str).str[:4].values)
    else:
        df = df.assign(_yr="전체")
    years = sorted({y for y in df["_yr"] if str(y).isdigit()}, reverse=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
        parts = []
        if not years:
            _write_year_sheet(xw, df.drop(columns="_yr"), "전체", yellow, green)
            parts.append(f"전체:{len(df)}")
        else:
            for y in years:
                sub = df[df["_yr"] == y].drop(columns="_yr").reset_index(drop=True)
                mm_hi, arb_hi = _write_year_sheet(xw, sub, str(y), yellow, green)
                parts.append(f"{y}:{len(sub)}(MM{mm_hi}/ARB{arb_hi})")
    print(f"exported: {out_path} ({len(df)} rows, 연도탭 " + " / ".join(parts) + ")")
    return out_path


if __name__ == "__main__":
    collect()
