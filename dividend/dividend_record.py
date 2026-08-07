# -*- coding: utf-8 -*-
"""
dividend_record.py — 배당공시 **공통 저장 형태**(스키마 + 정규화).

DART 스택(dividend/)과 KIND 스택(dividend_kind/)이 **똑같은 형태로 저장**하도록
컬럼 정의·값 정규화·MM/ARB 분류를 이 파일 하나로 모았다.
  · DART : dividend_store.py  — 실시간 워처(운영, 상시 증분)
  · KIND : _kind_store.py     — 한 번에 크게 채울 때(백필/대량 수집)

저장 형태 규약
  컬럼      : COLUMNS(원천 18) + DERIVED(파생 2) = ALL_COLS(20). CSV·DB 동일 순서.
  종목코드  : 'A' + 6자리, 선행 0 유지, **영문 보존**(예: A005930, A0039P0, AHKG210)
  날짜      : 'YYYY-MM-DD'  (배당기준일·이사회결의일)
  공시일시  : 'YYYY-MM-DD HH:MM' (시각을 아는 경우) 또는 'YYYY-MM-DD'.
              KIND 목록은 시분을 주고 DART 목록은 날짜만 준다 — **있는 정보는 버리지 않는다**.
  빈값      : None (CSV 로 나갈 땐 빈 문자열)

requires: mm_obligation_stocks.py (같은 폴더)
"""

import os
import re
import sys

# ── 컬럼 정의 (CSV·DB 공통, 순서 고정) ───────────────────────────────────────
# 저장 컬럼명은 **영문**. 크롤러(dart_web·_kind_dividend)는 한글 키로 값을 돌려주므로
# 이 모듈이 번역 경계 역할을 한다(FIELD_MAP). 매핑표는 dividend/README.md 참고.
FIELD_MAP = {                      # 한글 원천 필드명 → 영문 컬럼명 (순서 = 저장 순서)
    "acptno":          "acptno",           # 접수번호(DART rcpNo 기준)
    "공시일시":         "disclosed_at",     # 공시일시 (KIND=공시시각 / DART=수집시각)
    "회사명":           "corp_name",
    "종목코드":         "stock_code",       # 'A'+6자리
    "시장":            "market",
    "배당종류":         "dividend_type",    # 현금배당 / 주식배당
    "주당배당금_보통":   "dps_common",       # 1주당 배당금(보통주)
    "배당기준일":       "record_date",
    "배당구분":         "dividend_class",   # 결산 / 중간 / 분기
    "공시제목":         "title",
    "공시주체":         "filer",
    "주당배당금_종류":   "dps_preferred",    # 1주당 배당금(종류주=우선주)
    "주식배당_보통주":   "stock_div_ratio",  # 주식배당 배정비율(보통주)
    "시가배당율_보통":   "dividend_yield",   # 시가배당률(%)
    "배당금총액":       "total_amount",
    "이사회결의일":     "board_date",
    "원문URL":         "source_url",
    "collected_at":    "collected_at",     # 수집 시각
    "구분":            "category",         # MM / ARB / (빈값)
    "자회사공시":       "is_subsidiary",    # Y / (빈값)
}
ENG2KOR = {v: k for k, v in FIELD_MAP.items()}

_KOR_COLUMNS = [
    "acptno", "공시일시", "회사명", "종목코드", "시장",
    "배당종류", "주당배당금_보통", "배당기준일", "배당구분",
    "공시제목", "공시주체",
    "주당배당금_종류", "주식배당_보통주", "시가배당율_보통", "배당금총액",
    "이사회결의일", "원문URL", "collected_at",
]
_KOR_DERIVED = ["구분", "자회사공시"]

COLUMNS  = [FIELD_MAP[k] for k in _KOR_COLUMNS]     # 원천 18
DERIVED  = [FIELD_MAP[k] for k in _KOR_DERIVED]     # 파생 2 (MM/ARB · 자회사)
ALL_COLS = COLUMNS + DERIVED                        # 총 20

# 본문 상세에서 가져오는 필드(목록이 아니라 detail 파서 결과에서 채움) — 크롤러의 한글 키
DETAIL_FIELDS = [
    "배당구분", "배당종류", "주당배당금_보통", "주당배당금_종류",
    "주식배당_보통주", "시가배당율_보통", "배당금총액", "배당기준일", "이사회결의일",
]

# 지주사가 자회사 배당을 대신 공시할 때 붙는 문구
SUBSIDIARY_MARK = "자회사의 주요경영사항"

# 수집 제외 대상(제목 부분일치, 공백 무시)
#  · 부동산투자회사(REIT)      — 관심 종목군 아님
#  · 자회사의 주요경영사항      — 지주사 본인 배당이 아님
#  · 추가상장/투자유의안내/시장조치안내 — '주식배당' 문구만 걸린 비(非)배당결정 공시
EXCLUDE_KEYWORDS = ("부동산투자회사", "자회사의 주요경영사항",
                    "추가상장", "투자유의안내", "시장조치안내")


# ── DB 스키마 (단일 정의 — dividend_store·csv_to_db·db_initializer 가 공유) ──
DB_TABLE = "dividend"

CREATE_SQL = f"""
CREATE TABLE IF NOT EXISTS {DB_TABLE} (
    id              INT AUTO_INCREMENT PRIMARY KEY,
    acptno          VARCHAR(30)  NOT NULL,      -- 접수번호(DART rcpNo)
    disclosed_at    VARCHAR(30),                -- 공시일시
    corp_name       VARCHAR(150),               -- 회사명
    stock_code      VARCHAR(10),                -- 종목코드 'A'+6
    market          VARCHAR(20),                -- 시장
    dividend_type   VARCHAR(50),                -- 배당종류(현금/주식)
    dps_common      VARCHAR(50),                -- 주당배당금(보통주)
    record_date     VARCHAR(30),                -- 배당기준일
    dividend_class  VARCHAR(50),                -- 배당구분(결산/중간/분기)
    title           VARCHAR(500),               -- 공시제목
    filer           VARCHAR(150),               -- 공시주체
    dps_preferred   VARCHAR(255),               -- 주당배당금(종류주)
    stock_div_ratio VARCHAR(50),                -- 주식배당 배정비율(보통주)
    dividend_yield  VARCHAR(50),                -- 시가배당률(%)
    total_amount    VARCHAR(50),                -- 배당금총액
    board_date      VARCHAR(30),                -- 이사회결의일
    source_url      VARCHAR(1000),              -- 원문URL
    collected_at    VARCHAR(30),                -- 수집시각
    category        VARCHAR(10),                -- MM / ARB
    is_subsidiary   VARCHAR(5),                 -- 자회사 대신공시 Y
    UNIQUE KEY uk_acptno (acptno),
    INDEX idx_code (stock_code),
    INDEX idx_date (disclosed_at),
    INDEX idx_cat  (category)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
"""


# ── 값 정규화 ────────────────────────────────────────────────────────────────
def to_ticker(code) -> str:
    """종목코드 → 'A' + 6자리(선행 0 유지). 영문 포함 코드도 그대로 보존.
    'A005930'/'005930'/'5930' → 'A005930',  '0039P'→'A00039P'? 아니라 '0039P0'→'A0039P0'.
    빈값은 ''."""
    s = str(code or "").strip().upper()
    if not s:
        return ""
    if s.startswith("A"):
        s = s[1:]
    s = re.sub(r"[^0-9A-Z]", "", s)          # 공백·기호만 제거(영문 보존)
    return f"A{s.zfill(6)[:6]}" if s else ""


def bare_code(code) -> str:
    """'A005930' → '005930' (MM/ARB 목록과 매칭용. 선두 A만 제거)."""
    s = str(code or "").strip().upper()
    return s[1:] if s.startswith("A") else s


def norm_date(v) -> "str | None":
    """날짜 문자열 → 'YYYY-MM-DD'. 파싱 불가하면 원본 그대로, 빈값은 None."""
    s = str(v or "").strip()
    if not s:
        return None
    m = re.match(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", s)
    if m:
        y, mo, d = m.groups()
        return f"{y}-{int(mo):02d}-{int(d):02d}"
    return s


def norm_dt(v, collected_at=None) -> "str | None":
    """공시일시 → 'YYYY-MM-DD HH:MM' 또는 'YYYY-MM-DD'.

    시각 기준(출처마다 주는 정보가 달라서):
      · KIND : 목록이 **공시 시각**을 주므로 그대로 쓴다.
      · DART : 목록이 날짜만 준다 → **수집 시각**(collected_at)을 시각으로 채운다.
               단 수집일과 공시일이 같을 때만(= 워처가 당일 잡은 건). 과거 백필은 날짜만.
    """
    s = str(v or "").strip()
    if not s:
        return None
    d = norm_date(s)
    m = re.search(r"(\d{1,2}):(\d{2})", s)
    if m and d:                                   # 원본에 시각 있음(KIND) → 공시 시각 사용
        return f"{d} {int(m.group(1)):02d}:{m.group(2)}"
    if d and collected_at:                        # 시각 없음(DART) → 같은 날이면 수집 시각
        c = str(collected_at).strip()
        cm = re.search(r"(\d{1,2}):(\d{2})", c)
        if cm and norm_date(c) == d:
            return f"{d} {int(cm.group(1)):02d}:{cm.group(2)}"
    return d


def clean(v) -> "str | None":
    """공백만 있거나 '-' 류면 None, 그 외는 문자열."""
    s = str(v).strip() if v is not None else ""
    return None if s in ("", "-", "－", "nan", "None") else s


def is_excluded(title) -> bool:
    """수집 제외 대상 제목인지(공백 무시 부분일치)."""
    t = re.sub(r"\s+", "", str(title or ""))
    return any(k.replace(" ", "") in t for k in EXCLUDE_KEYWORDS)


# ── MM/ARB 분류 ──────────────────────────────────────────────────────────────
def _codes_for_year(year):
    """해당 연도의 (MM 의무대상, ARB 차익거래) 종목코드 집합.
    목록 원본은 dividend/mm_obligation_stocks.py 하나로 통일."""
    try:
        _here = os.path.dirname(os.path.abspath(__file__))
        if _here not in sys.path:
            sys.path.insert(0, _here)
        import mm_obligation_stocks as m
        return m.codes_for(year)
    except Exception:                       # noqa: BLE001
        return set(), set()


def classify(code, 공시일시, 공시제목):
    """(구분, 자회사공시) 파생값.
    자회사 대신공시는 지주사 본인 배당이 아니므로 MM/ARB 예외(구분 None, 자회사공시 'Y')."""
    if SUBSIDIARY_MARK.replace(" ", "") in re.sub(r"\s+", "", str(공시제목 or "")):
        return None, "Y"
    mm, arb = _codes_for_year(str(공시일시 or "")[:4])
    c = bare_code(code)
    return ("ARB" if c in arb else ("MM" if c in mm else None)), None


# ── 레코드 생성 (양 스택 공통 진입점) ────────────────────────────────────────
def build_record(listing_row, detail, collected_at, ticker=None):
    """목록행(listing_row) + 본문파싱(detail) → **공통 형태 레코드 dict(ALL_COLS)**.

    listing_row : 목록에서 얻은 dict/Series — acptno·공시일시·회사명·시장·공시제목·공시주체·원문URL
                  (종목코드는 ticker 인자로 주거나 listing_row['종목코드'] 사용)
    detail      : 본문 파서 결과 dict (DETAIL_FIELDS + 공시제목·원문URL 가능)
    collected_at: 수집 시각 문자열
    """
    g = (lambda k: listing_row.get(k) if hasattr(listing_row, "get") else listing_row[k])
    detail = detail or {}

    code = ticker if ticker is not None else g("종목코드")
    rec = {
        "acptno":       clean(g("acptno")),
        # KIND=공시 시각 그대로 / DART=날짜만 주므로 같은 날 수집이면 수집 시각을 시분으로
        "disclosed_at": norm_dt(g("공시일시"), collected_at),
        "corp_name":    clean(g("회사명")),
        "stock_code":   to_ticker(code),
        "market":       clean(g("시장")),
        "title":        clean(detail.get("공시제목") or g("공시제목")),
        "filer":        clean(g("공시주체")),
        "source_url":   clean(detail.get("원문URL") or g("원문URL")),
        "collected_at": clean(collected_at),
    }
    for k in DETAIL_FIELDS:                            # 크롤러의 한글 키 → 영문 컬럼
        v = clean(detail.get(k))
        rec[FIELD_MAP[k]] = norm_date(v) if k in ("배당기준일", "이사회결의일") else v

    rec["category"], rec["is_subsidiary"] = classify(
        rec["stock_code"], rec["disclosed_at"], rec["title"])
    return {c: rec.get(c) for c in ALL_COLS}          # 컬럼 순서 고정


def to_english_columns(df):
    """한글 컬럼명 DataFrame → 영문 컬럼명으로 rename (이미 영문이면 그대로).
    과거 CSV(한글 헤더)를 읽을 때 쓴다."""
    ren = {k: v for k, v in FIELD_MAP.items() if k in df.columns and k != v}
    return df.rename(columns=ren) if ren else df


def normalize_df(df):
    """이미 수집된 DataFrame 을 공통 형태로 정규화(컬럼 순서·종목코드·날짜·파생컬럼).
    CSV 재작성이나 과거 데이터 마이그레이션에 사용. 한글 헤더도 자동 변환."""
    import pandas as pd                      # 지연 임포트(수집 경로에선 불필요)
    df = to_english_columns(df).reindex(columns=ALL_COLS).copy()
    df["stock_code"]   = df["stock_code"].map(to_ticker)
    df["disclosed_at"] = df["disclosed_at"].map(lambda v: norm_dt(v) or "")   # 시각 보존
    for c in ("record_date", "board_date"):
        df[c] = df[c].map(lambda v: norm_date(v) or "")
    cats, subs = [], []
    for _, r in df.iterrows():
        g, s = classify(r["stock_code"], r["disclosed_at"], r["title"])
        cats.append(g or ""); subs.append(s or "")
    df["category"], df["is_subsidiary"] = cats, subs
    return df.fillna("")
