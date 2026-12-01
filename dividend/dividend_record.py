# -*- coding: utf-8 -*-
"""
dividend_record.py — 배당공시 **공통 저장 형태**(스키마 + 정규화).

DART 스택(dividend/)과 KIND 스택(dividend_kind/)이 **똑같은 형태로 저장**하도록
컬럼 정의·값 정규화·MM/ARB 분류를 이 파일 하나로 모았다.
  · DART : dividend_store.py  — 실시간 워처(운영, 상시 증분)
  · KIND : _kind_store.py     — 한 번에 크게 채울 때(백필/대량 수집)

저장 형태 규약
  컬럼      : COLUMNS(원천 18) + DERIVED(파생 3) = ALL_COLS(21). CSV·DB 동일 순서.
  manual    : 손으로 넣은 행이면 'Y', 수집한 행은 'N'. 원문URL(source_url)이 비어 있으면 자동으로 Y.
              워처의 조회 시작점(워터마크)은 manual 행을 세지 않는다.
  종목코드  : 숫자로만 된 코드만 'A' + 6자리(선행 0 유지, 예: A005930).
              영문이 섞인 코드·임의 입력값은 손대지 않고 그대로 둔다(예: K2G01P, HKG210)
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
    "수동":            "manual",           # Y = 손으로 넣은 행 / N = 수집
}
ENG2KOR = {v: k for k, v in FIELD_MAP.items()}

_KOR_COLUMNS = [
    "acptno", "공시일시", "회사명", "종목코드", "시장",
    "배당종류", "주당배당금_보통", "배당기준일", "배당구분",
    "공시제목", "공시주체",
    "주당배당금_종류", "주식배당_보통주", "시가배당율_보통", "배당금총액",
    "이사회결의일", "원문URL", "collected_at",
]
_KOR_DERIVED = ["구분", "자회사공시", "수동"]

COLUMNS  = [FIELD_MAP[k] for k in _KOR_COLUMNS]     # 원천 18
DERIVED  = [FIELD_MAP[k] for k in _KOR_DERIVED]     # 파생 3 (MM/ARB · 자회사 · 수동)
ALL_COLS = COLUMNS + DERIVED                        # 총 21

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


# ── 정정공시(같은 배당건의 재공시) ───────────────────────────────────────────
#  DART/KIND 는 정정공시에 **새 접수번호**를 준다. 그래서 접수번호로만 중복을 걸러내면
#  같은 배당건이 '원본 + 정정본' 두 줄로 남는다(2026-08 기준 300건/629행).
#  정정본이 최신이자 정답이므로 원본은 버린다.
#    · 조사 결과 299건은 정정 전후 내용이 완전히 동일했고,
#      1건(지누스)만 값이 바뀌었다 — 원본을 버리면 그 틀린 값도 같이 정리된다.
#  같은 배당건 판정 키 = 종목코드 · 배당구분 · 배당기준일 · 제목(정정표기·공백 제거)
#    · 제목을 키에 넣는 이유: '결산배당'과 '감액배당'처럼 같은 날 같은 기준일로
#      나가는 **별개 공시**를 하나로 합쳐버리지 않기 위해서.
_AMEND_PREFIX_RE = re.compile(r"^\s*\[[^\]]*정정[^\]]*\]\s*")


def strip_amend(title):
    """제목에서 '[정정]'·'[기재정정]' 같은 머리표를 떼고 공백을 없앤 형태."""
    return re.sub(r"\s+", "", _AMEND_PREFIX_RE.sub("", str(title or "")))


def is_amendment(title):
    """정정공시인지."""
    return bool(_AMEND_PREFIX_RE.match(str(title or "")))


def amend_key(row):
    """같은 배당건으로 볼 기준. row 는 dict/Series (영문 컬럼)."""
    g = (lambda k: str(row.get(k) or "").strip())
    return (g("stock_code"), g("dividend_class"), g("record_date"), strip_amend(g("title")))


# 정정본에서 원본 행으로 **덮어쓸** 컬럼.
#  회사정보(corp_name·stock_code·market·filer)와 최초 공시일시(disclosed_at)는 원본 것을
#  그대로 둔다 — "언제 처음 공시됐나"가 유지돼야 목록 순서와 이력이 흔들리지 않는다.
#  접수번호·원문URL 은 정정본 것으로 바꾼다 — '원문 보기'가 정정된 문서를 가리켜야 하므로.
AMEND_OVERWRITE = ["acptno", "title", "source_url",
                   "dividend_type", "dps_common", "record_date", "dividend_class",
                   "dps_preferred", "stock_div_ratio", "dividend_yield",
                   "total_amount", "board_date", "collected_at"]


def amend_plan(df):
    """정정 반영 계획을 돌려준다.  [(원본 acptno, 정정본 acptno, {덮어쓸 컬럼: 값}), ...]

    같은 배당건(amend_key)이 여러 줄이고 그 중 정정본이 있으면,
      · 남길 행  = 가장 먼저 공시된 원본
      · 덮어쓸 값 = 가장 늦게 공시된 정정본의 내용
    정정본이 하나도 없는 그룹은 건드리지 않는다(결산배당/감액배당처럼 별개 공시일 수 있음)."""
    groups = {}
    for _, r in df.iterrows():
        groups.setdefault(amend_key(r), []).append(r)
    plan = []
    for rows in groups.values():
        if len(rows) < 2 or not any(is_amendment(r.get("title")) for r in rows):
            continue
        rows = sorted(rows, key=lambda r: (str(r.get("disclosed_at") or ""),
                                           str(r.get("acptno") or "")))
        base, latest = rows[0], rows[-1]
        base_a   = str(base.get("acptno") or "").strip()
        latest_a = str(latest.get("acptno") or "").strip()
        if not base_a or base_a == latest_a:
            continue
        # **실제로 달라진 값만** 덮어쓴다.
        #  · 정정본에서 그 항목이 비어 있으면(파싱 실패 등) 원본 값을 그대로 둔다
        #    — 통째로 덮어쓰면 멀쩡한 값이 공란으로 지워진다.
        #  · 값이 같으면 건드리지 않는다.
        vals = {}
        for c in AMEND_OVERWRITE:
            if c not in df.columns:
                continue
            nv = str(latest.get(c) or "").strip()
            ov = str(base.get(c) or "").strip()
            if nv == "" or nv == ov:
                continue
            vals[c] = latest.get(c)
        drop = [str(r.get("acptno") or "").strip() for r in rows[1:]]
        plan.append((base_a, latest_a, vals, [a for a in drop if a]))
    return plan


def merge_amendments(df, verbose=False):
    """정정 내용을 원본 행에 덮어쓰고 정정본 행은 없앤 DataFrame 을 돌려준다.
    **행을 새로 만들지 않는다** — 같은 배당건은 항상 한 줄로 유지된다."""
    plan = amend_plan(df)
    if not plan:
        return df
    df = df.copy()
    # 접수번호 → 행 위치. **덮어쓰기 전에** 만들어 둔다 —
    # 원본 행의 acptno 를 정정본 것으로 바꾸므로, 나중에 acptno 로 찾으면 원본이
    # 삭제 대상과 같은 번호가 되어 원본까지 지워진다.
    pos = {}
    for i, a in df["acptno"].astype(str).items():
        pos.setdefault(a.strip(), i)
    drop_idx = []
    for base_a, _latest_a, vals, drop in plan:
        bi = pos.get(base_a)
        if bi is None:
            continue
        for c, v in vals.items():
            df.loc[bi, c] = v
        for a in drop:
            di = pos.get(a)
            if di is not None and di != bi:
                drop_idx.append(di)
    kept = df.drop(index=drop_idx)
    if verbose:
        # 접수번호·제목·원문URL·수집시각은 정정이면 항상 바뀌므로, 실제 '내용' 변경만 센다
        meta = {"acptno", "title", "source_url", "collected_at"}
        changed = sum(1 for _b, _l, v, _d in plan if set(v) - meta)
        print(f"[정정] {len(plan)}건을 원본 행에 반영(내용 변경 {changed}건), "
              f"정정본 {len(drop_idx)}행 제거 ({len(df)} → {len(kept)}행)")
    return kept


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
    manual          VARCHAR(5),                 -- 손으로 넣은 행 Y
    UNIQUE KEY uk_acptno (acptno),
    INDEX idx_code (stock_code),
    INDEX idx_date (disclosed_at),
    INDEX idx_cat  (category)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
"""


# ── 값 정규화 ────────────────────────────────────────────────────────────────
def to_ticker(code) -> str:
    """종목코드 → **숫자로만 된 코드일 때만** 'A' + 6자리(선행 0 유지).
    '005930'/'5930'/'A005930' → 'A005930'.
    숫자가 아닌 값('K2G01P', 'HKG210', '0039P0', 외부에서 임의로 넣은 값 등)은
    앞뒤 공백만 지우고 **그대로** 둔다 — 예전처럼 'A'를 붙이거나 6자리로 자르지 않는다.
    빈값은 ''."""
    s = str(code or "").strip()
    if not s:
        return ""
    digits = s[1:] if s[:1] in ("A", "a") else s
    if digits.isdigit():                     # 숫자만 → A+6자리 (6자리 넘으면 자르지 않음)
        return "A" + digits.zfill(6)
    return s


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
    rec["manual"] = "N"                               # 크롤러가 만든 행 = 수집
    return {c: rec.get(c) for c in ALL_COLS}          # 컬럼 순서 고정


def to_english_columns(df):
    """한글 컬럼명 DataFrame → 영문 컬럼명으로 rename (이미 영문이면 그대로).
    과거 CSV(한글 헤더)를 읽을 때 쓴다."""
    ren = {k: v for k, v in FIELD_MAP.items() if k in df.columns and k != v}
    return df.rename(columns=ren) if ren else df


def manual_flag(manual, source_url):
    """manual 컬럼 값. 이미 Y 로 표시했거나 원문URL 이 없으면(= 손으로 넣은 행) 'Y', 나머지는 'N'."""
    if str(manual or "").strip().upper() == "Y":
        return "Y"
    u = "" if source_url is None else str(source_url).strip()
    return "N" if u and u.lower() != "nan" else "Y"


def ensure_columns(cur):
    """예전 스키마(manual 없음)인 dividend 테이블에 manual 컬럼을 붙인다. 붙였으면 True."""
    cur.execute(f"SHOW COLUMNS FROM {DB_TABLE}")
    have = {r[0] for r in cur.fetchall()}
    if "manual" in have:
        return False
    cur.execute(f"ALTER TABLE {DB_TABLE} ADD COLUMN manual VARCHAR(5)")
    return True


def normalize_df(df):
    """이미 수집된 DataFrame 을 공통 형태로 정규화(컬럼 순서·종목코드·날짜·파생컬럼).
    CSV 재작성이나 과거 데이터 마이그레이션에 사용. 한글 헤더도 자동 변환."""
    import pandas as pd                      # 지연 임포트(수집 경로에선 불필요)
    # 빈값(NaN)을 먼저 "" 로 — 그대로 두면 날짜 정규화가 문자열 "nan" 을 만든다
    df = to_english_columns(df).reindex(columns=ALL_COLS).fillna("").copy()
    df["stock_code"]   = df["stock_code"].map(to_ticker)
    df["disclosed_at"] = df["disclosed_at"].map(lambda v: norm_dt(v) or "")   # 시각 보존
    for c in ("record_date", "board_date"):
        df[c] = df[c].map(lambda v: norm_date(v) or "")
    cats, subs = [], []
    for _, r in df.iterrows():
        g, s = classify(r["stock_code"], r["disclosed_at"], r["title"])
        cats.append(g or ""); subs.append(s or "")
    df["category"], df["is_subsidiary"] = cats, subs
    df["manual"] = [manual_flag(m, u) for m, u in zip(df["manual"], df["source_url"])]
    return df.fillna("")
