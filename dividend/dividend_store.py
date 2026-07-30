# -*- coding: utf-8 -*-
"""
배당결정 공시 증분(incremental) 누적 저장소 (MySQL: market_making.dividend).

동작 방식
  - 공시는 acptno(접수번호)로 유일하게 식별된다 → UNIQUE KEY.
  - 매번 실행하면 DB가 가진 '가장 최신 공시일시'(워터마크)를 읽어,
    그 시점부터 오늘까지의 공시만 DART에서 가져온다.
  - 이미 저장된 acptno 는 건너뛰고(INSERT IGNORE), 새 공시만 본문까지 파싱해 INSERT.
  - 따라서 주기적으로 돌리면 "내가 가진 최신보다 새로운 것"만 계속 쌓인다.

핵심 수집 항목: 주당배당금(보통/종류) · 주식배당 비율 · 배당기준일.

저장소: MySQL market_making.dividend (스키마는 db_initializer.init_dividend 와 동일).
수집원: DART 웹(dart.fss.or.kr) 크롤링 — dart_web.py.
requires: dart_web.py, mm_obligation_stocks.py (같은 폴더), mysql.connector
"""

import os
import time
import datetime as dt

import mysql.connector as _mysql        # MySQL 드라이버

import dart_web as kd     # DART 웹 크롤러(KIND 대체). 인터페이스 호환이라 별칭 kd 유지.

# ── 저장소: MySQL market_making.dividend ────────────────────────────────────
DB_HOST     = "127.0.0.1"
DB_PORT     = 3306
DB_USER     = "root"
DB_PASSWORD = ""
DB_NAME     = "market_making"
DB_TABLE    = "dividend"
DB_PATH     = f"{DB_NAME}.{DB_TABLE}"          # 표시용 라벨(옛 db_path 인자 호환)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CSV_PATH = os.path.join(BASE_DIR, "dividend_export.csv")   # 내보내기 CSV(연도 구분 없는 flat, utf-8-sig)

# '배당 결정' 류만 추린다(배당락 안내·주주명부폐쇄 등 잡음 제외 + 본문 파싱 비용 절약)
DECISION_KEYWORDS = ("배당 결정", "배당결정", "금전배당", "주식배당")

# 공시제목에 이 문구가 있으면 수집에서 제외 (본문 파싱도 하지 않음)
#  · 부동산투자회사(REIT) 배당 — 우리 관심 종목군 아님
#  · 자회사의 주요경영사항 — 지주사가 자회사 배당을 대신 공시한 건(지주사 본인 배당 아님)
EXCLUDE_KEYWORDS = ("부동산투자회사", "자회사의 주요경영사항")

COLUMNS = [
    "acptno", "공시일시", "회사명", "종목코드", "시장",
    "배당종류", "주당배당금_보통", "배당기준일", "배당구분",
    "공시제목", "공시주체",
    "주당배당금_종류", "주식배당_보통주", "시가배당율_보통", "배당금총액",
    "이사회결의일", "원문URL", "collected_at",
]
# INSERT 시 함께 채우는 파생 컬럼(연도별 MM/ARB 구분 · 자회사 대신공시)
INSERT_COLS = COLUMNS + ["구분", "자회사공시"]


# %% ────────────────────────────────────────────────────────────────────────
#    DB 초기화 / 조회  (MySQL)
# ────────────────────────────────────────────────────────────────────────────
# ※ 스키마는 db_initializer.init_dividend 와 동일. 있으면 그대로 쓰고 없으면 생성.
_CREATE_SQL = """
CREATE TABLE IF NOT EXISTS dividend (
    id                INT AUTO_INCREMENT PRIMARY KEY,
    acptno            VARCHAR(30)  NOT NULL,
    `공시일시`         VARCHAR(30),
    `회사명`           VARCHAR(150),
    `종목코드`         VARCHAR(10),
    `시장`             VARCHAR(20),
    `배당종류`         VARCHAR(50),
    `주당배당금_보통`   VARCHAR(50),
    `배당기준일`       VARCHAR(30),
    `배당구분`         VARCHAR(50),
    `공시제목`         VARCHAR(500),
    `공시주체`         VARCHAR(150),
    `주당배당금_종류`   VARCHAR(255),
    `주식배당_보통주`   VARCHAR(50),
    `시가배당율_보통`   VARCHAR(50),
    `배당금총액`       VARCHAR(50),
    `이사회결의일`     VARCHAR(30),
    `원문URL`         VARCHAR(1000),
    collected_at      VARCHAR(30),
    `구분`             VARCHAR(10),
    `자회사공시`       VARCHAR(5),
    UNIQUE KEY uk_acptno (acptno),
    INDEX idx_code  (`종목코드`),
    INDEX idx_date  (`공시일시`),
    INDEX idx_gubun (`구분`)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
"""


def connect():
    """market_making DB에 연결하고 dividend 테이블을 보장한다."""
    conn = _mysql.connect(host=DB_HOST, port=DB_PORT, user=DB_USER,
                          password=DB_PASSWORD, database=DB_NAME, charset="utf8mb4")
    cur = conn.cursor()
    cur.execute(_CREATE_SQL)
    conn.commit()
    cur.close()
    return conn


def get_watermark(conn):
    """저장된 공시 중 가장 최신 공시일시(문자열) 또는 None."""
    cur = conn.cursor()
    cur.execute("SELECT MAX(`공시일시`) FROM dividend")
    row = cur.fetchone()
    cur.close()
    return row[0] if row and row[0] else None


def _export_path(db_path=None):
    """내보내기 파일 경로(CSV, 고정). db_path 인자는 옛 호환용이며 무시된다."""
    return CSV_PATH


_CSV_CACHE = {"mtime": None, "wm": None}     # CSV는 변경됐을 때만 다시 읽는다


def export_watermark(path=CSV_PATH):
    """내보내기 CSV에서 가장 최신 공시일시(문자열) 또는 None.
    파일이 없거나 읽기 실패하면 None. mtime 기준으로 캐시해 매 주기 재파싱을 피한다."""
    if not path or not os.path.exists(path):
        return None
    try:
        mt = os.path.getmtime(path)
        if _CSV_CACHE["mtime"] == mt:
            return _CSV_CACHE["wm"]
        import pandas as pd
        df = pd.read_csv(path, dtype=str, encoding="utf-8-sig")
        wm = (df["공시일시"].astype(str).max()
              if "공시일시" in df.columns and len(df) else None)
        _CSV_CACHE.update(mtime=mt, wm=wm)
        return wm
    except Exception:                        # noqa: BLE001
        return None


def _minus_business_days(d, n):
    """d(date)에서 영업일(주말 제외) n일 뒤로 이동한 date. n=0이면 그대로.
    공휴일은 세지 않으므로, 공휴일이 끼면 실제 달력일이 더 넓어져 재조회에 안전하다."""
    cur = d
    step = 0
    while step < n:
        cur -= dt.timedelta(days=1)
        if cur.weekday() < 5:           # 0~4 = 월~금
            step += 1
    return cur


def existing_acptnos(conn, since=None):
    cur = conn.cursor()
    if since:
        cur.execute("SELECT acptno FROM dividend WHERE `공시일시` >= %s", (since,))
    else:
        cur.execute("SELECT acptno FROM dividend")
    out = {r[0] for r in cur.fetchall()}
    cur.close()
    return out


def rows_since(collected_at):
    """collected_at 이후 저장된 신규 행(워처 출력용).
    반환 컬럼: 공시일시,회사명,종목코드,배당구분,주당배당금_보통,주식배당_보통주,배당기준일."""
    conn = connect()
    cur = conn.cursor()
    cur.execute(
        "SELECT `공시일시`,`회사명`,`종목코드`,`배당구분`,"
        "`주당배당금_보통`,`주식배당_보통주`,`배당기준일` "
        "FROM dividend WHERE collected_at >= %s ORDER BY `공시일시` DESC",
        (collected_at,))
    out = cur.fetchall()
    cur.close()
    conn.close()
    return out


def count():
    """dividend 총 행수."""
    conn = connect()
    cur = conn.cursor()
    cur.execute("SELECT COUNT(*) FROM dividend")
    n = cur.fetchone()[0]
    cur.close()
    conn.close()
    return n


def check_connections():
    """DB(MySQL)·DART 연결을 각각 1회 확인. (db_ok, db_msg, dart_ok, dart_msg) 반환.
    와쳐 기동 시 첫 폴링(연결 점검)용."""
    # 1) DB(MySQL)
    try:
        n = count()
        db_ok, db_msg = True, f"{DB_PATH} ({n}건)"
    except Exception as e:                       # noqa: BLE001
        db_ok, db_msg = False, str(e)
    # 2) DART (오늘 배당 목록 1회 조회 — 가장 가벼운 왕복)
    try:
        today = dt.date.today().strftime("%Y-%m-%d")
        kd.make_session()
        listing = kd.fetch_dividend_disclosures(today, today, keyword="배당", verbose=False)
        dart_ok, dart_msg = True, f"오늘 목록 {len(listing)}건 조회"
    except Exception as e:                       # noqa: BLE001
        dart_ok, dart_msg = False, str(e)
    return db_ok, db_msg, dart_ok, dart_msg


def reconstruct_from_csv():
    """CSV(dividend_export.csv)를 기준으로 DB dividend 테이블을 통째로 재구성한다.
    CSV = 영속 원본(OneDrive), DB = 그로부터 복원되는 작업 저장소. 기동 시 1회 호출.
      - CSV가 없거나 비어있으면 재구성하지 않고 기존 DB 유지(반환 -1).
      - 공시일시 오름차순(오래된 것 = id 1)으로 적재.
    반환: 적재 행수(재구성함) 또는 -1(CSV 없음/비어서 생략)."""
    import pandas as pd
    if not os.path.exists(CSV_PATH):
        return -1
    df = pd.read_csv(CSV_PATH, dtype=str, encoding="utf-8-sig")
    if df.empty:
        return -1
    df = df.reindex(columns=INSERT_COLS)
    df = df.sort_values(["공시일시", "acptno"], ascending=True,
                        kind="stable").reset_index(drop=True)
    rows = [tuple(None if pd.isna(r[c]) else str(r[c]) for c in INSERT_COLS)
            for _, r in df.iterrows()]
    conn = connect()
    cur = conn.cursor()
    cur.execute("TRUNCATE TABLE dividend")            # 비우고(= id 리셋) CSV로 재구성
    cols_sql = ",".join(f"`{c}`" for c in INSERT_COLS)
    ph       = ",".join(["%s"] * len(INSERT_COLS))
    cur.executemany(f"INSERT INTO dividend ({cols_sql}) VALUES ({ph})", rows)
    conn.commit()
    cur.close()
    conn.close()
    return len(rows)


# %% ────────────────────────────────────────────────────────────────────────
#    증분 업데이트
# ────────────────────────────────────────────────────────────────────────────
def update(
    as_of=None,                # 기준 '현재 날짜'(이 날짜까지 조회). None이면 오늘(실시간).
    start_date="2026-01-01",   # DB가 비었을 때 최초 수집 시작일(= 첫 피벗 날짜)
    from_date=None,            # 조회 시작일 강제 지정(백필용). 주면 워터마크 무시.
    buffer_bdays=0,            # 워터마크에서 며칠 더 거슬러 재조회할 영업일 수. 0=타이트
    decision_only=True,
    market="전체",
    sleep=0.25,                # 본문 요청 간 간격(서버 예의)
    verbose=True,
):
    """
    DART에서 새 배당결정 공시를 가져와 MySQL(market_making.dividend)에 누적. 신규 건수 등 반환.

    조회 구간 결정 (기본: 최신 공시일자부터 현재까지만 — 타이트)
      - from_date 를 주면      : from = from_date (워터마크 무시, 과거 백필용)
      - DB에 데이터가 있으면  : from = 가장 최신 공시일시(− buffer_bdays 영업일), to = as_of
      - DB가 비어 있으면      : from = start_date,                              to = as_of
      - as_of 를 None 으로 두면 오늘 기준으로 실시간 수집.

    이미 있는 acptno 는 INSERT IGNORE 로 건너뛰므로 중복 안 됨.
    """
    conn = connect()
    session = kd.make_session()

    to_date = kd._norm_date(as_of) if as_of else dt.date.today().strftime("%Y-%m-%d")

    # 크롤 범위는 'DB 최신 워터마크' 기준으로만 잡는다(가벼움).
    #  ↳ CSV가 많이 뒤처져도 그 옛 워터마크부터 광범위 재크롤하지 않는다.
    #    CSV는 크롤 후 DB에서 통째로 재생성해 맞춘다(뒤 초과분 잘림/누락분 채움).
    db_wm  = get_watermark(conn)
    csv_wm = export_watermark(_export_path())          # 참고 표시용(크롤 범위엔 미사용)
    if from_date is not None:
        from_date = kd._norm_date(from_date)           # 백필: 워터마크 무시하고 강제 지정
    elif db_wm:
        base = dt.datetime.strptime(db_wm[:10], "%Y-%m-%d").date()
        from_date = _minus_business_days(base, buffer_bdays).strftime("%Y-%m-%d")
    else:
        from_date = kd._norm_date(start_date)

    if verbose:
        print(f"[update] 워터마크 DB={db_wm or '(없음)'} · CSV={csv_wm or '(없음)'} "
              f"→ 조회 {from_date} ~ {to_date}  (DB 최신날짜 기준, CSV는 DB에서 재생성)")

    listing = kd.fetch_dividend_disclosures(
        from_date, to_date, keyword="배당", market=market, verbose=verbose,
    )
    if decision_only and not listing.empty:
        mask = listing["공시제목"].str.contains("|".join(DECISION_KEYWORDS), regex=True)
        listing = listing[mask]

    # 제외 필터 — 부동산투자회사(REIT)·자회사 대신공시는 수집하지 않음(본문 파싱도 생략)
    if not listing.empty:
        n0 = len(listing)
        drop = listing["공시제목"].str.replace(r"\s+", "", regex=True).str.contains(
            "|".join(k.replace(" ", "") for k in EXCLUDE_KEYWORDS), regex=True)
        listing = listing[~drop]
        if verbose and n0 != len(listing):
            print(f"[update] 제외(부동산투자회사·자회사공시) {n0 - len(listing)}건")

    have = existing_acptnos(conn, since=from_date)
    todo = [r for _, r in listing.iterrows() if r["acptno"] not in have]
    if verbose:
        print(f"[update] 대상 {len(listing)}건 중 신규 {len(todo)}건 본문 수집")

    now = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cols_sql = ",".join(f"`{c}`" for c in INSERT_COLS)
    ph       = ",".join(["%s"] * len(INSERT_COLS))
    ins_sql  = f"INSERT IGNORE INTO dividend ({cols_sql}) VALUES ({ph})"
    cur = conn.cursor()
    inserted = 0
    for i, r in enumerate(todo, 1):
        try:
            detail = kd.parse_dividend_detail(session, r["acptno"])
        except Exception as e:                          # noqa: BLE001
            if verbose:
                print(f"   ! {r['회사명']} 본문 파싱 실패: {e}")
            detail = {}
        rec = {
            "acptno": r["acptno"], "공시일시": r["공시일시"], "회사명": r["회사명"],
            "종목코드": r["종목코드"],
            "시장": r["시장"], "공시제목": detail.get("공시제목") or r["공시제목"],
            "공시주체": r["공시주체"],
            "배당구분": detail.get("배당구분"), "배당종류": detail.get("배당종류"),
            "주당배당금_보통": detail.get("주당배당금_보통"),
            "주당배당금_종류": detail.get("주당배당금_종류"),
            "주식배당_보통주": detail.get("주식배당_보통주"),
            "시가배당율_보통": detail.get("시가배당율_보통"),
            "배당금총액": detail.get("배당금총액"),
            "배당기준일": detail.get("배당기준일"),
            "이사회결의일": detail.get("이사회결의일"),
            "원문URL": detail.get("원문URL") or r["원문URL"],
            "collected_at": now,
        }
        # 연도별 MM/ARB 구분 · 자회사 대신공시 파생 (DB에 함께 저장)
        gubun, sub = _classify(rec["종목코드"], rec["공시일시"], rec["공시제목"])
        rec["구분"] = gubun
        rec["자회사공시"] = sub
        cur.execute(ins_sql, [rec[c] for c in INSERT_COLS])
        inserted += cur.rowcount
        if verbose and (i % 10 == 0 or i == len(todo)):
            print(f"   .. {i}/{len(todo)}")
        time.sleep(sleep)

    conn.commit()
    cur.execute("SELECT COUNT(*) FROM dividend")
    total = cur.fetchone()[0]
    cur.close()
    conn.close()
    if verbose:
        print(f"[update] 신규 저장 {inserted}건 / DB 총 {total}건")
    return {"checked": len(listing), "new": inserted, "total": total,
            "from": from_date, "to": to_date}


# %% ────────────────────────────────────────────────────────────────────────
#    내보내기
# ────────────────────────────────────────────────────────────────────────────
def to_dataframe(order="공시일시 DESC"):
    import pandas as pd
    parts = order.split()
    col       = parts[0] if parts else "공시일시"
    direction = parts[1] if len(parts) > 1 else ""
    conn = connect()
    cur = conn.cursor()
    cur.execute(f"SELECT {','.join('`'+c+'`' for c in COLUMNS)} FROM dividend "
                f"ORDER BY `{col}` {direction}")
    rows = cur.fetchall()
    cur.close()
    conn.close()
    return pd.DataFrame(rows, columns=COLUMNS)


def export_csv(out_path=None):
    """전체 데이터를 CSV(dividend_export.csv)로 내보낸다. 마지막에 '구분'(MM/ARB)·자회사공시 컬럼.
    공시일시 오름차순(오래된 것 먼저) 저장. CSV라 연도탭·색칠은 없음(구분은 텍스트 컬럼)."""
    df = to_dataframe(order="공시일시 ASC")
    df = _add_category(df)                # 마지막 '구분' 컬럼(MM/ARB, 연도별) 추가
    out_path = out_path or CSV_PATH
    df.to_csv(out_path, index=False, encoding="utf-8-sig")
    n_mm  = int((df["구분"] == "MM").sum())  if "구분" in df.columns else 0
    n_arb = int((df["구분"] == "ARB").sum()) if "구분" in df.columns else 0
    print(f"exported: {out_path} ({len(df)} rows, MM{n_mm}/ARB{n_arb})")
    return out_path


# 옛 이름 호환: export_excel() 호출도 CSV 내보내기로 동작
export_excel = export_csv


def _codes_for_year(year):
    """해당 연도의 (MM 의무대상, 차익거래) 종목코드 집합. 목록 없으면 빈 집합들."""
    try:
        import mm_obligation_stocks as m
        return m.codes_for(year)
    except Exception:                       # noqa: BLE001
        return set(), set()


# 지주사가 '자회사'의 배당을 대신 공시할 때 제목에 붙는 표준 문구.
#  ('자회사'만으로 매칭하면 '부동산투자회사'(REIT) 등이 오검출되므로 이 전체 문구로 판별)
_SUBSIDIARY_MARK = "자회사의 주요경영사항"


def _bare_code(code) -> str:
    """종목코드에서 'A' 접두사를 떼고 6자리 숫자만 반환(MM/ARB 목록과 매칭용).
    저장은 'A002230' 형식이지만 mm_obligation_stocks 목록은 '002230' 형식이라 정규화한다."""
    s = str(code or "").strip().upper()
    return s[1:] if s.startswith("A") else s


def _classify(code, 공시일시, 공시제목):
    """한 건의 (구분, 자회사공시) 파생값. 무분류/비자회사는 NULL(초기 적재분과 표현 통일).
    자회사 대신공시는 MM/ARB 예외(구분 NULL, 자회사공시 'Y')."""
    is_sub = _SUBSIDIARY_MARK in str(공시제목 or "")
    if is_sub:
        return None, "Y"
    mm, arb = _codes_for_year(str(공시일시 or "")[:4])
    c = _bare_code(code)
    g = "ARB" if c in arb else ("MM" if c in mm else None)
    return g, None


def _add_category(df):
    """
    내보내기용 파생 컬럼 추가한 df 반환 (연도별 목록 기준 재계산).
      - '자회사공시' : 제목이 '자회사의 주요경영사항'이면 'Y'
      - '구분'      : 연도별 목록 기준 MM / ARB / ''. 자회사공시(Y)는 예외로 '' 처리.
    """
    if "종목코드" not in df.columns:
        return df
    df = df.copy()
    if "공시일시" in df.columns:
        years = df["공시일시"].astype(str).str[:4].tolist()
    else:
        years = [""] * len(df)
    if "공시제목" in df.columns:
        is_sub = [_SUBSIDIARY_MARK in str(t) for t in df["공시제목"]]
    else:
        is_sub = [False] * len(df)
    cache = {}
    def _sets(y):
        if y not in cache:
            cache[y] = _codes_for_year(y)
        return cache[y]
    cats = []
    for y, c, sub in zip(years, df["종목코드"].astype(str).map(_bare_code), is_sub):
        if sub:
            cats.append("")          # 자회사 대신공시 → 지주사 MM/ARB 와 무관(예외)
            continue
        mm, arb = _sets(y)
        cats.append("ARB" if c in arb else ("MM" if c in mm else ""))
    df["구분"] = cats
    df["자회사공시"] = ["Y" if s else "" for s in is_sub]
    return df


if __name__ == "__main__":
    update()
