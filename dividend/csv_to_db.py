# -*- coding: utf-8 -*-
"""
csv_to_db.py — dividend_export.csv 로 MySQL market_making.dividend 를 통째로 갱신.

**CSV 가 배당의 원천데이터**다(사람이 직접 고칠 수 있는 파일). DB 는 그걸 그대로 옮겨담은 사본.
따라서 이 스크립트는 DB 를 비우고 CSV 내용으로 새로 채운다(부분 병합 아님).

  1) CSV 읽기            dividend/dividend_export.csv  (utf-8-sig, 20열)
  2) 테이블 보장          없으면 CREATE (db_initializer.init_dividend 와 동일 스키마)
  3) 백업                 dividend_bak_<날짜시각> 테이블로 현재 내용 복사(되돌리기용)
  4) 교체                 전체: TRUNCATE 후 INSERT / 연도지정: 그 연도만 DELETE 후 INSERT
  5) 검증                 행수·연도별·구분(MM/ARB) 출력

실행:
    python csv_to_db.py                 # 전체 교체 (CSV 전부 → DB)
    python csv_to_db.py 2026            # 2026년만 교체 (다른 연도 DB 데이터는 보존)
    python csv_to_db.py --year 2026     # 위와 동일
    python csv_to_db.py 다른파일.csv     # 다른 CSV 로 갱신
    python csv_to_db.py --no-backup     # 백업 테이블 생략

주의: MySQL 이 떠 있어야 한다(start_mysql.bat). 실패해도 CSV 는 건드리지 않는다.
"""

import os
import sys
import datetime as dt

import pandas as pd
import mysql.connector as mysql

# ── 설정 (dividend_store.py 와 동일) ─────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CSV_PATH = os.path.join(BASE_DIR, "dividend_export.csv")

DB_HOST, DB_PORT = "127.0.0.1", 3306
DB_USER, DB_PASSWORD = "root", ""
DB_NAME, DB_TABLE = "market_making", "dividend"

# CSV/DB 공통 컬럼 (원천 18 + 파생 2)
COLS = [
    "acptno", "공시일시", "회사명", "종목코드", "시장",
    "배당종류", "주당배당금_보통", "배당기준일", "배당구분",
    "공시제목", "공시주체",
    "주당배당금_종류", "주식배당_보통주", "시가배당율_보통", "배당금총액",
    "이사회결의일", "원문URL", "collected_at",
    "구분", "자회사공시",
]

_CREATE_SQL = f"""
CREATE TABLE IF NOT EXISTS {DB_TABLE} (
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


def load_csv(path=CSV_PATH):
    """CSV → DataFrame(COLS 순서). 없는 컬럼은 빈값, 빈문자열은 None(=DB NULL)."""
    if not os.path.exists(path):
        raise FileNotFoundError(f"CSV 없음: {path}")
    df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    missing = [c for c in COLS if c not in df.columns]
    if missing:
        print(f"[warn] CSV 에 없는 컬럼(빈값 처리): {missing}")
    df = df.reindex(columns=COLS).fillna("")
    df = df[df["acptno"].str.strip() != ""]                  # 접수번호 없는 행 제외
    df = df.drop_duplicates(subset="acptno", keep="last")    # 중복 접수번호 제거
    # 오래된 것부터 넣어 id 1 = 최초 공시(도착순)
    df = df.sort_values(["공시일시", "acptno"], kind="stable").reset_index(drop=True)
    return df


def update_db(df, backup=True, year=None):
    """DB 를 df 내용으로 교체한다.
      year=None : 전체 교체 (TRUNCATE 후 전량 INSERT, id 리셋)
      year='2026': **그 연도만** 교체 (DB 에서 그 연도 DELETE → CSV 의 그 연도만 INSERT).
                   다른 연도의 DB 데이터는 건드리지 않는다.
    backup=True 면 작업 전 현재 테이블을 dividend_bak_<날짜시각> 로 통째 복사."""
    conn = mysql.connect(host=DB_HOST, port=DB_PORT, user=DB_USER,
                         password=DB_PASSWORD, database=DB_NAME, charset="utf8mb4")
    cur = conn.cursor()
    cur.execute(_CREATE_SQL)

    cur.execute(f"SELECT COUNT(*) FROM {DB_TABLE}")
    before = cur.fetchone()[0]

    if backup and before:
        bak = f"{DB_TABLE}_bak_{dt.datetime.now():%Y%m%d_%H%M%S}"
        cur.execute(f"CREATE TABLE `{bak}` LIKE {DB_TABLE}")
        cur.execute(f"INSERT INTO `{bak}` SELECT * FROM {DB_TABLE}")
        conn.commit()
        print(f"[backup] 기존 {before}건 → `{bak}` 테이블로 보관")

    if year:                                   # ── 연도 지정: 그 연도만 교체 ──
        df = df[df["공시일시"].astype(str).str[:4] == str(year)]
        if df.empty:
            print(f"[update] CSV 에 {year}년 데이터가 없어 중단(DB 변경 없음)")
            cur.close(); conn.close()
            return before
        cur.execute(f"SELECT COUNT(*) FROM {DB_TABLE} WHERE LEFT(`공시일시`,4)=%s", (str(year),))
        old_y = cur.fetchone()[0]
        cur.execute(f"DELETE FROM {DB_TABLE} WHERE LEFT(`공시일시`,4)=%s", (str(year),))
    else:
        cur.execute(f"TRUNCATE TABLE {DB_TABLE}")             # 비우고(= id 리셋)

    cols_sql = ",".join(f"`{c}`" for c in COLS)
    ph       = ",".join(["%s"] * len(COLS))
    rows = [tuple(v if str(v).strip() != "" else None for v in r)
            for r in df[COLS].itertuples(index=False, name=None)]
    cur.executemany(f"INSERT INTO {DB_TABLE} ({cols_sql}) VALUES ({ph})", rows)
    conn.commit()

    cur.execute(f"SELECT COUNT(*) FROM {DB_TABLE}")
    after = cur.fetchone()[0]
    if year:
        print(f"[update] {year}년만 교체: DB {old_y}건 → CSV {len(df)}건 "
              f"(테이블 전체 {before} → {after}건, 다른 연도 보존)")
    else:
        print(f"[update] {before}건 → {after}건 (CSV {len(df)}행 기준 전체 교체)")

    # 검증 출력
    cur.execute(f"SELECT LEFT(`공시일시`,4) y, COUNT(*) FROM {DB_TABLE} GROUP BY y ORDER BY y")
    print("  연도별:", ", ".join(f"{y}:{c}" for y, c in cur.fetchall()))
    cur.execute(f"SELECT IFNULL(`구분`,'(일반)'), COUNT(*) FROM {DB_TABLE} GROUP BY `구분` ORDER BY 2 DESC")
    print("  구분별:", ", ".join(f"{g}:{c}" for g, c in cur.fetchall()))
    cur.execute(f"SELECT `공시일시`,`회사명`,`종목코드` FROM {DB_TABLE} ORDER BY id DESC LIMIT 1")
    last = cur.fetchone()
    if last:
        print(f"  최신행: {last[0]} {last[1]} {last[2]}")

    cur.close()
    conn.close()
    return after


def main(argv):
    path   = CSV_PATH
    backup = True
    year   = None
    args   = argv[1:]
    i = 0
    while i < len(args):
        a = args[i]
        if a == "--no-backup":
            backup = False
        elif a == "--year":                       # --year 2026
            i += 1
            year = args[i] if i < len(args) else None
        elif a.startswith("--year="):             # --year=2026
            year = a.split("=", 1)[1]
        elif a.isdigit() and len(a) == 4:         # 2026  (4자리 숫자 = 연도)
            year = a
        elif not a.startswith("-"):               # 그 외 인자 = CSV 경로
            path = a if os.path.isabs(a) else os.path.join(BASE_DIR, a)
        i += 1

    print(f"[csv_to_db] CSV = {path}")
    print(f"[csv_to_db] 대상 = {year + '년만' if year else '전체'}")
    df = load_csv(path)
    print(f"[csv_to_db] 읽음 {len(df)}행 · 기간 {df['공시일시'].min()} ~ {df['공시일시'].max()}")
    try:
        update_db(df, backup=backup, year=year)
    except mysql.Error as e:
        print(f"[error] DB 실패: {e}")
        print("        MySQL 이 떠 있는지 확인하세요 (start_mysql.bat).")
        return 1
    print("[csv_to_db] 완료")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
