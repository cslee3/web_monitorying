# -*- coding: utf-8 -*-
"""
_kind_collect.py — KIND 배당공시 수집 실행 (CSV 기반, DB 없음).

  dividend_export.csv 의 가장 최신 공시일자에서 2영업일 전부터 오늘까지 KIND에서 긁어
  CSV를 갱신한다. (SQLite/xlsx 없음 — 평면 CSV가 곧 저장소이자 DB 적재용 원천 데이터)

사용:
  python _kind_collect.py                # 오늘까지
  python _kind_collect.py 2026-07-14      # 그 날짜까지 (재현/테스트)
  python _kind_collect.py 2026-07-14 2026-01-01   # 그 날짜까지 + 시작일 강제(백필)
"""
import sys

import _kind_store as ks


def preview(n=15):
    # 컬럼은 2026-08 에 영문으로 바뀌었다(disclosed_at, corp_name …).
    # 옛 한글 이름도 남은 파일이 있을 수 있어 둘 다 받아준다.
    df, _ = ks.load_data()
    if df.empty:
        print("(CSV 비어있음)")
        return
    want = [("disclosed_at",   "공시일시"),
            ("corp_name",      "회사명"),
            ("stock_code",     "종목코드"),
            ("market",         "시장"),
            ("dividend_class", "배당구분"),
            ("dps_common",     "주당배당금_보통"),
            ("record_date",    "배당기준일")]
    cols, sort_by = [], None
    for en, ko in want:
        c = en if en in df.columns else (ko if ko in df.columns else None)
        if c:
            cols.append(c)
            if sort_by is None:
                sort_by = c
    if not cols:
        print("(표시할 컬럼을 못 찾음)")
        return
    print(df.sort_values(sort_by, ascending=False)[cols].head(n).to_string(index=False))


if __name__ == "__main__":
    as_of     = sys.argv[1] if len(sys.argv) > 1 else None
    from_date = sys.argv[2] if len(sys.argv) > 2 else None
    r = ks.collect(as_of=as_of, from_date=from_date)
    print("\n================ 수집 요약 ================")
    print(f" 조회기간 : {r['from']} ~ {r['to']}")
    print(f" 신규     : {r['new']}건")
    print(f" CSV 총계 : {r['total']}건")
    print()
    preview()
    sys.stdout.flush()
