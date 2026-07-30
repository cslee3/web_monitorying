# -*- coding: utf-8 -*-
"""
_kind_backfill.py — KIND 배당공시 과거 대량 수집(백필). 월 단위로 dividend_export.csv 에 누적.

  중복은 acptno 로 자동 스킵되므로, 중간에 끊겨도 다시 실행하면 이어서 채운다.

사용:
  python _kind_backfill.py 2025          # 2025년 전체
  python _kind_backfill.py 2025 3 6      # 2025년 3~6월만
"""
import sys
import datetime as dt

import _kind_store as ks


def run(year, m0=1, m1=12):
    today = dt.date.today()
    total_new = 0
    for m in range(m0, m1 + 1):
        if (year, m) > (today.year, today.month):
            break
        frm = f"{year:04d}-{m:02d}-01"
        month_end = dt.date(year + m // 12, (m % 12) + 1, 1) - dt.timedelta(days=1)
        to = min(month_end, today).strftime("%Y-%m-%d")
        try:
            r = ks.collect(from_date=frm, as_of=to, verbose=False)
            total_new += r["new"]
            print(f"[{frm}~{to}] 신규 {r['new']} / CSV총 {r['total']}", flush=True)
        except Exception as e:                       # noqa: BLE001
            print(f"[{frm}~{to}] 실패: {type(e).__name__} {e}  (재실행하면 이어서 채움)",
                  flush=True)
            break
    print(f"\n{year} 백필 종료. 신규 {total_new}건.", flush=True)


if __name__ == "__main__":
    year = int(sys.argv[1]) if len(sys.argv) > 1 else dt.date.today().year
    m0 = int(sys.argv[2]) if len(sys.argv) > 2 else 1
    m1 = int(sys.argv[3]) if len(sys.argv) > 3 else 12
    run(year, m0, m1)
