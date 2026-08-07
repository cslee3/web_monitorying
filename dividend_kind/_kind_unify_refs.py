# -*- coding: utf-8 -*-
"""
_kind_unify_refs.py — 이미 저장된 KIND 수집분의 **접수번호·원문링크를 DART 기준으로 통일**.

세부내용(배당금·기준일 등)은 KIND 파싱 결과를 그대로 두고,
acptno / 원문URL 만 DART 값으로 바꾼다. 두 시스템이 접수번호가 달라
같은 공시가 중복 저장되고, 원문 링크 모양도 갈리던 문제를 없앤다.

매칭 방법
  DART 공시목록을 **기간 단위로 한 번씩만** 조회(월 단위 분할, 종목코드 조회는 생략)해
  (회사명, 공시일자) 로 대응시킨다. 같은 회사·같은 날 여러 건이면 순서대로 소진.

실행:
    python _kind_unify_refs.py                  # CSV 전체 대상
    python _kind_unify_refs.py 2026             # 2026년만
    python _kind_unify_refs.py --dry-run        # 바꾸지 않고 매칭률만 확인
"""

import os
import re
import sys
import time
import datetime as dt

import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CSV_PATH = os.path.join(BASE_DIR, "dividend_export.csv")
sys.path.insert(0, os.path.join(os.path.dirname(BASE_DIR), "dividend"))

import dart_web as dart          # noqa: E402


def _norm_name(s):
    return re.sub(r"\s+|\(주\)|주식회사", "", str(s or ""))


def _month_ranges(d0, d1):
    """[d0, d1] 을 월 단위 (from, to) 로 쪼갠다 — DART 목록 페이징 부담 완화."""
    cur = dt.date(d0.year, d0.month, 1)
    while cur <= d1:
        nxt = dt.date(cur.year + cur.month // 12, cur.month % 12 + 1, 1)
        yield max(cur, d0).strftime("%Y-%m-%d"), min(nxt - dt.timedelta(days=1), d1).strftime("%Y-%m-%d")
        cur = nxt


def build_index(d0, d1, verbose=True):
    """DART 목록 → {(회사명정규화, 날짜): [(acptno, 원문URL), ...]}"""
    idx = {}
    for frm, to in _month_ranges(d0, d1):
        try:
            df = dart.fetch_dividend_disclosures(frm, to, verbose=False, resolve_codes=False)
        except Exception as e:                     # noqa: BLE001
            print(f"  ! {frm}~{to} 조회 실패: {e}")
            continue
        for r in df.itertuples():
            idx.setdefault((_norm_name(r.회사명), str(r.공시일시)[:10]), []).append(
                (str(r.acptno), str(r.원문URL)))
        if verbose:
            print(f"  {frm}~{to}: DART {len(df)}건 (누적 키 {len(idx)})", flush=True)
        time.sleep(0.5)
    return idx


def unify(csv_path=CSV_PATH, year=None, dry_run=False):
    df = pd.read_csv(csv_path, dtype=str, keep_default_na=False)
    target = df["source_url"].str.contains("kind.krx.co.kr", na=False)
    if year:
        target &= df["disclosed_at"].str[:4] == str(year)
    n0 = int(target.sum())
    print(f"[unify] CSV {len(df)}행 · KIND 링크 {n0}건 대상"
          + (f" ({year}년)" if year else ""))
    if not n0:
        return 0

    dates = df.loc[target, "disclosed_at"].str[:10]
    d0 = dt.date.fromisoformat(dates.min())
    d1 = dt.date.fromisoformat(dates.max())
    print(f"[unify] DART 목록 조회 {d0} ~ {d1}")
    idx = build_index(d0, d1)

    pool = {k: list(v) for k, v in idx.items()}
    hit = 0
    for i in df.index[target]:
        key = (_norm_name(df.at[i, "corp_name"]), df.at[i, "disclosed_at"][:10])
        if pool.get(key):
            acpt, url = pool[key].pop(0)
            if not dry_run:
                df.at[i, "acptno"]  = acpt
                df.at[i, "source_url"] = url
            hit += 1
    print(f"[unify] 매칭 {hit}/{n0}건 ({hit/n0*100:.1f}%)")

    if dry_run:
        print("[unify] --dry-run 이라 저장하지 않음")
        return hit
    df = df.drop_duplicates(subset="acptno", keep="last")     # 접수번호 통일로 생긴 중복 제거
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"[unify] 저장 완료: {csv_path} ({len(df)}행)")
    return hit


if __name__ == "__main__":
    yr, dry = None, False
    for a in sys.argv[1:]:
        if a == "--dry-run":
            dry = True
        elif a.isdigit() and len(a) == 4:
            yr = a
    unify(year=yr, dry_run=dry)
