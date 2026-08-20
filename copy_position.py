# -*- coding: utf-8 -*-
"""
copy_position.py — DashBoard 의 [Copy Pos] 버튼과 같은 일을 파이썬으로.

원본 VBA (Goldilocks 모듈, CopyPosToT_1Pos):
    Startrow = 3
    endrow   = 3 + Range("PosCnt") - 1        ' PosCnt = Position!$AI$1
    Position!A{3}:AG{endrow} 를 Copy
    T-1_Position!A3 → End(xlDown) → Offset(1,0) 위치에
    PasteSpecial xlPasteValues                ' 값만, 맨 아래에 이어붙임

즉 **오늘 Position 을 T-1_Position 아래에 값으로 누적**한다. 장 마감 후
당일 포지션을 전일(T-1) 이력으로 넘겨 다음 날 전일대비 계산의 기준을 만드는 작업.

VBA 와 다르게 한 점 (동작 결과는 같고, 깨지는 경우만 없앴다)
  · 클립보드·Select 를 쓰지 않는다 — 값을 읽어 바로 써 넣는다.
    사용자가 그 사이 다른 셀을 만지거나 클립보드를 쓰면 VBA 쪽은 어긋난다.
  · 마지막 행을 **아래에서 위로**(End(xlUp)) 찾는다.
    VBA 의 Range("A3").End(xlDown) 은 데이터가 0~1행이면 시트 끝(1048576행)으로
    튀어 엉뚱한 곳에 붙는다.
  · 같은 기준일자가 이미 들어가 있으면 경고한다(중복 실행 방지). 강행하려면 --force.

실행:
    python copy_position.py            # 확인 후 붙여넣기
    python copy_position.py --dry-run  # 무엇을 할지만 출력
    python copy_position.py --force    # 같은 날짜가 있어도 강행

Excel COM 규칙은 reader_ssf.py 와 동일하게 지킨다(스레드면 CoInitialize,
컬렉션은 인덱스 순회, 호출 거부 시 재시도).
"""

import sys
import time
import datetime

import pythoncom
import pywintypes
import win32com.client

from common import BOOK_NAME

_COM_BUSY = {-2147418111, -2147417846}   # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER

SRC_SHEET  = "Position"
DST_SHEET  = "T-1_Position"
FIRST_ROW  = 3      # 데이터 시작 행 (VBA Startrow)
N_COLS     = 33     # A~AG (VBA startcol=1, endcol=33)
CNT_NAME   = "PosCnt"   # 이름정의 → Position!$AI$1

BUSY_RETRIES  = 8
BUSY_WAIT_SEC = 1.0


def _rty(fn):
    """Excel 이 바쁠 때(셀 편집·대화상자) 잠깐 쉬었다 재시도."""
    for i in range(BUSY_RETRIES):
        try:
            return fn()
        except pywintypes.com_error as e:
            if (e.args[0] if e.args else 0) not in _COM_BUSY or i == BUSY_RETRIES - 1:
                raise
            time.sleep(BUSY_WAIT_SEC)


def _get_book():
    """열려 있는 Excel 에서 모니터링 워크북을 찾는다.
    COM 컬렉션은 파이썬 for 로 돌리면 안 된다 — 인덱스 순회."""
    xl = _rty(lambda: win32com.client.GetActiveObject("Excel.Application"))
    for i in range(1, _rty(lambda: xl.Workbooks.Count) + 1):
        wb = _rty(lambda i=i: xl.Workbooks.Item(i))
        if BOOK_NAME.lower() in str(_rty(lambda: wb.Name)).lower():
            return xl, wb
    raise RuntimeError(f"'{BOOK_NAME}' 이(가) Excel 에 열려있지 않습니다")


def _col_letter(n):
    """1 → A, 33 → AG"""
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def copy_position(dry_run=False, force=False, verbose=True):
    """Position → T-1_Position 값 누적. (붙여넣은 행수, 메시지) 반환."""
    xl, wb = _get_book()
    src = _rty(lambda: wb.Sheets(SRC_SHEET))
    dst = _rty(lambda: wb.Sheets(DST_SHEET))

    # ── 복사 범위 (VBA 와 동일하게 PosCnt 로 행수 결정) ──
    cnt = _rty(lambda: xl.Range(CNT_NAME).Value)
    try:
        cnt = int(cnt)
    except (TypeError, ValueError):
        raise RuntimeError(f"이름정의 '{CNT_NAME}' 값을 읽을 수 없습니다: {cnt!r}")
    if cnt <= 0:
        return 0, f"{CNT_NAME}={cnt} — 복사할 행이 없습니다"

    last_col = _col_letter(N_COLS)
    end_row  = FIRST_ROW + cnt - 1
    src_addr = f"A{FIRST_ROW}:{last_col}{end_row}"
    vals = _rty(lambda: src.Range(src_addr).Value)

    # ── 붙여넣을 위치: 아래에서 위로 찾은 마지막 행 + 1 ──
    #    VBA 의 End(xlDown) 은 데이터가 없을 때 시트 끝으로 튄다.
    xlUp = -4162
    last = _rty(lambda: dst.Cells(dst.Rows.Count, 1).End(xlUp).Row)
    if last < FIRST_ROW - 1:
        last = FIRST_ROW - 1
    paste_row = last + 1

    # ── 중복 실행 방지: 같은 기준일자가 이미 있으면 경고 ──
    base_date = vals[0][0] if vals and vals[0] else None
    dup = False
    if base_date is not None and last >= FIRST_ROW:
        prev = _rty(lambda: dst.Cells(last, 1).Value)
        dup = (_as_date(prev) is not None and _as_date(prev) == _as_date(base_date))

    msg = (f"{SRC_SHEET}!{src_addr} ({cnt}행) → {DST_SHEET}!A{paste_row} "
           f"기준일자 {_fmt(base_date)}")
    if verbose:
        print(f"[copy_pos] {msg}")
        print(f"[copy_pos] {DST_SHEET} 마지막 행 {last} → {paste_row} 부터 붙여넣기")
    if dup:
        if not force:
            return -1, (f"이미 같은 기준일자({_fmt(base_date)})가 {DST_SHEET} 끝에 있습니다. "
                        f"중복 누적을 막았습니다. 강행하려면 --force")
        if verbose:
            print("[copy_pos] 경고: 같은 기준일자가 이미 있으나 --force 로 강행합니다")
    if dry_run:
        return 0, "dry-run — 실제로 쓰지 않았습니다"

    # ── 값만 쓰기 (클립보드 미사용) ──
    tgt = f"A{paste_row}:{last_col}{paste_row + cnt - 1}"
    _rty(lambda: dst.Range(tgt).__setattr__("Value", vals))

    if verbose:
        print(f"[copy_pos] 완료 — {cnt}행 기록 ({DST_SHEET}!{tgt})")
    return cnt, f"{cnt}행 붙여넣기 완료"


def _as_date(v):
    if hasattr(v, "year"):
        try:
            return datetime.date(v.year, v.month, v.day)
        except Exception:      # noqa: BLE001
            return None
    return None


def _fmt(v):
    d = _as_date(v)
    return d.isoformat() if d else str(v)


def main(argv):
    dry   = "--dry-run" in argv
    force = "--force" in argv
    pythoncom.CoInitialize()
    try:
        n, msg = copy_position(dry_run=dry, force=force)
    except Exception as e:                 # noqa: BLE001
        print(f"[copy_pos] 실패: {e}")
        return 1
    if n < 0:
        print(f"[copy_pos] 중단: {msg}")
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
