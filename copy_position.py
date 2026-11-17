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
    python copy_position.py               # 복사만
    python copy_position.py --dry-run     # 무엇을 할지만 출력
    python copy_position.py --force       # 같은 날짜가 있어도 강행
    python copy_position.py --shutdown    # 일과종료 전체 (복사~프로그램 종료)
    python copy_position.py --quit-excel  # Excel 만 저장·종료
    python copy_position.py --kill-procs  # 외부 프로그램만 종료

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

# ── 일과 종료 자동 루틴 ─────────────────────────────────────────────────────
#  매일 SHUTDOWN_TIME 에 순서대로:
#    ① Copy Position (Position → T-1_Position)
#    ② 모니터 정지 (콘솔 't' 와 동일) — Excel COM 참조를 놓게 한다
#    ③ 워크북 저장 후 Excel 종료
#    ④ 외부 프로그램 종료 (HetsDde / HETS / LogReceiver)
#  ②를 먼저 하는 이유: 리더가 시트를 붙잡고 있으면 Excel 이 완전히 안 닫힌다.
#  저장은 반드시 한다 — ①에서 쓴 T-1_Position 이 저장 안 되면 복사가 헛일이 된다.
SHUTDOWN_ENABLED  = True
SHUTDOWN_TIME     = (20, 30)   # 오후 8시 30분
SHUTDOWN_WEEKDAYS_ONLY = True  # 주말엔 실행 안 함
SAVE_BEFORE_QUIT  = True       # False 로 두면 저장 없이 종료(복사분 유실 주의)
QUIT_EXCEL        = True       # False 면 복사·모니터정지까지만
RELEASE_WAIT_SEC  = 5          # 모니터 정지 후 COM 참조가 풀리길 기다리는 시간
MAX_TRIES_PER_DAY = 3          # 실패해도 하루 이 횟수까지만 시도(대화상자 폭주 방지)
EXIT_AFTER_SHUTDOWN = False    # True 면 예약 실행 성공 후 serve.py 자신도 종료
                               #  (기본 False — 살려둬야 다음 날 예약이 다시 돈다)
EXIT_DELAY_SEC    = 3          # 로그가 기록될 시간을 주고 종료

# ④ 함께 내릴 외부 프로그램. **Excel 을 닫은 뒤에** 종료한다 —
#    HetsDde 가 Excel 에 DDE 를 물려주고 있어, 먼저 죽이면 Excel 쪽에 오류가 뜬다.
#    순서대로 종료: DDE 공급 → 본체 → 로그 수신
KILL_PROCESSES = ["HetsDde.exe", "HETS.exe", "LogReceiver.exe"]
KILL_GRACE_SEC = 5             # 정상 종료를 기다리는 시간. 넘기면 강제 종료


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
    try:
        xl = _rty(lambda: win32com.client.GetActiveObject("Excel.Application"))
    except pywintypes.com_error as e:
        hr = e.args[0] if e.args else 0
        if hr == -2147221021:                     # MK_E_UNAVAILABLE
            raise RuntimeError("Excel 이 실행되어 있지 않습니다") from None
        raise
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

    # ── 중복 실행 방지: T-1_Position 의 **전체 기준일자**를 확인 ──
    #    마지막 행만 보면 놓친다 — 다른 날짜가 뒤에 한 번 더 들어간 경우
    #    같은 날짜가 이미 중간에 있어도 못 잡는다. A열을 통째로 훑는다.
    base_date = _as_date(vals[0][0]) if vals and vals[0] else None
    dup_rows  = 0
    if base_date is not None and last >= FIRST_ROW:
        col = _rty(lambda: dst.Range(f"A{FIRST_ROW}:A{last}").Value)
        dup_rows = sum(1 for r in (col or []) if _as_date(r[0]) == base_date)
    dup = dup_rows > 0

    msg = (f"{SRC_SHEET}!{src_addr} ({cnt}행) → {DST_SHEET}!A{paste_row} "
           f"기준일자 {_fmt(base_date)}")
    if verbose:
        print(f"[copy_pos] {msg}")
        print(f"[copy_pos] {DST_SHEET} 마지막 행 {last} → {paste_row} 부터 붙여넣기")
    if dup:
        if not force:
            return -1, (f"기준일자 {_fmt(base_date)} 가 {DST_SHEET} 에 이미 {dup_rows}행 "
                        f"있습니다. 중복 누적을 막았습니다. 강행하려면 --force")
        if verbose:
            print(f"[copy_pos] 경고: 기준일자 {_fmt(base_date)} 가 이미 {dup_rows}행 "
                  f"있으나 --force 로 강행합니다")
    if dry_run:
        return 0, "dry-run — 실제로 쓰지 않았습니다"

    # ── 값만 쓰기 (클립보드 미사용) ──
    tgt = f"A{paste_row}:{last_col}{paste_row + cnt - 1}"
    _rty(lambda: dst.Range(tgt).__setattr__("Value", vals))

    if verbose:
        print(f"[copy_pos] 완료 — {cnt}행 기록 ({DST_SHEET}!{tgt})")
    return cnt, f"{cnt}행 붙여넣기 완료"


def kill_processes(names=None, verbose=True):
    """지정한 프로그램들을 종료. (종료한 개수, 메시지) 반환.

    먼저 정상 종료(terminate)를 요청하고 KILL_GRACE_SEC 를 기다린 뒤,
    그래도 남아 있으면 강제 종료(kill)한다. 안 떠 있으면 조용히 넘어간다."""
    import psutil
    names = names if names is not None else KILL_PROCESSES
    wanted = {n.lower() for n in names}
    procs = []
    for p in psutil.process_iter(["name"]):
        try:
            if (p.info["name"] or "").lower() in wanted:
                procs.append(p)
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue
    if not procs:
        return 0, "종료할 프로그램 없음"

    found = ", ".join(sorted({p.info["name"] for p in procs}))
    for p in procs:
        try:
            p.terminate()
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            pass
    gone, alive = psutil.wait_procs(procs, timeout=KILL_GRACE_SEC)
    forced = 0
    for p in alive:                       # 정상 종료를 안 받으면 강제로
        try:
            p.kill()
            forced += 1
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            pass
    msg = f"{len(procs)}개 종료 ({found})" + (f", 강제 {forced}개" if forced else "")
    if verbose:
        print(f"[kill] {msg}")
    return len(procs), msg


# ── 일과 종료 루틴 ──────────────────────────────────────────────────────────
def shutdown(pause_monitors=None, dry_run=False, force=False, verbose=True, log=None):
    """① Copy Position → ② 모니터 정지 → ③ 저장 후 Excel 종료.

    pause_monitors : 모니터를 멈추는 함수(serve.py 가 넘겨준다). None 이면 건너뜀.
    반환 (성공여부, 단계별 메시지 리스트)
    """
    def say(m):
        if verbose:
            print(f"[shutdown] {m}")
        if log:
            log.warning(f"일과종료: {m}")

    steps, ok = [], True

    def _pause(wait=True):
        if pause_monitors is not None:
            try:
                pause_monitors()
                steps.append("② 모니터 정지")
            except Exception as e:             # noqa: BLE001
                steps.append(f"② 모니터 정지 실패 — {e}")
            say(steps[-1])
            if wait and not dry_run:
                time.sleep(RELEASE_WAIT_SEC)   # 리더가 ws 참조를 놓을 시간
        else:
            steps.append("② 모니터 정지 생략(핸들 없음)")
            say(steps[-1])

    # ① Copy Position
    try:
        n, msg = copy_position(dry_run=dry_run, force=force, verbose=False)
        if n < 0:
            steps.append(f"① 복사 건너뜀 — {msg}")   # 중복이면 정상적인 건너뜀
        else:
            steps.append(f"① 복사 {msg}")
    except Exception as e:                     # noqa: BLE001
        ok = False
        fail = f"① 복사 실패 — {e}"
        steps.append(fail)
        say(fail)
        # 복사가 안 됐으면 Excel 은 닫지 않지만 **모니터는 멈춘다**.
        # Excel 이 이미 닫힌 채로 남겨 두면 리더가 밤새 재접속을 시도하며 로그를
        # 하루 ~200MB 씩 쌓았다(2026-10-23·10-29·11-06·11-10). 장은 끝났으니 멈춰도 된다.
        _pause(wait=False)
        steps.append(fail)                      # 호출부가 steps[-1] 로 실패 사유를 남긴다
        return ok, steps
    say(steps[-1])

    # ② 모니터 정지 — Excel COM 참조를 놓게 한다
    _pause()

    # ③ 저장 후 Excel 종료
    if not QUIT_EXCEL:
        steps.append("③ Excel 종료 생략(QUIT_EXCEL=False)")
        say(steps[-1])
        return ok, steps
    if dry_run:
        steps.append("③ dry-run — 저장·종료하지 않음")
        say(steps[-1])
        return ok, steps
    try:
        xl, wb = _get_book()
        if SAVE_BEFORE_QUIT:
            saved, smsg = _save_workbook(xl, wb)
            steps.append(f"③ {smsg}")
            say(steps[-1])
            if not saved:
                # 저장이 안 됐는데 닫으면 ①에서 넣은 T-1_Position 이 날아간다.
                ok = False
                steps.append("③ 저장 실패 — Excel 을 닫지 않습니다")
                say(steps[-1])
                return ok, steps
        with _alerts_off(xl):
            _rty(lambda: xl.Quit())
        steps.append("③ Excel 종료")
        say(steps[-1])
    except Exception as e:                     # noqa: BLE001
        ok = False
        steps.append(f"③ 저장/종료 실패 — {e}")
        say(steps[-1])
        return ok, steps                        # Excel 이 안 닫혔으면 나머지도 건드리지 않는다

    # ④ 외부 프로그램 종료 — Excel 을 닫은 뒤에 해야 DDE 오류가 안 난다
    if KILL_PROCESSES:
        try:
            _, kmsg = kill_processes(verbose=False)
            steps.append(f"④ {kmsg}")
        except Exception as e:                 # noqa: BLE001
            steps.append(f"④ 프로그램 종료 실패 — {e}")
        say(steps[-1])
    return ok, steps


def scheduler(pause_monitors=None, log=None, interval=30, on_success=None):
    """매일 SHUTDOWN_TIME 에 shutdown() 을 실행. serve.py 가 스레드로 띄운다.

    ⚠ 실패해도 **하루 MAX_TRIES_PER_DAY 회까지만** 시도한다.
      무한 재시도로 두면, 저장이 막힌 상태(읽기전용·동기화 충돌 등)에서
      30초마다 저장을 시도해 '다른 이름으로 저장' 대화상자가 계속 쌓이고,
      모달 창 하나만 떠도 Excel COM 이 막혀 리더까지 멎는다. 실제로 겪었다.
      시도 소진 후에는 사람이 볼 수 있게 로그만 남기고 다음 날까지 쉰다."""
    pythoncom.CoInitialize()
    done_date = None      # 성공했거나 시도를 소진한 날짜
    tries     = 0
    try_date  = None
    if log:
        log.warning(f"일과종료 예약 {SHUTDOWN_TIME[0]:02d}:{SHUTDOWN_TIME[1]:02d} "
                    f"({'평일만' if SHUTDOWN_WEEKDAYS_ONLY else '매일'}, "
                    f"{'사용' if SHUTDOWN_ENABLED else '미사용'}, "
                    f"최대 {MAX_TRIES_PER_DAY}회, "
                    f"서버종료 {'함' if EXIT_AFTER_SHUTDOWN else '안함'})")
    while True:
        try:
            now = datetime.datetime.now()
            if (SHUTDOWN_ENABLED and done_date != now.date()
                    and (not SHUTDOWN_WEEKDAYS_ONLY or now.weekday() < 5)
                    and (now.hour, now.minute) >= SHUTDOWN_TIME):
                if try_date != now.date():          # 날짜가 바뀌면 시도 횟수 초기화
                    try_date, tries = now.date(), 0
                tries += 1
                ok, steps = shutdown(pause_monitors=pause_monitors, verbose=False, log=log)
                if ok:
                    done_date = now.date()
                    # 일과가 끝났으니 서버 프로세스도 내린다. **성공했을 때만** —
                    # 실패한 채로 닫으면 무엇이 잘못됐는지 볼 수 없다.
                    if EXIT_AFTER_SHUTDOWN and on_success is not None:
                        if log:
                            log.warning(f"일과종료: 서버 프로세스 종료 ({EXIT_DELAY_SEC}초 후)")
                        time.sleep(EXIT_DELAY_SEC)
                        on_success()
                elif tries >= MAX_TRIES_PER_DAY:
                    done_date = now.date()          # 오늘은 그만 — 사람이 처리할 몫
                    if log:
                        log.error(f"일과종료 {tries}회 실패 — 오늘은 중단합니다. "
                                  f"마지막: {steps[-1] if steps else '알 수 없음'}")
                elif log:
                    log.error(f"일과종료 실패({tries}/{MAX_TRIES_PER_DAY}) — "
                              f"{steps[-1] if steps else '알 수 없음'}")
        except Exception as e:                      # noqa: BLE001
            if log:
                log.error(f"일과종료 스케줄러 오류: {e}")
            done_date = datetime.date.today()       # 예외도 하루 쉰다
        time.sleep(interval)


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


class _alerts_off:
    """DisplayAlerts 를 잠깐 끄고 **반드시 되돌리는** 컨텍스트.
    켜둔 채 끝내면 그 Excel 세션에서 다른 경고까지 조용히 삼켜진다."""

    def __init__(self, xl):
        self.xl = xl
        self.prev = True

    def __enter__(self):
        try:
            self.prev = _rty(lambda: self.xl.DisplayAlerts)
        except Exception:                  # noqa: BLE001
            self.prev = True
        try:
            _rty(lambda: self.xl.__setattr__("DisplayAlerts", False))
        except Exception:                  # noqa: BLE001
            pass
        return self

    def __exit__(self, *exc):
        try:
            _rty(lambda: self.xl.__setattr__("DisplayAlerts", self.prev))
        except Exception:                  # noqa: BLE001
            pass                            # Excel 이 이미 닫혔으면 무시
        return False


def _save_workbook(xl, wb):
    """워크북 저장. (성공여부, 메시지) 반환.

    ⚠ DisplayAlerts 는 **저장 전에** 꺼야 한다. 저장 중 Excel 이 대화상자를 띄우면
      (읽기전용·경로 없음 등) 자동화가 그 앞에서 멈추고 화면에 '다른 이름으로 저장'
      창이 남는다. 끄고 나면 대화상자 대신 예외로 돌아오므로 처리할 수 있다.
    저장이 불가능한 상태면 시도조차 하지 않고 사유를 돌려준다."""
    if _rty(lambda: wb.ReadOnly):
        return False, "읽기전용으로 열려 있어 저장할 수 없음(다른 곳에서 사용 중일 수 있음)"
    if not str(_rty(lambda: wb.Path) or "").strip():
        return False, "저장 경로가 없음(한 번도 저장한 적 없는 새 문서)"
    if _rty(lambda: wb.Saved):
        return True, "변경 없음(저장 생략)"
    try:
        with _alerts_off(xl):          # 저장 중 대화상자가 뜨면 자동화가 멈춘다
            _rty(lambda: wb.Save())
    except pywintypes.com_error as e:
        return False, f"저장 실패 {e.args[0] if e.args else ''}"
    return (True, "저장 완료") if _rty(lambda: wb.Saved) else (False, "저장했으나 반영 안 됨")


def quit_excel(save=None, verbose=True):
    """워크북 저장 후 Excel 종료 (수동 실행용). (성공여부, 메시지) 반환."""
    if save is None:
        save = SAVE_BEFORE_QUIT
    xl, wb = _get_book()
    msg = "저장 생략"
    if save:
        ok, msg = _save_workbook(xl, wb)
        if verbose:
            print(f"[quit] {msg}")
        if not ok:
            return False, msg          # 저장 실패면 닫지 않는다 — 작업분이 날아간다
    with _alerts_off(xl):
        _rty(lambda: xl.Quit())
    if verbose:
        print("[quit] Excel 종료")
    return True, msg


def main(argv):
    dry   = "--dry-run" in argv
    force = "--force" in argv
    pythoncom.CoInitialize()

    # 일과 종료 전체 루틴 (복사 → 저장 → Excel 종료). 모니터 정지는 serve.py 몫이라
    # 단독 실행에서는 생략된다.
    if "--shutdown" in argv:
        ok, steps = shutdown(dry_run=dry, force=force)
        print("[shutdown] " + ("완료" if ok else "실패"))
        return 0 if ok else 1

    # 외부 프로그램만 종료
    if "--kill-procs" in argv:
        if dry:
            import psutil
            live = sorted({p.info["name"] for p in psutil.process_iter(["name"])
                           if (p.info["name"] or "").lower() in {n.lower() for n in KILL_PROCESSES}})
            print(f"[kill] dry-run — 대상 {KILL_PROCESSES}, 실행중: {live or '없음'}")
            return 0
        kill_processes()
        return 0

    # Excel 종료만
    if "--quit-excel" in argv:
        if dry:
            print("[quit] dry-run — 실제로 닫지 않음")
            return 0
        try:
            quit_excel(save=("--no-save" not in argv))
        except Exception as e:             # noqa: BLE001
            print(f"[quit] 실패: {e}")
            return 1
        return 0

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
