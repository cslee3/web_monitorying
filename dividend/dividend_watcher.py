# -*- coding: utf-8 -*-
"""
배당결정 공시 실시간 워처 (long-running process).

  - ds.update()(증분·중복제거)를 일정 간격으로 반복 호출한다.
  - 새 공시가 들어오면 그 자리에서 회사/배당금/기준일을 출력한다.
  - 별도 로그 파일은 두지 않는다 → 콘솔 출력 + DB 적재가 곧 기록(로그).
  - Ctrl+C 로 안전 종료.

실행:
    python dividend_watcher.py
멈춤:
    Ctrl+C

장시간 켜두는 용도라, 장중(평일 낮)에는 촘촘히, 그 외 시간엔 느슨하게 확인한다.
네트워크 오류가 나도 죽지 않고 다음 주기에 재시도한다.
"""

import os
import sys
import time
import signal
import datetime as dt

try:
    import winsound                 # Windows 표준 라이브러리(소리 알림)
except ImportError:
    winsound = None

import dividend_store as ds

# %% ────────────────────────────────────────────────────────────────────────
#    설정
# ────────────────────────────────────────────────────────────────────────────
ACTIVE_INTERVAL = 300       # 장중 폴링(확인) 간격(초) = 5분
IDLE_INTERVAL = 1800        # 장외/휴일 폴링 간격(초, 30분)
ACTIVE_HOURS = (7, 21)      # 촘촘히 확인할 시간대 [시작시, 끝시) — 공시 접수 시간대
WEEKDAYS_ONLY = True        # True면 주말엔 IDLE 간격으로만 확인
EXPORT_ON_NEW = True        # 새 공시가 잡히면 CSV도 갱신
SOUND_ON_NEW = True         # 새 공시가 잡히면 소리 알림(Windows)
MARKET = "전체"             # '전체' | '유가' | '코스닥' | '코넥스'
HOURLY_SUMMARY = True       # 1시간마다 상태 프린트 + 지난 1시간 요약(없으면 '없음')
HOURLY_SECONDS = 3600       # 상태/요약 프린트 주기(초). 기본 1시간

_STOP = False               # Ctrl+C 플래그

# 세션 상태 — status 출력에 사용
_STATE = {
    "started_at": None,     # 워처 시작 시각(datetime)
    "cycles": 0,            # 지금까지 돈 주기 수
    "session_new": 0,       # 이번 가동 중 새로 잡은 공시 누적
    "last_new_at": None,    # 마지막으로 신규가 잡힌 시각(문자열)
    "last_new_desc": None,  # 마지막 신규 공시 요약
    "last_result": None,    # 최근 update() 반환값
    "next_check_at": None,  # 다음 확인 예정 시각(datetime)
    "hour_start": None,     # 이번 1시간 구간 시작(datetime)
    "hour_rows": [],        # 이번 1시간에 잡은 신규 공시 행들
}


# %% ────────────────────────────────────────────────────────────────────────
#    도우미
# ────────────────────────────────────────────────────────────────────────────
def _ts():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _is_active(now=None):
    """지금이 '장중(촘촘히 볼)' 시간대인지."""
    now = now or dt.datetime.now()
    if WEEKDAYS_ONLY and now.weekday() >= 5:      # 5=토, 6=일
        return False
    return ACTIVE_HOURS[0] <= now.hour < ACTIVE_HOURS[1]


def _rows_since(cycle_start):
    """이번 주기에 새로 저장된 행(회사/배당금/기준일)을 읽어온다. (MySQL)"""
    return ds.rows_since(cycle_start)


def _csv_mismatch():
    """CSV 행수 != DB 행수면 어긋난 것(뒤처졌거나, 뒤에 초과분이 남았거나).
    → DB 기준으로 CSV를 다시 만들어 맞춘다(초과분 잘림/누락분 채움).
    CSV를 못 읽으면(열려있음 등) 판단 보류하고 False."""
    db_n = ds.count()
    csv_path = ds._export_path()
    if not os.path.exists(csv_path):
        return db_n > 0
    try:
        import pandas as pd
        df = pd.read_csv(csv_path, dtype=str, encoding="utf-8-sig")
        csv_n = len(df)
    except Exception:                                # noqa: BLE001
        return False                                 # 못 읽으면 보류(어차피 쓰기도 실패)
    return csv_n != db_n


def _print_new(rows):
    for 공시일시, 회사명, 종목코드, 배당구분, 배당금, 주식배당, 기준일 in rows:
        val = (f"주당 {배당금}원" if 배당금 else
               (f"주식배당 {주식배당}" if 주식배당 else "배당액 미상"))
        print(f"    ● {공시일시}  {회사명}({종목코드 or '-'})  "
              f"[{배당구분 or '-'}] {val}  기준일 {기준일 or '-'}")


def _beep(n=1):
    """새 공시 알림음. 신규 건수만큼(최대 3회) 짧게 삐- 울린다."""
    if not SOUND_ON_NEW:
        return
    try:
        if winsound:
            for _ in range(min(n, 3)):
                winsound.Beep(880, 150)     # 880Hz(A5) 0.15초
                winsound.Beep(1175, 200)    # 1175Hz(D6) 0.2초
                time.sleep(0.05)
        else:
            sys.stdout.write("\a")          # 그 외 OS: 터미널 벨
            sys.stdout.flush()
    except Exception:                        # noqa: BLE001
        pass                                 # 소리 실패해도 수집엔 지장 없음


def _fmt_uptime(delta):
    s = int(delta.total_seconds())
    h, s = divmod(s, 3600)
    m, s = divmod(s, 60)
    return f"{h}시간 {m}분 {s}초"


def print_hourly(reset=True):
    """1시간 상태를 '한 줄'로 컴팩트하게 출력하고 구간을 초기화한다."""
    st = _STATE
    now = dt.datetime.now()
    up = _fmt_uptime(now - st["started_at"]) if st["started_at"] else "-"
    total = st["last_result"]["total"] if st["last_result"] else "?"
    rows = st["hour_rows"]
    if rows:
        names = ", ".join(f"{r[1]}({r[2] or '-'})" for r in rows[:4])
        more = " …" if len(rows) > 4 else ""
        body = f"지난1h 신규 {len(rows)} [{names}{more}]"
    else:
        body = "지난1h 신규 없음 ✔"
    print(f"[{now.strftime('%m-%d %H:%M')}] ⏱ {body} · 세션 {st['session_new']} · "
          f"DB {total} · 가동 {up}")
    if reset:
        st["hour_start"] = now
        st["hour_rows"] = []


# %% ────────────────────────────────────────────────────────────────────────
#    메인 루프
# ────────────────────────────────────────────────────────────────────────────
def _handle_sigint(signum, frame):
    global _STOP
    _STOP = True
    print(f"\n[{_ts()}] 종료 신호 수신 — 현재 주기 마무리 후 정지합니다…")


def watch():
    signal.signal(signal.SIGINT, _handle_sigint)
    _STATE["started_at"] = dt.datetime.now()
    _STATE["hour_start"] = _STATE["started_at"]
    print(f"[{_ts()}] 배당공시 워처 시작 "
          f"(장중 {ACTIVE_INTERVAL}s / 장외 {IDLE_INTERVAL}s, DB={ds.DB_PATH})")
    print("            Ctrl+C 로 종료\n")

    # ── 기동 시 연결 점검(첫 폴링) — DB·DART 각각 확인, 안 되면 안 된다고 프린트 ──
    db_ok, db_msg, dart_ok, dart_msg = ds.check_connections()
    print(f"[{_ts()}] 연결점검 DB   : {'OK  ' if db_ok else '실패'}  {db_msg}")
    print(f"[{_ts()}] 연결점검 DART : {'OK  ' if dart_ok else '실패'}  {dart_msg}")
    if not db_ok:
        print("            ! DB 연결 안 됨 — MySQL 서버가 떠 있는지 확인하세요(start_mysql.bat).")
    if not dart_ok:
        print("            ! DART 연결 안 됨 — 네트워크/프록시 상태를 확인하세요.")

    # ── 처음에 CSV 기준으로 DB 재구성 (CSV = 영속 원본, DB는 그로부터 복원) ──
    if db_ok:
        try:
            n = ds.reconstruct_from_csv()
            if n >= 0:
                print(f"[{_ts()}] CSV 기준 DB 재구성 완료 — {n}건 (dividend_export.csv → {ds.DB_PATH})")
            else:
                print(f"[{_ts()}] CSV 없음/비어있음 — DB 재구성 생략(기존 DB 유지)")
        except Exception as e:                       # noqa: BLE001
            print(f"[{_ts()}] ! CSV→DB 재구성 실패 — {e}")

    # ── 손으로 넣은 행(manual) 표시 — 수집 시작점·중복확인·정정반영에서 모두 무시된다 ──
    if db_ok:
        try:
            man = ds.manual_rows()
            print(f"[{_ts()}] 수동 입력(manual) {len(man)}건 — 업데이트에서 무시")
            for a, d, name, code, dps, rec in man:
                print(f"            · {d}  {name}({code or '-'})  주당 {dps or '-'}  "
                      f"기준일 {rec or '-'}  [{a}]")
        except Exception as e:                       # noqa: BLE001
            print(f"[{_ts()}] ! 수동 입력 조회 실패 — {e}")

    if db_ok and dart_ok:
        print(f"[{_ts()}] 연결 정상 — 폴링을 시작합니다.\n")
    else:
        print(f"[{_ts()}] 연결 문제 있음 — 그래도 폴링은 시작하며 매 주기 재시도합니다.\n")

    while not _STOP:
        _STATE["cycles"] += 1
        cycle = _STATE["cycles"]
        active = _is_active()
        cycle_start = _ts()
        try:
            # verbose=False 로 조용히 돌리고, 새 것만 요약 출력
            result = ds.update(market=MARKET, verbose=False)
            _STATE["last_result"] = result
            new = result["new"]
            head = (f"[{cycle_start}] #{cycle:<4} "
                    f"{result['from']}~{result['to']}  "
                    f"확인 {result['checked']} / 신규 {new} / 총 {result['total']}")
            if new > 0:
                print(head + "   ★ 신규 공시")
                rows = _rows_since(cycle_start)
                _print_new(rows)
                _beep(new)
                _STATE["hour_rows"].extend(rows)     # 1시간 요약용 누적
                _STATE["session_new"] += new
                _STATE["last_new_at"] = cycle_start
                if rows:
                    첫 = rows[0]
                    _STATE["last_new_desc"] = f"{첫[1]}({첫[2] or '-'}) 기준일 {첫[6] or '-'}"
            else:
                # 변화 없을 땐 한 줄로 조용히(하트비트)
                print(head)

            # 신규가 있거나 DB·CSV 행수가 어긋나면, CSV를 DB 기준으로 다시 만든다.
            # (크롤은 DB 최신날짜만 가볍게 하고, CSV는 DB에서 재생성해 뒤 초과분은 잘라내고
            #  누락분은 채운다 = '가장 적은 쪽/최신 기준'으로 맞춤. 광범위 재크롤 안 함)
            if EXPORT_ON_NEW and (new > 0 or _csv_mismatch()):
                try:
                    ds.export_csv()
                    if new == 0:
                        print("    ↻ DB·CSV 불일치 → CSV를 DB 기준으로 재생성(뒤 초과분 잘림)")
                except PermissionError:
                    print("    ! CSV가 열려 있어 갱신 실패 — 파일 닫으면 다음 주기에 반영")
        except Exception as e:                      # noqa: BLE001
            print(f"[{_ts()}] #{cycle} 오류(무시하고 계속): {e}")

        # 다음 주기까지 대기 — Ctrl+C 반응 위해 1초씩 쪼개서 잔다
        wait = ACTIVE_INTERVAL if active else IDLE_INTERVAL
        _STATE["next_check_at"] = dt.datetime.now() + dt.timedelta(seconds=wait)

        # 1시간마다 한 줄 상태 프린트(신규 있으면 종목 나열, 없으면 '없음')
        if HOURLY_SUMMARY and _STATE["hour_start"]:
            if (dt.datetime.now() - _STATE["hour_start"]).total_seconds() >= HOURLY_SECONDS:
                print_hourly()

        for _ in range(wait):
            if _STOP:
                break
            time.sleep(1)

    print_hourly(reset=False)
    print(f"[{_ts()}] 워처 정지됨.")


if __name__ == "__main__":
    watch()
    sys.stdout.flush()
