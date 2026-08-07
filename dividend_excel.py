# -*- coding: utf-8 -*-
"""
dividend_excel.py — 배당 정보를 Excel 시트(Dividend_Auto)에 자동 기록.

serve.py 가 리더(reader_ssf/reader_sso)처럼 스레드로 띄운다.
MySQL market_making.dividend 를 읽어 모니터링 워크북에 아래 5열을 쓴다.

    종목코드 | 종목명 | 배당기준일 | 배당락일 | 배당부최종매매일 | 배당금

  · 시트 'Dividend_Auto' 가 없으면 **새로 만든다**.
  · 결제 T+2 기준 — 배당락일 = 기준일 1영업일 전(이 날 사면 못 받음),
    배당부최종매매일 = 기준일 2영업일 전(이 날까지 사야 받음).
    주말은 자동 제외, 공휴일은 HOLIDAYS 변수로 반영한다.
  · 대상: MM 의무대상·ARB 차익거래 종목 중 **배당락일이 올해**인 건(THIS_YEAR_ONLY).
    ALL_STOCKS=True 면 전 종목, THIS_YEAR_ONLY=False 면 연도 무관.
  · 같은 종목이 여러 번 공시되면 **배당기준일이 가장 최근인 1건**만 남긴다.

**배당 업데이트 모드** — 기본 OFF. serve.py 콘솔에서 'v' 로 켜고 끈다(모니터 't' 와 동일).
켜면 즉시 1회 기록 후 WRITE_INTERVAL_SEC(5분)마다 갱신.
Excel 이 안 떠 있거나 워크북이 닫혀 있으면 조용히 건너뛰고 다음 주기에 재시도한다.
외부 통신이 없어 **폐쇄망에서도 그대로 동작**한다(로컬 MySQL + Excel COM 만 사용).
"""

import os
import time
import threading
import datetime as dt

import pythoncom          # 스레드에서 Excel COM 을 쓰려면 CoInitialize 필요
import pywintypes         # com_error

import logger
from common import EXCEL_LOCK   # reader_ssf/sso 읽기와 이 쓰기를 직렬화

# Excel 이 바쁠 때 돌려주는 HRESULT — reader_ssf.py 와 동일하게 취급한다.
_COM_BUSY     = {-2147418111, -2147417846}   # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER
BUSY_RETRIES  = 5        # 거부당하면 최대 5회 재시도
BUSY_WAIT_SEC = 1.0      # 재시도 간격(초)

_last_rows = None        # 직전에 기록한 내용 — 같으면 Excel 을 건드리지 않는다

log = logger.get_logger(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

SHEET_NAME        = "Dividend_Auto"     # 없으면 생성
WRITE_INTERVAL_SEC = 300                # 기록 주기(초) = 5분
ALL_STOCKS        = False               # True 면 MM/ARB 필터 없이 전 종목
THIS_YEAR_ONLY    = True                # True 면 **배당락일이 올해**인 건만 기록
START_ENABLED     = False               # 기동 시 OFF — 콘솔에서 'v' 로 켠다(모니터 't' 와 동일 방식)
HEADERS           = ["종목코드", "종목명", "배당기준일", "배당락일", "배당부최종매매일", "배당금"]

# ── 증시 휴장일 (수기 관리) ──────────────────────────────────────────────────
#  배당락일 = 배당기준일 직전 '영업일'. **주말은 코드가 자동 제외**하지만
#  공휴일·임시휴장일은 여기 적어야 반영된다. 새해가 되면 아래에 그 해 휴장일을 추가할 것.
#    · 연말 폐장일(보통 12/31)은 꼭 넣기 — 12월 결산 배당기준일 계산이 어긋난다.
#    · 출처: 한국거래소 휴장일 안내 (open.krx.co.kr → 시장운영 > 휴장일)
#    · 여기를 고치면 **서버 재시작** 후 반영된다.
HOLIDAYS = [
    # ── 2025 ──
    "2025-01-01",   # 신정
    "2025-01-28",   # 설 연휴
    "2025-01-29",   # 설날
    "2025-01-30",   # 설 연휴
    "2025-03-03",   # 삼일절 대체
    "2025-05-01",   # 근로자의날
    "2025-05-05",   # 어린이날·부처님오신날
    "2025-05-06",   # 대체공휴일
    "2025-06-03",   # 대통령선거
    "2025-06-06",   # 현충일
    "2025-08-15",   # 광복절
    "2025-10-03",   # 개천절
    "2025-10-06",   # 추석 연휴
    "2025-10-07",   # 추석
    "2025-10-08",   # 추석 연휴
    "2025-10-09",   # 한글날
    "2025-12-25",   # 성탄절
    "2025-12-31",   # 연말 폐장
    # ── 2026 ──
    "2026-01-01",   # 신정
    "2026-02-16",   # 설 연휴
    "2026-02-17",   # 설날
    "2026-02-18",   # 설 연휴
    "2026-03-02",   # 삼일절 대체
    "2026-05-01",   # 근로자의날
    "2026-05-05",   # 어린이날
    "2026-05-25",   # 부처님오신날
    "2026-06-03",   # 지방선거
    "2026-06-08",   # 현충일 대체
    "2026-08-17",   # 광복절 대체
    "2026-09-24",   # 추석 연휴
    "2026-09-25",   # 추석
    "2026-09-26",   # 추석 연휴
    "2026-10-05",   # 개천절 대체
    "2026-10-09",   # 한글날
    "2026-12-25",   # 성탄절
    "2026-12-31",   # 연말 폐장
    # ── 2027 (확정되면 추가) ──
]

DB_HOST, DB_PORT = "127.0.0.1", 3306
DB_USER, DB_PASSWORD, DB_NAME = "root", "", "market_making"


_HOL_DAYS = None      # load_holidays() 캐시


def _parse_days(items, where):
    """['YYYY-MM-DD', ...] → {date}. 형식이 틀린 항목은 경고 후 무시."""
    out = set()
    for x in items:
        s = str(x).split("#", 1)[0].strip()
        if not s:
            continue
        try:
            out.add(dt.date.fromisoformat(s))
        except ValueError:
            log.warning(f"DIV-XL: {where} 날짜 형식 오류 무시 — {s!r}")
    return out


def load_holidays():
    """휴장일 집합(HOLIDAYS 변수). 최초 1회 파싱 후 캐시."""
    global _HOL_DAYS
    if _HOL_DAYS is None:
        _HOL_DAYS = frozenset(_parse_days(HOLIDAYS, "HOLIDAYS"))
        log.info(f"DIV-XL: 휴장일 {len(_HOL_DAYS)}일 로드")
    return _HOL_DAYS


def _prev_bday(d, holidays):
    """d 직전 영업일(주말·휴장일 제외)."""
    d -= dt.timedelta(days=1)
    while d.weekday() >= 5 or d in holidays:     # 5=토, 6=일
        d -= dt.timedelta(days=1)
    return d


_warned_years = set()


def _check_year_covered(year, holidays):
    """그 해 휴장일이 등록돼 있는지 확인. 없으면 **한 번만** 경고.
    (등록 안 된 해는 공휴일을 평일로 보아 배당락일이 조용히 틀리게 나온다)"""
    if year in _warned_years:
        return
    if not any(h.year == year for h in holidays):
        _warned_years.add(year)
        log.warning(f"DIV-XL: {year}년 휴장일이 등록되지 않음 — "
                    f"공휴일이 반영되지 않아 배당락일이 틀릴 수 있습니다. "
                    f"dividend_excel.py 의 HOLIDAYS 에 {year}년을 추가하세요.")


# ── 배당락일 / 배당부 최종매매일 ─────────────────────────────────────────────
def dividend_dates(record_date):
    """배당기준일 → (배당락일, 배당부최종매매일). 각각 'YYYY-MM-DD' 또는 ''.

    결제주기 T+2 기준:
      · 배당부최종매매일 = 기준일 **2영업일 전** — 이 날까지 사야 기준일에 결제돼 배당을 받는다.
      · 배당락일        = 기준일 **1영업일 전** — 이 날 사면 결제가 기준일을 넘겨 배당을 못 받는다.
    주말은 물론 HOLIDAYS 에 적은 휴장일도 제외한다."""
    s = str(record_date or "").strip()[:10]
    try:
        d = dt.date.fromisoformat(s)
    except ValueError:
        return "", ""
    hol = load_holidays()
    _check_year_covered(d.year, hol)  # 그 해 휴장일 미등록이면 경고
    ex   = _prev_bday(d, hol)        # D-1 영업일 = 배당락일
    last = _prev_bday(ex, hol)       # D-2 영업일 = 배당부 최종매매일
    return ex.isoformat(), last.isoformat()


def ex_dividend_date(record_date):
    """배당락일만 필요할 때(하위호환)."""
    return dividend_dates(record_date)[0]


# ── 데이터 조회 ──────────────────────────────────────────────────────────────
def fetch_rows():
    """DB에서 (종목코드, 종목명, 배당기준일, 배당락일, 배당금) 목록을 만든다.
    종목별 1건(배당기준일 최신). 배당기준일 없는 건은 제외."""
    import mysql.connector as mysql
    conn = mysql.connect(host=DB_HOST, port=DB_PORT, user=DB_USER,
                         password=DB_PASSWORD, database=DB_NAME, charset="utf8mb4")
    cur = conn.cursor()
    cur.execute("""
        SELECT stock_code, corp_name, record_date, dps_common, category
        FROM dividend
        WHERE record_date IS NOT NULL AND record_date <> ''
          AND stock_code  IS NOT NULL AND stock_code  <> ''
        ORDER BY record_date DESC
    """)
    raw = cur.fetchall()
    cur.close()
    conn.close()

    keep = None
    if not ALL_STOCKS:                    # MM·ARB 대상만
        try:
            import sys
            p = os.path.join(BASE_DIR, "dividend")
            if p not in sys.path:
                sys.path.insert(0, p)
            import mm_obligation_stocks as m
            mm, arb = m.codes_for(dt.date.today().year)
            keep = mm | arb
        except Exception as e:            # noqa: BLE001
            log.warning(f"DIV-XL: 종목목록 로드 실패({e}) — 전 종목 기록")

    rows, seen = [], set()
    for code, name, rdate, dps, cat in raw:
        bare = str(code)[1:] if str(code).startswith("A") else str(code)
        if keep is not None and bare not in keep:
            continue
        if code in seen:                  # 이미 더 최신 기준일로 담음
            continue
        ex, last = dividend_dates(rdate)
        if THIS_YEAR_ONLY and ex[:4] != str(dt.date.today().year):
            continue                      # 배당락일이 올해가 아니면 제외(종목 중복판정도 하지 않음)
        seen.add(code)
        rows.append([code, name, str(rdate)[:10], ex, last, _num(dps)])
    rows.sort(key=lambda r: r[2], reverse=True)     # 배당기준일 최신순
    return rows


def _num(v):
    """'1,000' → 1000.0. 숫자가 아니면 원본 문자열(빈값은 '')."""
    s = str(v or "").strip().replace(",", "")
    if not s:
        return ""
    try:
        return float(s)
    except ValueError:
        return str(v)


# ── Excel 기록 ───────────────────────────────────────────────────────────────
#  주의: COM 컬렉션은 `for x in coll:` 로 돌리면 안 된다.
#        Excel 의 Workbooks/Sheets 는 _NewEnum 을 안 내줘서
#        "This object does not support enumeration" 이 난다.
#        reader_ssf/sso 와 동일하게 Count + Item(i) 인덱스로 순회한다.
def _get_book(xl):
    """모니터링 워크북 반환. 안 열려 있으면 None."""
    from common import BOOK_NAME
    for i in range(1, xl.Workbooks.Count + 1):
        wb = xl.Workbooks.Item(i)
        if wb.Name.lower() == BOOK_NAME.lower():
            return wb
    return None


def _find_sheet(wb):
    """Dividend_Auto 시트 반환. 없으면 None (만들지 않는다)."""
    for i in range(1, wb.Sheets.Count + 1):
        ws = wb.Sheets.Item(i)
        if ws.Name == SHEET_NAME:
            return ws
    return None


def _create_sheet(wb):
    """Dividend_Auto 시트를 맨 뒤에 새로 만든다."""
    ws = wb.Sheets.Add(After=wb.Sheets.Item(wb.Sheets.Count))
    ws.Name = SHEET_NAME
    return ws


def write_once(verbose=False):
    """한 번 기록. (기록행수, 메시지) 반환. Excel/DB 문제면 (-1, 사유).

    사용자가 셀을 편집 중이거나 대화상자를 띄워두면 Excel 이 COM 호출을 거부한다
    (RPC_E_CALL_REJECTED). 그 땐 잠깐 쉬었다 몇 번 다시 시도한다 — reader_ssf 와 같은 방식."""
    for attempt in range(1, BUSY_RETRIES + 1):
        try:
            return _write_once(verbose)
        except pywintypes.com_error as e:
            hr = e.args[0] if e.args else 0
            if hr not in _COM_BUSY:
                return -1, f"Excel 오류 {hr}"
            if attempt < BUSY_RETRIES:
                time.sleep(BUSY_WAIT_SEC)
                continue
            return -1, "Excel 사용중(셀 편집·대화상자) — 다음 주기 재시도"
    return -1, "Excel 사용중"


def _write_once(verbose=False):
    try:
        import win32com.client
        xl = win32com.client.GetActiveObject("Excel.Application")
    except pywintypes.com_error as e:
        hr = e.args[0] if e.args else 0
        if hr in _COM_BUSY:
            raise                          # 바쁜 것뿐 → 바깥에서 재시도
        return -1, "Excel 미실행"
    except Exception as e:                # noqa: BLE001
        # 실제 사유를 남긴다 — 'CoInitialize 안 함' 과 'Excel 안 떠 있음' 은 다른 문제다.
        if "CoInitialize" in str(e):
            return -1, "COM 초기화 안 됨(CoInitialize)"
        return -1, "Excel 미실행"
    wb = _get_book(xl)
    if wb is None:
        return -1, "모니터링 워크북이 열려있지 않음"

    try:
        rows = fetch_rows()
    except Exception as e:                # noqa: BLE001
        return -1, f"DB 조회 실패: {e}"

    # 시트 유무를 **먼저** 본다. 없으면 내용이 같아도 만들어서 한 번은 채워야 한다
    # (사용자가 시트를 지웠거나, 워크북을 새로 연 경우).
    ws = _find_sheet(wb)

    # 시트가 있고 내용도 지난번과 같으면 Excel 을 더 건드리지 않는다.
    #  ↳ reader_ssf/sso 는 0.05초마다 같은 Excel 을 읽는다. 여기서 시트를 다시 쓰면
    #    그동안 그쪽 읽기가 밀리므로, 배당이 실제로 바뀐 날에만 쓰기로 한다.
    global _last_rows
    if ws is not None and rows == _last_rows:
        return len(rows), f"{len(rows)}행 (변경 없음)"

    created = ws is None

    # 여기서부터 실제 쓰기 — reader_ssf/sso 의 읽기와 겹치지 않도록 락을 잡고
    # 한 묶음으로 끝낸다(중간에 읽기가 끼면 절반만 갱신된 시트를 보게 된다).
    with EXCEL_LOCK:
        if created:
            ws = _create_sheet(wb)

        # 기존 내용 지우고 헤더 + 데이터 기록 (A1부터)
        ws.Range(ws.Cells(1, 1), ws.Cells(max(ws.UsedRange.Rows.Count, 1) + 5,
                                          len(HEADERS))).ClearContents()
        ws.Range(ws.Cells(1, 1), ws.Cells(1, len(HEADERS))).Value = [HEADERS]
        if rows:
            ws.Range(ws.Cells(2, 1),
                     ws.Cells(1 + len(rows), len(HEADERS))).Value = rows
        ws.Range(ws.Cells(1, 1), ws.Cells(1, len(HEADERS))).Font.Bold = True

        # 서식 — 날짜(C~E)는 yyyy-mm-dd, 배당금(F)은 천단위 콤마
        if rows:
            last_row = 1 + len(rows)
            ws.Range(ws.Cells(2, 3), ws.Cells(last_row, 5)).NumberFormat = "yyyy-mm-dd"
            ws.Range(ws.Cells(2, 6), ws.Cells(last_row, 6)).NumberFormat = "#,##0"
            ws.Range(ws.Cells(2, 3), ws.Cells(last_row, 6)).HorizontalAlignment = -4152  # 우측정렬
        if created:
            ws.Columns.AutoFit()      # 폭 맞추기는 시트를 만들 때 한 번만(무거운 호출)

    _last_rows = rows
    msg = f"{len(rows)}행 기록" + (" (시트 새로 만듦)" if created else "")
    if verbose:
        log.warning(f"DIV-XL: {msg}")
    return len(rows), msg


# ── 모니터 (serve.py 가 스레드로 실행) ───────────────────────────────────────
class DividendExcelWriter:
    """**배당 업데이트 모드** — 켜져 있는 동안 WRITE_INTERVAL_SEC(5분)마다
    Dividend_Auto 시트를 갱신한다. 콘솔에서 'v' 로 켜고 끈다(모니터 't' 와 같은 방식).
    기본은 OFF — 필요할 때만 켜서 Excel 을 건드리도록."""

    def __init__(self):
        self._running = START_ENABLED
        self._wake    = threading.Event()
        self.last_msg = "-"
        self.last_n   = 0

    def is_running(self):
        return self._running

    def pause(self):
        self._running = False

    def resume(self):
        global _last_rows
        _last_rows = None         # 켤 때는 '변경 없음' 으로 건너뛰지 말고 무조건 1회 기록
        self._running = True
        self._wake.set()          # 대기 중이면 즉시 깨워 바로 1회 기록

    def toggle(self):
        """켜기/끄기 전환 후 현재 상태 반환."""
        if self._running:
            self.pause()
        else:
            self.resume()
        return self._running

    def run(self):
        # 이 스레드에서 Excel COM 을 쓰므로 반드시 먼저 초기화한다.
        # (없으면 GetActiveObject 가 실패해 'Excel 미실행' 으로 잘못 보인다)
        pythoncom.CoInitialize()
        log.warning(f"DIV-XL: 대기 (시트 {SHEET_NAME}, {WRITE_INTERVAL_SEC}초 주기, "
                    f"시작상태 {'ON' if self._running else 'OFF'} — 콘솔 'v' 로 전환)")
        while True:
            if self._running:
                try:
                    n, msg = write_once()
                    self.last_n, self.last_msg = n, msg
                    if n < 0:
                        log.info(f"DIV-XL: 건너뜀 — {msg}")
                    else:
                        log.warning(f"DIV-XL: {msg}")
                except Exception as e:    # noqa: BLE001
                    self.last_msg = str(e)
                    log.error(f"DIV-XL: 오류 — {e}")
            self._wake.wait(timeout=WRITE_INTERVAL_SEC)
            self._wake.clear()


monitor = DividendExcelWriter()


if __name__ == "__main__":               # 단독 실행: 1회 기록
    n, msg = write_once(verbose=True)
    print(f"[dividend_excel] {msg}" if n >= 0 else f"[dividend_excel] 실패: {msg}")
