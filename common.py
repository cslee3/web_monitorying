# -*- coding: utf-8 -*-
"""
common.py — 공유 상수 및 유틸리티
reader_ssf.py / reader_sso.py 등에서 import하여 사용.
"""

import os
import datetime
import threading

try:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
except NameError:
    BASE_DIR = os.getcwd()

BOOK_NAME = "GlobalMM_Realtime_Monitoring_V2.xlsb"

# ══ 엑셀 범위 — 종목이 늘거나 줄어 행이 밀리면 **여기만** 고친다 ═══════════════
#  숫자는 엑셀 화면에 보이는 **행 번호 그대로** 쓴다.
#  고친 뒤 순서: 서버 재시작 → 콘솔 t(모니터 정지) → y(틀 다시 뜨기) → t(재개).
#  종목을 표 중간에 끼워 넣으면 **그 행 아래는 오른쪽 지수 표까지** 같이 밀린다
#  (엑셀 행 삽입이라). 넣은 위치보다 아래에 있는 값만 +1 하면 된다.
#  2026-09-15 원익홀딩스(030530)를 28행에 넣어 28행 아래가 한 줄씩 밀렸다.

# ── DashBoard (SSF MM) ──
SSF_LAST_ROW     = 45        # 읽는 범위·틀의 끝 행 → B2:AM45, 틀 B5:AC45 | AG5:AM45
SSF_MAIN_ROWS    = (5, 37)   # 개별종목 표 (머리행, '합계' 행)
SSF_SUM1_ROWS    = (39, 41)  # SK하이닉스·삼성전자 + 합계
                             #   → 첫 두 행이 대시보드 Basis 칸: AG39/AH39(하이닉스), AG40/AH40(삼성전자)
SSF_SUM2_ROWS    = (43, 45)  # 맨 아래 표 + 합계
                             #   → Spread 칸 AG43/AH43·AG44/AH44, Book Amount AM43, Mkt Amount AM44
SSF_UDLY_ROWS    = (29, 39)  # 오른쪽 Udly 표 (머리행, 합산행) — 사이의 빈 행은 알아서 건너뛴다
SSF_EXPECTED_ROW = 45        # 오른쪽 Expected PnL 행 (AL:AM)

# ── Option_DashBoard (SSO MM) ──
SSO_MASTER_LAST_ROW  = 10    # 마스터 표 끝 행 → 틀 B2:M10
SSO_DETAIL_FIRST_ROW = 12    # 종목 덩어리 시작 행 → 틀 B12:X* (끝 행은 자동)
SSO_LAST_ROW         = 350   # 읽는 범위 끝 행 → B2:X350 (종목 덩어리가 이보다 길어지면 늘릴 것)

# 위 값에서 나오는 것 — 직접 고치지 않는다
SSF_RANGE = f"B2:AM{SSF_LAST_ROW}"
SSO_RANGE = f"B2:X{SSO_LAST_ROW}"


def grid_row(excel_row):
    """엑셀 행 번호 → B2 기준 그리드의 행 오프셋 (2행 = 0)."""
    return excel_row - 2

# ── Excel COM 직렬화 락 ──────────────────────────────────────────────────────
# 같은 워크북을 reader_ssf(0.05초 주기 읽기)·reader_sso(읽기) 두 스레드가 함께 읽는다.
# 각자 COM 호출 묶음 앞뒤로 이 락을 잡아 한 번에 하나씩만 들어가게 한다.
#   · 호출이 뒤섞이면 절반만 갱신된 시트를 읽게 된다.
#   · 나중에 워크북에 **쓰는** 기능을 붙이면 그쪽도 반드시 이 락을 잡을 것.
EXCEL_LOCK = threading.RLock()


# ── Excel 읽기 실패 시 백오프 + 같은 오류 로그 억제 ──────────────────────────
# Excel 이 닫히면 리더가 0.05초마다 실패해 밤새 초당 ~40줄씩 쌓였다
# (2026-10-23·10-29·11-06·11-10 하루 로그 ~200MB). 연속 실패할수록 대기를 늘리고,
# 같은 오류는 REPEAT_SEC 에 한 번만 남긴다. 다시 읽히면 '복구' 한 줄을 남긴다.
class FailBackoff:
    MAX_WAIT   = 5.0     # 연속 실패 시 최대 대기(초)
    REPEAT_SEC = 60.0    # 같은 오류를 다시 남기는 간격(초)

    def __init__(self, log, name):
        self.log, self.name = log, name
        self.n = 0                       # 연속 실패 횟수
        self._last_msg, self._last_ts, self._muted = None, 0.0, 0

    def fail(self, msg):
        """실패 1회 기록 → 다음 시도까지 기다릴 초를 돌려준다."""
        import time
        self.n += 1
        now = time.time()
        if msg != self._last_msg or now - self._last_ts >= self.REPEAT_SEC:
            extra = f" (같은 오류 {self._muted}회 생략)" if self._muted else ""
            self.log.error(f"{msg}{extra}")
            self._last_msg, self._last_ts, self._muted = msg, now, 0
        else:
            self._muted += 1
        # 첫 실패는 바로 재시도(일시적 오류가 대부분), 그다음부터 0.5초씩 늘려 MAX_WAIT 까지
        return 0.05 if self.n <= 1 else min(self.MAX_WAIT, 0.5 * (self.n - 1))

    def ok(self):
        """읽기 성공 — 오래 실패하다 붙었으면 한 줄 남기고 횟수 초기화."""
        if self.n >= 3:
            self.log.warning(f"{self.name}: Excel 읽기 복구 (연속 {self.n}회 실패 후)")
        self.n = 0


# ── 주식 호가 틱 단위 (KRX 기준, STOCK 타입) ──────────────────────────────
# 출처: workspace_ref/XCommon/XLibraries.h getHoga()
# (price_from, price_to, tick) — price_to는 미만(exclusive)
STOCK_TICK_TABLE = [
    (        0,    2_000,    1),
    (    2_000,    5_000,    5),
    (    5_000,   20_000,   10),
    (   20_000,   50_000,   50),
    (   50_000,  200_000,  100),
    (  200_000,  500_000,  500),
    (  500_000, 9_999_999, 1_000),
]

def get_stock_tick(price: float) -> int:
    """주가에 해당하는 호가 틱 단위 반환."""
    for lo, hi, tick in STOCK_TICK_TABLE:
        if lo <= price < hi:
            return tick
    return 1_000


# ── Excel COM 에러값 판별 ──────────────────────────────────────────────────

def _is_xl_error(v):
    """Excel COM 에러코드 여부 (0x800A0xxx 패턴, 약 -2,147,500,000 ~ -2,146,000,000)."""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        iv = int(v)
        return -2_147_500_000 <= iv <= -2_146_000_000
    return False


# ── 값 포매터 ──────────────────────────────────────────────────────────────

def _pct(v):
    """소수 → 퍼센트 문자열. ex) 0.0123 → '1.23%'"""
    if v is None: return ""
    if _is_xl_error(v): return ""
    try: return f"{float(v)*100:.2f}%"
    except: return str(v)


def _num(v, d=0):
    """숫자 → 천단위 콤마 + 소수점 d자리. 0이면 '-'. ex) 1234567.8 → '1,234,568'"""
    if v is None or v == "": return ""
    if _is_xl_error(v): return ""
    if not isinstance(v, (int, float)) or isinstance(v, bool): return str(v)
    if v == 0: return "-"
    return f"{v:,.{d}f}"


def _date(v):
    """datetime → 'YYYY-MM-DD' 문자열."""
    if v is None: return ""
    if isinstance(v, datetime.datetime): return v.strftime("%Y-%m-%d")
    return str(v)


def _rgb(color):
    """xlwings color tuple (r,g,b) → CSS rgb() 문자열."""
    if isinstance(color, tuple) and len(color) == 3:
        return f"rgb({color[0]},{color[1]},{color[2]})"
    return ""


# ── ColorScale 배경색 계산 ─────────────────────────────────────────────────

def _colorscale_rank(vals: list) -> dict:
    """
    값 리스트를 순위 기반 배경색 dict로 변환. {float_val: rgb_str}
    음수: 가장 음수(1위) → 진한 파랑, 덜 음수 → 연한 파랑
    양수: 가장 양수(1위) → 진한 빨강, 덜 양수 → 연한 빨강
    동일 값은 동일 색.
    """
    negs = sorted(set(v for v in vals if v < 0))   # 오름차순: 가장 음수가 index 0
    pos  = sorted(set(v for v in vals if v > 0))   # 오름차순: 가장 양수가 index -1
    result = {}
    n = len(negs)
    for i, v in enumerate(negs):
        t = (n - i) / n   # index 0(최소) → t=1(진), index n-1(최대) → t=1/n(연)
        result[v] = f"rgb({int(255-t*(255-111))},{int(255-t*(255-168))},{int(255-t*(255-220))})"
    n = len(pos)
    for i, v in enumerate(pos):
        t = (i + 1) / n   # index 0(최소) → t=1/n(연), index n-1(최대) → t=1(진)
        result[v] = f"rgb({int(255-t*(255-224))},{int(255-t*(255-102))},{int(255-t*(255-102))})"
    return result


def _colorscale_bg(val, vmin, vmax):
    """
    val의 min/max 대비 상대 위치로 파랑→흰→빨강 배경색 계산.
    음수 구간: blue(#6fa8dc) → white(#ffffff)
    양수 구간: white(#ffffff) → red(#e06666)
    """
    try:
        v = float(val)
    except (TypeError, ValueError):
        return ""

    if v < 0:
        if vmin is None or vmin >= 0:
            return ""
        t = max(0.0, min(1.0, v / vmin))
        r = int(255 - t * (255 - 111))
        g = int(255 - t * (255 - 168))
        b = int(255 - t * (255 - 220))
        return f"rgb({r},{g},{b})"
    elif v > 0:
        if vmax is None or vmax <= 0:
            return ""
        t = max(0.0, min(1.0, v / vmax))
        r = int(255 - t * (255 - 224))
        g = int(255 - t * (255 - 102))
        b = int(255 - t * (255 - 102))
        return f"rgb({r},{g},{b})"
    else:
        return ""
