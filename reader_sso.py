# -*- coding: utf-8 -*-
"""
reader_sso.py — Option_DashBoard 탭 실시간 모니터 (SSO MM)
- SsoMonitor.run() 을 별도 스레드에서 실행
- 1초마다 A3:L235 범위를 bulk read하여 이전 값과 비교
- 변경된 셀만 SSE 클라이언트에 push
- serve.py에서 import하여 사용
"""

import datetime, threading, json, os, webbrowser, time
from queue import Queue
import pythoncom
import win32com.client
import pywintypes

_COM_BUSY = {-2147418111, -2147417846}

from common import BASE_DIR, BOOK_NAME, _num, _colorscale_bg, _is_xl_error
from common import EXCEL_LOCK, FailBackoff
from common import SSO_RANGE
from logger import get_logger
log = get_logger(__name__)

# ── 컬럼 정의 ──────────────────────────────────────────────────────────────
# (Excel 1-based 열 번호, 화면 헤더 텍스트, 값 포매터 함수)
# cidx = row_data 0-based 인덱스 (범위 시작열 기준)
# B3:M9 기준: B=0, C=1, D=2, E=3, F=4, G=5, H=6, I=7, J=8, K=9, L=10, M=11
def _score(v):
    """Opt Score — 숫자면 소수3자리(예: 0.223), Excel 오류(#DIV/0! 등)·빈값은 '-'."""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return "-" if abs(v) >= 2_000_000_000 else _num(v, 3)
    s = str(v).strip() if v is not None else ""
    return s if (s and not s.startswith("#")) else "-"


# 2026-07 Option_DashBoard 레이아웃 변경: J열(cidx8)에 'Opt Score' 신설 → Theo PnL(K/9)·MTM(M/11) 밀림
COLS = [
    (0,  "StockCode",  lambda v: str(v) if v else ""),
    (1,  "StockName",  lambda v: str(v) if v else ""),
    (2,  "Delta",      lambda v: _num(v, 2)),
    (4,  "%Gamma",     lambda v: _num(v, 2)),
    (6,  "Qty",        lambda v: _num(v, 0)),
    (7,  "Volume",     lambda v: _num(v, 0)),
    (8,  "Opt Score",  _score),
    (9,  "Theo PnL",   lambda v: _num(v, 0)),
    (11, "MTM PnL",    lambda v: _num(v, 0)),
]

NUM_CIDX  = {c[0] for c in COLS if c[0] not in (0, 1)}
COLORSCALE_CIDX = {9, 11}  # Theo PnL, MTM PnL

# ── 상세 컬럼 정의 (B11:Q350 기준, cidx = B열 0-based) ──────────────────
# 종목 소계 / 선물 / 옵션 행을 동일 컬럼 구조로 flat하게 처리
ALL_DETAIL_FMTS = {
    0:  lambda v: str(v).strip() if v else "",
    1:  lambda v: str(v).strip() if v else "",
    2:  lambda v: _num(v, 0),
    3:  lambda v: _num(v, 0),
    4:  lambda v: _num(v, 0),
    5:  lambda v: _num(v, 2),
    6:  lambda v: _num(v, 3),
    7:  lambda v: _num(v, 0),
    8:  lambda v: _num(v, 0),
    9:  lambda v: _num(v, 2),
    10: lambda v: str(v) if v else "",
    11: lambda v: str(v) if v else "",
    12: lambda v: _num(v, 0),
    13: lambda v: str(v) if v else "",
    14: lambda v: _num(v, 2),
    15: lambda v: str(v) if v else "",
    16: lambda v: _num(v, 0),
    17: lambda v: _num(v, 0),
    18: lambda v: _num(v, 0),
    19: lambda v: _num(v, 2),
    20: lambda v: _num(v, 3),
    21: lambda v: _num(v, 0),
    22: lambda v: _num(v, 0),
}

# ── 월물별 그릭 (Position 시트 직접 집계) ─────────────────────────────────
#  왜 필요한가
#    상단 도표의 Delta 는 Option_DashBoard!G12 에서 오는데 그 수식이
#      SUMIFS(Position!AB, D=기초자산코드, B=펀드)
#    로 **만기 조건이 없다**. 만기주에 헷지 선물이 옛 월물에 남아 있으면
#    그 값이 근월물 옵션과 한 칸에 더해진다.
#      예) KT&G  8월물 선물 +84.00 + 9월물 순델타 12.62 = 96.62 로 표시
#    %Gamma 는 반대로 옵션체인(계약코드 매칭)에서 와서 한 월물만 잡힌다 —
#    즉 Delta 와 Gamma 가 서로 다른 대상을 재고 있었다.
#
#  여기서는 **엑셀을 건드리지 않고** Position 을 직접 읽어 만기(N열)로 갈라
#  월물별 Delta·Gamma·Theo PnL 을 낸다. 선물과 옵션을 함께 더하므로
#  그 월물의 순포지션(옵션 + 헷지)이 보인다.
POS_SHEET  = "Position"
DASH_SHEET = "DashBoard"
POS_FIRST_ROW  = 3
POS_LAST_ROW   = 3000          # 행 위치를 찾을 때 훑는 끝 행

#  월물 표는 Position 을 **통째로(B3:AC3000, 84,000칸) 읽지 않는다.**
#  집계에 쓰이는 행은 해당 펀드·근월/차월 만기·마스터 종목뿐이라
#  (09-04 기준 779행 중 249행, 연속 구간 3개 → 틈을 묶어 COM 2번) 처음에 그 행
#  위치를 찾아 두고 그 구간만 읽는다. 행 위치는 PosCnt(행 수)·만기·마스터 종목이 바뀌면 다시 찾고,
#  행 수는 같은데 순서만 바뀌는 경우를 대비해 POS_RESCAN_SEC 마다 한 번 더 찾는다.
POS_CNT_NAME   = "PosCnt"      # 이름정의 → Position!$AI$1 (copy_position 과 같은 기준)
POS_BLOCK_GAP  = 30            # 구간 사이 빈 행이 이 이하면 한 번에 읽는다(COM 왕복 감소)
POS_RESCAN_SEC = 300
MONTH_READ_SEC = 3.0           # 화면 폴링(sso_mm.html MONTH_MS)과 같게

# ── 틀 기반 화면(SSO MM NEW)용 원본 그리드 ─────────────────────────────
#  가공하지 않은 값을 통째로 한 번 읽어 둔다. 화면은 틀(layout_sso.json)의
#  구역별 (row_off, col_off) 로 여기서 잘라 쓰므로 구역이 늘어도 COM 읽기는
#  그대로 1회다. 좌상단은 build_layout PRESETS['sso']['origin'] 과 같아야 한다.
RAW_RANGE  = SSO_RANGE      # B2:X{SSO_LAST_ROW} — 끝 행은 common.py 에서 고친다

# Position 열 오프셋 (B=0 기준)
P_FUND, P_CODE, P_UNDER = 0, 1, 2
P_EXP                   = 12     # N 만기
P_MULT                  = 14     # P 승수
P_THEO_EV, P_THEO_TR    = 23, 24 # Y,Z 이론 평가/매매손익
P_DELTA, P_GAMMA        = 26, 27 # AB,AC

# 어느 계정을 그 종목의 시장조성 포지션으로 볼지.
# Option_DashBoard 의 G12/G132/G155 수식이 종목마다 다른 계정을 써서 그대로 옮겼다.
FUNDS_DEFAULT = ("51002", "51201")            # 주식옵션 5종목: 옵션 + 헷지선물
FUNDS_BY_CODE = {
    "Q5G01P": ("51004", "51202"),             # KSQ150
    "K2G01P": ("51005", "51202", "51203"),    # KP200
}

# 새 표의 열 (요약표와 별개 — Delta·Gamma·Theo PnL 만)
MONTH_COLS = [("name", "종목"), ("delta", "Delta"),
              ("gamma", "Gamma"), ("theo", "Theo PnL")]


def _f(v):
    """숫자만 통과. Excel 오류값(CVErr)은 0.
    ⚠ '절대값 20억 이상'으로 오류를 판정하면 안 된다 — Position 의 평가금액·
       거래대금은 조 단위까지 정상적으로 나온다(실측 최대 -6,215억)."""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return 0.0 if _is_xl_error(v) else float(v)
    return 0.0


def _as_date(v):
    """셀 값 → date 또는 None."""
    if hasattr(v, "year"):
        try:
            return datetime.date(v.year, v.month, v.day)
        except Exception:                      # noqa: BLE001
            return None
    return None


def _pos_used(r, expiries, codes):
    """이 Position 행이 월물 표 집계에 들어가는가 — _agg_by_expiry 와 같은 조건.
    r 은 B열부터의 행 값(B:P 이상이면 된다)."""
    if not r[P_CODE] or _as_date(r[P_EXP]) not in expiries:
        return False
    code = str(r[P_UNDER] or "").strip()
    return (code in codes
            and str(r[P_FUND] or "").strip() in FUNDS_BY_CODE.get(code, FUNDS_DEFAULT))


def _to_blocks(rows, gap=POS_BLOCK_GAP):
    """행 번호 목록 → 연속 구간 [(시작, 끝)]. 사이가 gap 행 이하로 비면 한 구간으로 묶는다."""
    blocks = []
    for r in rows:
        if blocks and r - blocks[-1][1] - 1 <= gap:
            blocks[-1][1] = r
        else:
            blocks.append([r, r])
    return [tuple(b) for b in blocks]


def _agg_by_expiry(pos_vals, expiry):
    """만기가 expiry 인 행만 기초자산코드별로 집계. {코드: {delta, gamma, theo}}

    Delta 는 금액 기준이라 **승수(P열)로 나눠** 계약 환산한다. 엑셀은 승수를
    /10·/10000·/50000·/250000 으로 하드코딩했는데, Position 에 계약별 승수가
    있어 그걸 쓰면 월물이 굴러가도 안 깨진다(세 종목 모두 엑셀과 소수 2자리 일치)."""
    out = {}
    if expiry is None:
        return out
    for r in pos_vals:
        if not r[P_CODE] or _as_date(r[P_EXP]) != expiry:
            continue
        code = str(r[P_UNDER] or "").strip()
        if not code:
            continue
        if str(r[P_FUND] or "").strip() not in FUNDS_BY_CODE.get(code, FUNDS_DEFAULT):
            continue
        a = out.setdefault(code, {"delta": 0.0, "gamma": 0.0, "theo": 0.0})
        a["delta"] += _f(r[P_DELTA]) / (_f(r[P_MULT]) or 1.0)
        a["gamma"] += _f(r[P_GAMMA])                 # 선물은 감마 0이라 실질 옵션만
        a["theo"]  += _f(r[P_THEO_EV]) + _f(r[P_THEO_TR])
    return out


def _split_grid(grid):
    """원본 그리드를 (마스터 본문, 종목 덩어리 시작 인덱스) 로 가른다.

    행 번호를 박아두면 종목이 하나 늘 때마다 화면이 통째로 밀린다
    (2026-09-01 효성중공업 추가로 실제로 그랬다). 그래서 값을 보고 찾는다.
      · 마스터 본문 = B3 부터 **처음 만나는 빈 행 앞**까지
      · 종목 덩어리 = 그 아래에서 B열이 다시 'StockCode' 인 행부터
    """
    body = []
    i = 1                                     # grid[0] = 2행(마스터 헤더)
    while i < len(grid):
        code = str(grid[i][0] or "").strip()
        if not code:
            break
        body.append(grid[i][:12])
        i += 1

    det = i
    while det < len(grid):
        if str(grid[det][0] or "").strip() == "StockCode":
            break
        det += 1
    else:
        det = i + 1                           # 못 찾으면 빈 행 하나 건너뛴 자리
    return body, det


class SsoMonitor:
    """
    Option_DashBoard 탭을 주기적으로 읽어 변경분을 SSE 클라이언트에 push.
    - _full_data  : 최신 전체 테이블 데이터 (신규 브라우저 접속 시 제공)
    - _clients    : 연결된 SSE 클라이언트 큐 목록
    """

    def __init__(self):
        self._clients_lock  = threading.Lock()
        self._clients       = []
        self._full_lock     = threading.Lock()
        self._full_data     = None
        self._raw_lock      = threading.Lock()
        self._raw_grid      = None   # B2:X350 원본 값 (틀 기반 화면용)
        self._pos_map       = None   # 월물 표에 쓰이는 Position 행 구간 (_read_used_positions)
        self._running        = False  # 기본값: 중지 (터미널에서 r 입력으로 시작)
        self._read_ok        = False  # 마지막 Excel 읽기 성공 여부
        self._last_status_ts = 0
        self._changes_since  = 0
        self._wake           = threading.Event()

    # ── 모니터 시작/중지 ──────────────────────────────────────────────────

    def pause(self):
        self._running = False
        self._push(json.dumps({"type": "monitor_paused", "mon": "sso"}))

    def resume(self):
        self._running = True
        self._wake.set()
        self._push(json.dumps({"type": "monitor_resumed", "mon": "sso"}))

    def is_running(self):
        return self._running

    def _print_status(self):
        now_str  = datetime.datetime.now().strftime("%H:%M:%S")
        run_str  = "SSO:실행중" if self._running else "SSO:중지"
        xl_str   = "Excel:OK" if self._read_ok else "Excel:대기"
        with self._clients_lock:
            n_clients = len(self._clients)
        changes = self._changes_since
        self._changes_since = 0
        log.info(f"{run_str} | {xl_str} | 클라이언트:{n_clients} | 변경:{changes}건/30s")

    # ── 클라이언트 큐 관리 ────────────────────────────────────────────────

    def add_client(self):
        q = Queue(maxsize=200)
        with self._clients_lock:
            self._clients.append(q)
        return q

    def remove_client(self, q):
        with self._clients_lock:
            try: self._clients.remove(q)
            except ValueError: pass

    def get_raw_grid(self):
        """가공 전 B2:X350 원본 그리드. 틀(layout_sso.json)과 인덱스가 1:1 대응."""
        with self._raw_lock:
            return self._raw_grid

    def get_full(self):
        with self._full_lock:
            return self._full_data

    def _push(self, payload_str):
        with self._clients_lock:
            dead = []
            for q in self._clients:
                try: q.put_nowait(payload_str)
                except: dead.append(q)
            for q in dead:
                self._clients.remove(q)

    # ── Excel 워크시트 참조 획득 ──────────────────────────────────────────

    def _get_ws(self):
        """실행 중인 Excel에서 BOOK_NAME 워크북을 이름으로 찾아 Option_DashBoard 시트 반환.
        GetObject(path) 대신 GetActiveObject 사용 — OneDrive 경로 불일치 문제 회피.
        """
        xl = win32com.client.GetActiveObject("Excel.Application")
        for i in range(1, xl.Workbooks.Count + 1):
            wb = xl.Workbooks.Item(i)
            if wb.Name == BOOK_NAME:
                return wb.Sheets("Option_DashBoard")
        raise RuntimeError(f"'{BOOK_NAME}' 파일이 Excel에서 열려있지 않음")

    # ── 상세 데이터 파싱 (3초 캐시) ──────────────────────────────────────

    def _parse_detail(self, raw):
        """종목 덩어리(B11:X350) 를 종목별 flat rows 로. 값은 이미 읽힌 것을 받는다
        — 원본 그리드를 한 번만 읽고 잘라 쓰기 위해서다.
        각 row: {"type": "summary"|"futures"|"option", "cells": {cidx: {v, color}}}
        """
        if not raw:
            return {}

        detail = {}
        current_stock = None

        for row_data in raw:
            b = row_data[0]
            c = row_data[1]
            b_str = str(b).strip() if b is not None else ""
            c_str = str(c).strip() if c is not None else ""

            if not b_str and not c_str:
                continue

            # 행 타입 판별
            if b_str and c_str:
                row_type = "summary"
                current_stock = b_str
                detail[current_stock] = {"name": c_str, "rows": []}
            elif not b_str and c_str.startswith("A"):
                row_type = "futures"
                if not current_stock or current_stock not in detail:
                    continue
            elif b_str and not c_str:
                row_type = "option"
                # Strike 없으면 filler 행
                if not current_stock or current_stock not in detail:
                    continue
                if row_data[12] is None:
                    continue
            else:
                continue

            cells = {}
            for cidx, fmt in ALL_DETAIL_FMTS.items():
                raw_v = row_data[cidx] if cidx < len(row_data) else None
                fval  = fmt(raw_v) if (raw_v is not None and raw_v != "") else ""
                cells[str(cidx)] = {"v": fval}

            detail[current_stock]["rows"].append({"type": row_type, "cells": cells})

        if not detail:
            log.warning("_parse_detail: no rows parsed (check B11:Q350 range)")
        return detail

    # ── 전체 데이터 읽기 ──────────────────────────────────────────────────

    def _read_month_tables(self, ws, all_vals):
        """근월물/차월물 표 2벌. 엑셀 수식은 건드리지 않고 Position 을 직접 집계한다.
        all_vals = B3:M9 (종목코드·종목명 순서를 요약표와 맞추기 위해 사용).
        Position 은 쓰이는 행 구간만 읽는다(POS_FIRST_ROW 주석 참고)."""
        wb = ws.Parent

        # 주식과 지수는 만기 체계가 다르다 (I2/I3 = 주식, AH2/AH3 = 지수)
        # ⚠ AG2/AG3 는 'Expiry1'/'Expiry2' 라벨이고 날짜는 오른쪽 AH 에 있다.
        #   예전엔 AG 를 읽어 지수 월물(KSQ150·KP200)이 늘 '-' 로 나왔다.
        # 네 칸을 호출 1번으로 읽는다 — I 에서 AH 는 +25 열.
        e   = wb.Sheets(DASH_SHEET).Range("I2:AH3").Value
        exp = {"near": (_as_date(e[0][0]), _as_date(e[0][25])),
               "far":  (_as_date(e[1][0]), _as_date(e[1][25]))}

        pos = self._read_used_positions(wb.Sheets(POS_SHEET), exp, all_vals)

        out = {}
        for key in ("near", "far"):
            e_stock, e_index = exp[key]
            agg_s = _agg_by_expiry(pos, e_stock)
            agg_i = agg_s if e_index == e_stock else _agg_by_expiry(pos, e_index)
            rows = []
            for row_data in all_vals:
                code = str(row_data[0] or "").strip()
                if not code:
                    continue
                is_idx = not code.isdigit()          # Q5G01P·K2G01P = 지수옵션
                a = (agg_i if is_idx else agg_s).get(code)
                rows.append({
                    "name":  str(row_data[1] or code),
                    "delta": _num(a["delta"], 2) if a else "-",
                    "gamma": _num(a["gamma"], 2) if a else "-",
                    "theo":  _num(a["theo"],  0) if a else "-",
                })
            out[key] = {
                "label": (e_stock.strftime("%m/%d") if e_stock else "-"),
                "label_index": (e_index.strftime("%m/%d") if e_index else "-"),
                "rows": rows,
            }
        return out

    def _read_used_positions(self, pos_ws, exp, all_vals):
        """월물 표에 쓰이는 Position 행만 읽어 돌려준다.

        행 위치는 가끔만 찾는다(_pos_map). 찾아 둔 구간을 읽을 때는 B:AC 를
        가져와 **매번 같은 조건으로 다시 거른다** — 그 자리에 다른 행이 들어와
        있어도 잘못 더하지 않는다. 구간 밖에 새로 생긴 행은 PosCnt 가 바뀌면서
        다시 찾게 되고, 그래도 놓치면 POS_RESCAN_SEC 안에 잡힌다."""
        try:
            cnt = int(pos_ws.Range(POS_CNT_NAME).Value)
        except pywintypes.com_error as e:
            if e.args and e.args[0] in _COM_BUSY:
                raise                           # 바쁨은 루프가 쉬었다 재시도한다
            cnt = None                          # 이름정의가 없어도 표는 계속 돈다(주기 재확인만)
        except (TypeError, ValueError):
            cnt = None
        exps  = frozenset(d for pair in exp.values() for d in pair if d)
        codes = frozenset(str(r[0] or "").strip() for r in all_vals if r[0])
        key   = (cnt, exps, codes)

        m = self._pos_map
        if m is None or m["key"] != key or time.time() - m["ts"] >= POS_RESCAN_SEC:
            vals = pos_ws.Range(f"B{POS_FIRST_ROW}:P{POS_LAST_ROW}").Value
            used = [POS_FIRST_ROW + i for i, r in enumerate(vals) if _pos_used(r, exps, codes)]
            m = self._pos_map = {"key": key, "ts": time.time(), "blocks": _to_blocks(used)}
            log.info(f"월물 표 행 위치 {len(used)}행 · 구간 {m['blocks']} (PosCnt={cnt})")

        pos = []
        for r0, r1 in m["blocks"]:
            pos.extend(r for r in pos_ws.Range(f"B{r0}:AC{r1}").Value
                       if _pos_used(r, exps, codes))
        return pos

    def _read_full(self, ws, with_detail=True, with_months=True):
        # 원본 그리드를 한 번 읽어 두고 마스터 표는 여기서 잘라 쓴다.
        # (B3:M9 를 따로 읽던 것을 합쳤다 — COM 왕복이 하나 준다)
        #  ※ 이름을 raw 로 두면 아래 셀 루프의 raw 에 덮여 사라진다. grid 로 쓴다.
        grid = ws.Range(RAW_RANGE).Value
        with self._raw_lock:
            self._raw_grid = grid
        all_vals, det_start = _split_grid(grid)

        # ColorScale 컬럼별 min/max 사전 계산
        cs_vals = {cidx: [] for cidx in COLORSCALE_CIDX}
        for row_data in all_vals:
            for cidx in COLORSCALE_CIDX:
                v = row_data[cidx] if cidx < len(row_data) else None
                try: cs_vals[cidx].append(float(v))
                except (TypeError, ValueError): pass

        cs_min, cs_max = {}, {}
        for cidx, vals in cs_vals.items():
            neg = [v for v in vals if v < 0]
            pos = [v for v in vals if v > 0]
            cs_min[cidx] = min(neg) if neg else None
            cs_max[cidx] = max(pos) if pos else None

        rows = []
        for row_data in all_vals:
            cells = {}
            for cidx, _, fmt in COLS:
                raw  = row_data[cidx]
                fval = fmt(raw) if (raw is not None and raw != "") else ""
                bg   = _colorscale_bg(raw, cs_min.get(cidx), cs_max.get(cidx)) if cidx in COLORSCALE_CIDX else ""
                cells[str(cidx)] = {"v": fval, "bg": bg}
            rows.append(cells)

        result = {
            "cols":     [(c[0], c[1]) for c in COLS],
            "num_cidx": list(NUM_CIDX),
            "rows":     rows,
            "updated":  datetime.datetime.now().strftime("%H:%M:%S"),
            "detail":   self._parse_detail(grid[det_start:]) if with_detail else None,
            "months":   self._read_month_tables(ws, all_vals) if with_months else None,
        }
        return result

    # ── 메인 모니터 루프 ──────────────────────────────────────────────────

    def run(self):
        pythoncom.CoInitialize()
        prev_data = None
        ws        = None
        _last_detail_ts = 0.0   # 상세범위(무거움)는 ~1초마다만 읽음
        _last_month_ts  = 0.0   # 월물 표는 MONTH_READ_SEC 마다만
        _cached_detail  = {}
        _fb   = FailBackoff(log, "SSO")     # Excel 실패 시 대기 늘림 + 같은 오류 로그 억제
        _wait = 0.05

        while True:
            if not self._running:
                if ws is not None:
                    ws        = None   # COM 참조 해제
                    prev_data = None
                    self._read_ok = False
                self._wake.wait(timeout=0.5)
                self._wake.clear()
                continue

            try:
                _now = time.time()
                _read_detail = (_now - _last_detail_ts) >= 1.0
                _read_month  = prev_data is None or (_now - _last_month_ts) >= MONTH_READ_SEC
                with EXCEL_LOCK:            # 다른 리더의 COM 호출과 겹치지 않게
                    if ws is None:
                        ws = self._get_ws()
                        self._pos_map = None    # 다시 붙으면 행 위치도 다시 찾는다
                    data = self._read_full(ws, with_detail=_read_detail,
                                           with_months=_read_month)
                if _read_month:
                    _last_month_ts = _now
                if _read_detail:
                    _last_detail_ts = _now
                    _cached_detail  = data["detail"]
                else:
                    data["detail"] = _cached_detail
                self._read_ok = True
                _fb.ok()
                now_str = datetime.datetime.now().strftime("%H:%M:%S")

                if prev_data is None:
                    with self._full_lock:
                        self._full_data = data
                    prev_data = data
                    log.warning("initial load done")
                    self._wake.wait(timeout=1.0)
                    self._wake.clear()
                    continue

                changes = []
                for ri, (new_row, old_row) in enumerate(zip(data["rows"], prev_data["rows"])):
                    for cidx, _ in data["cols"]:
                        new_cell = new_row.get(str(cidx), {})
                        old_cell = old_row.get(str(cidx), {})
                        new_v = new_cell.get("v", "")
                        old_v = old_cell.get("v", "")
                        new_bg = new_cell.get("bg", "")
                        old_bg = old_cell.get("bg", "")
                        if new_v == old_v and new_bg == old_bg:
                            continue
                        changes.append({
                            "key": f"{ri}_{cidx}",
                            "v":   new_v,
                            "bg":  new_bg,
                        })

                # 월물 표는 작아서(7행×3열×2) 바뀔 때만 통째로 보낸다
                months = data.get("months")
                if months is None:
                    data["months"] = months = prev_data.get("months")
                payload = {"cells": changes, "updated": now_str}
                if months and months != prev_data.get("months"):
                    payload["months"] = months

                # _full_data는 detail을 포함하므로 항상 갱신
                data["updated"] = now_str
                with self._full_lock:
                    self._full_data = data
                self._push(json.dumps(payload))
                self._changes_since += len(changes)
                if changes:
                    log.info(f"{now_str} — pushed {len(changes)} changes")

                if time.time() - self._last_status_ts >= 30:
                    self._print_status()
                    self._last_status_ts = time.time()

                prev_data = data

            except pywintypes.com_error as e:
                hresult = e.args[0] if e.args else 0
                if hresult in _COM_BUSY:
                    self._wake.wait(timeout=0.5)
                    self._wake.clear()
                    continue
                _wait = _fb.fail(f"com_error: {e}")
                self._read_ok = False
                prev_data = None
                ws        = None
            except Exception as e:
                _wait = _fb.fail(f"error: {e}")
                self._read_ok = False
                prev_data = None
                ws        = None

            self._wake.wait(timeout=_wait)
            self._wake.clear()
            _wait = 0.05


monitor = SsoMonitor()
'''
self = monitor
'''


# ── 단독 실행: 스냅샷 HTML 생성 ──────────────────────────────────────────

_DETAIL_COLS = [
    (0,  "StockCode",   "left"),
    (1,  "Name/Code",   "left"),
    (2,  "C.Qty",       "right"),
    (3,  "C.△Qty",      "right"),
    (4,  "C.Vol",       "right"),
    (5,  "C.Delta",     "right"),
    (6,  "C.Gamma",     "right"),
    (7,  "C.Eval PnL",  "right"),
    (8,  "C.Trade PnL", "right"),
    (9,  "Call IV",     "right"),
    (10, "Call OTM",    "center"),
    (11, "Call Code",   "left"),
    (12, "Strike",      "right"),
    (13, "Put Code",    "left"),
    (14, "Put IV",      "right"),
    (15, "Put OTM",     "center"),
    (16, "P.Qty",       "right"),
    (17, "P.△Qty",      "right"),
    (18, "P.Vol",       "right"),
    (19, "P.Delta",     "right"),
    (20, "P.Gamma",     "right"),
    (21, "P.Eval PnL",  "right"),
    (22, "P.Trade PnL", "right"),
]

def generate_html(out_path=None, open_browser=True, _data=None):
    """
    Option_DashBoard 탭을 한 번 읽어 정적 HTML 스냅샷을 생성.
    요약 테이블 + 전 종목 상세 테이블 인라인 포함.
    _data: 이미 읽어둔 데이터 dict. None이면 Excel COM에서 직접 읽음.
    """
    if out_path is None:
        out_path = os.path.join(BASE_DIR, "templates", "sso_snapshot.html")

    if _data is not None:
        data = _data
    else:
        ws   = monitor._get_ws()
        data = monitor._read_full(ws)
    now  = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # ── 요약 테이블 ──────────────────────────────────────────────────────
    headers = "".join(f"<th>{hdr}</th>" for _, hdr in data["cols"])
    num_set = set(data["num_cidx"])
    sum_rows = ""
    for row in data["rows"]:
        tds = ""
        for cidx, _ in data["cols"]:
            cell  = row.get(str(cidx), {"v": "", "bg": ""})
            align = "right" if cidx in num_set else "left"
            bg    = f"background:{cell['bg']};" if cell.get("bg") else ""
            tds  += f'<td style="text-align:{align};{bg}">{cell["v"]}</td>'
        sum_rows += f"<tr>{tds}</tr>"

    # ── 전 종목 상세 테이블 ───────────────────────────────────────────────
    det_thead = "".join(f'<th style="text-align:{a}">{h}</th>' for _, h, a in _DETAIL_COLS)
    det_body  = ""
    for code, stock in data.get("detail", {}).items():
        if not code.isdigit():
            continue
        rows_html = ""
        for row in stock["rows"]:
            t = row["type"]
            if   t == "summary": tr_style = 'style="background:#e8eaf6;font-weight:bold"'
            elif t == "futures": tr_style = 'style="background:#f3f4f6;color:#555"'
            elif row["cells"].get("10", {}).get("v") == "ATM":
                                  tr_style = 'style="background:#fff9c4;font-weight:bold"'
            else:                 tr_style = ""
            tds = "".join(
                f'<td style="text-align:{a}">{row["cells"].get(str(ci), {"v":""})["v"]}</td>'
                for ci, _, a in _DETAIL_COLS
            )
            rows_html += f"<tr {tr_style}>{tds}</tr>"
        det_body += (
            f'<div style="margin-top:20px;padding-bottom:6px;margin-bottom:6px;'
            f'border-bottom:2px solid #202123;font-size:13px;font-weight:bold;">'
            f'{code}&nbsp;&nbsp;{stock["name"]}</div>'
            f'<div style="overflow-x:auto">'
            f'<table><thead><tr>{det_thead}</tr></thead><tbody>{rows_html}</tbody></table>'
            f'</div>'
        )

    html = f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="UTF-8"/>
<title>SSO MM Snapshot</title>
<style>
  body {{ margin:0; padding:8px; font-family:'Segoe UI',sans-serif; font-size:12px; }}
  .ts {{ text-align:right; color:#888; font-size:11px; margin-bottom:6px; }}
  table {{ border-collapse:collapse; white-space:nowrap; outline:1px solid #000; outline-offset:-1px; }}
  th {{ background:#DEE7ED; color:#000; font-weight:bold; padding:4px 8px; font-size:11px;
        text-align:center; border:1px solid #b6c2cc; border-bottom:1px solid #000; }}
  td {{ padding:2px 8px; border:1px solid #e0e0e0; }}
  tr:hover td {{ background:#fffde7 !important; }}
</style></head><body>
<div class="ts">Snapshot: {now}</div>
<table><thead><tr>{headers}</tr></thead><tbody>{sum_rows}</tbody></table>
{det_body}
</body></html>"""

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)
    log.info(f"saved → {out_path}")
    if open_browser:
        webbrowser.open("file:///" + out_path.replace("\\", "/"))


if __name__ == "__main__":
    import pythoncom
    pythoncom.CoInitialize()
    generate_html()
