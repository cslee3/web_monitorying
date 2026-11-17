# -*- coding: utf-8 -*-
"""
reader_ssf.py — DashBoard 탭 실시간 모니터 (SSF MM / SSF MM2)
- DashboardMonitor.run() 을 별도 스레드에서 실행
- 0.3초마다 4개 범위를 bulk read하여 이전 값과 비교
- 변경된 셀만 SSE 클라이언트에 push
- serve.py에서 import하여 사용

섹션 구성 — 행 번호는 common.py 의 SSF_* 범위 변수에서 온다:
  main : SSF_MAIN_ROWS  — SSF MM 개별 종목 (+ 합계)
  sum1 : SSF_SUM1_ROWS  — SK하이닉스·삼성전자 + 합계
  sum2 : SSF_SUM2_ROWS  — 맨 아래 표 + 합계
  idx  : AG:AM          — SSF MM2 지수 정보 (IDX2_SECTIONS)
"""

import datetime, threading, json, os, time
from queue import Queue
import pythoncom
import win32com.client
import pywintypes

# COM 바쁨 에러 코드 (DDE/VBA 실행 중 등)
_COM_BUSY = {-2147418111, -2147417846}   # RPC_E_CALL_REJECTED, RPC_E_SERVERCALL_RETRYLATER

from common import BASE_DIR, BOOK_NAME, _pct, _num, _date, _colorscale_rank, _is_xl_error
from common import EXCEL_LOCK, FailBackoff
from common import (SSF_RANGE, SSF_MAIN_ROWS, SSF_SUM1_ROWS, SSF_SUM2_ROWS,
                    SSF_UDLY_ROWS, SSF_EXPECTED_ROW, grid_row)
from logger import get_logger
log = get_logger(__name__)

# ── 컬럼 정의 ──────────────────────────────────────────────────────────────
# MM sections: 행은 common.py SSF_MAIN_ROWS / SSF_SUM1_ROWS / SSF_SUM2_ROWS
# cidx = 0-based from B  (B=0, C=1, ..., J=8, ..., N=12, ..., AC=27)
#   2026-09-01 DashBoard 에 N열이 생겨 12 이상이 한 칸씩 밀렸다.
MM_COLS = [
    (0,  "Stock",         lambda v: str(v) if v else ""),
    (1,  "StockName",     lambda v: str(v) if v else ""),
    (2,  "LastPrice",     lambda v: _num(v, 0)),
    (3,  "Change(%)",     _pct),
    (4,  "Amt(Mil)",      lambda v: _num(v, 0)),
    (5,  "Amt Shr1",      lambda v: _num(v, 0)),
    (6,  "Amt Shr2",      lambda v: _num(v, 0)),
    (7,  "Sprd Score",    lambda v: "" if (v is None or v == "") else ("" if _is_xl_error(v) else (f"{int(round(float(v)*100))}%" if isinstance(v, (int, float)) else str(v)))),  # I열, 정수 % (문자열이면 그대로)
    # cidx 8 = J열 Ask  (Excel 숨김)
    # cidx 9 = K열 Bid  (Excel 숨김)
    (10, "MM Spread",     lambda v: str(v) if v else ""),
    (11, "Vol Score",     lambda v: _num(v, 2)),
    (13, "△Shares",       lambda v: _num(v, 0)),
    (14, "Diff",          lambda v: _num(v, 0)),
    # cidx 12 = N열 — 2026-09-01 신설(헤더 없음). 화면에는 안 쓴다
    # cidx 15 = Q열 Volume(Lots) (Excel 숨김)
    (16, "Vol(Mil)",      lambda v: _num(v, 0)),
    (17, "Delta(Shr)",    lambda v: _num(v, 0)),
    (18, "Delta(Mil)",    lambda v: _num(v, 0)),
    (19, "Basis Ratio",   _pct),
    (20, "Theo Basis",    lambda v: _num(v, 0)),
    (21, "Ex1 B-Sp",      lambda v: _num(v, 0)),
    (22, "Ex1 S-Sp",      lambda v: _num(v, 0)),
    (23, "Ex2 Basis",     lambda v: _num(v, 0)),
    (24, "Ex2 B-Sp",      lambda v: _num(v, 0)),
    (25, "Ex2 S-Sp",      lambda v: _num(v, 0)),
    (26, "MTM PnL",       lambda v: _num(v, 0)),
    (27, "Theo PnL",      lambda v: _num(v, 0)),
]
MM_NUM_CIDX  = {c[0] for c in MM_COLS if c[0] not in (0, 1, 10)}

# 컬럼 헤더 두 번째 줄 (단축명과 다른 경우만)
MM_COL_SUBS = {
    3:  "Change (%)",
    4:  "Amount (Mil KRW)",
    5:  "Amount Shr1",
    6:  "Amount Shr2",
    13: "△Shares",
    16: "Volume (Mkrw)",
    17: "Delta (Shares)",
    18: "Delta (Mil)",
    21: "Ex1 B-Spread",
    22: "Ex1 S-Spread",
    23: "Theo Basis",
    24: "Ex2 B-Spread",
    25: "Ex2 S-Spread",
}

# ── 섹션 정의 — SSF_RANGE(B2:AM…) 단일 bulk read 기준 (COM 호출 통합) ──────────
# row_s/row_e : B2 기준 0-based 행 오프셋 (row2=0, row3=1, row5=3, ...)
# col_s/col_e : B  기준 0-based 열 오프셋 (B=0 … AA=25 … AC=27 … AM=37)
#   2026-09-01 DashBoard 에 열이 하나 늘어 AC 이후가 한 칸씩 밀렸다.

# MM 섹션 (B:AB = cols 0~26)
MM_SECTIONS = [
    {"id": "main", "row_s": grid_row(SSF_MAIN_ROWS[0]), "row_e": grid_row(SSF_MAIN_ROWS[1])},
    {"id": "sum1", "row_s": grid_row(SSF_SUM1_ROWS[0]), "row_e": grid_row(SSF_SUM1_ROWS[1])},
    {"id": "sum2", "row_s": grid_row(SSF_SUM2_ROWS[0]), "row_e": grid_row(SSF_SUM2_ROWS[1])},
]

# IDX2 섹션 (has_header: True면 첫 번째 행을 헤더로 처리)
# text_ci: 문자열 그대로 표시할 relative column index (숫자 포맷 제외)
IDX2_SECTIONS = [
    # 위쪽(5~27행)은 종목을 그보다 아래에 넣으면 안 밀린다. 밀리면 행 번호만 고칠 것.
    {"id": "idx1", "row_s": grid_row(5),  "row_e": grid_row(12), "col_s": 31, "col_e": 37, "has_header": True,  "text_ci": {0, 1, 2}},  # AG5:AM12 (합계 포함)
    {"id": "idx2", "row_s": grid_row(13), "row_e": grid_row(13), "col_s": 31, "col_e": 32, "has_header": False, "text_ci": {0, 1}, "empty_dash": True},  # AG13:AH13 (Q150 Roll)
    {"id": "idx3", "row_s": grid_row(14), "row_e": grid_row(15), "col_s": 31, "col_e": 37, "has_header": False, "text_ci": {0, 1, 2},
     "header": ["IdxCode", "IndexName", "Fund", "Delta", "Volume", "MTM PnL", "Theo PnL"]},                                             # AG14:AM15 (Ksq150 Basket)
    {"id": "idx4", "row_s": grid_row(16), "row_e": grid_row(17), "col_s": 31, "col_e": 37, "has_header": False, "text_ci": {0, 1, 2},
     "header": ["IdxCode", "IndexName", "Fund", "Delta", "Volume", "MTM PnL", "Theo PnL"]},                                             # AG16:AM17 (KODEX)
    {"id": "idxS", "row_s": grid_row(18), "row_e": grid_row(18), "col_s": 36, "col_e": 37, "has_header": False, "text_ci": {0}},          # AL18:AM18 (Sector PnL)
    # 2026-11 엑셀에 27행 'K200 Basket(51105)' 이 생겨 Basket PnL 이 27→28행 (빈 28행이 없어져 Udly 29행은 그대로)
    {"id": "idx5", "row_s": grid_row(19), "row_e": grid_row(28), "col_s": 31, "col_e": 37, "has_header": True,  "text_ci": {0, 1, 2}, "colorscale": False},  # AG19:AM28 (IndexCode 머리 ~ Basket PnL)
    # 아래 둘은 종목 표 행 삽입에 따라 밀린다 → common.py 변수
    {"id": "idx6", "row_s": grid_row(SSF_UDLY_ROWS[0]), "row_e": grid_row(SSF_UDLY_ROWS[1]), "col_s": 31, "col_e": 37, "has_header": True,
     "text_ci": {0, 1, 2}, "theo_pnl_rci": 5, "skip_blank": True, "dec4_rci": {3, 4}},   # Udly 머리 ~ 합산행. rci3=Vol Score,4=Sprd Score 소수4자리
    {"id": "idx7", "row_s": grid_row(SSF_EXPECTED_ROW), "row_e": grid_row(SSF_EXPECTED_ROW), "col_s": 36, "col_e": 37, "has_header": False, "text_ci": {0}},  # AL:AM (Expected PnL | 값)
]

TOTAL_VALS = {"합계", "합 계", "Total", "소계"}

# ssf_history 컬럼 ← MM_COLS 헤더 이름 (순서 = INSERT 순서)
#   cidx 를 숫자로 박아 두면 엑셀 열이 늘 때 조용히 밀린다(2026-09-01 N열 신설 때
#   9/2~ 이력이 한 칸씩 밀려 저장됨). 이름으로 찾고, 이름이 없으면 import 시점에 죽는다.
#   theo_price 컬럼에는 예전부터 Basis Ratio 를 넣어 왔다 — 이력 호환 위해 유지.
HIST_COLS = [
    ("stock_name", "StockName"),  ("last_price", "LastPrice"),  ("change_pct", "Change(%)"),
    ("amt_mil",    "Amt(Mil)"),   ("amt_shr1",   "Amt Shr1"),   ("amt_shr2",   "Amt Shr2"),
    ("sprd_score", "Sprd Score"), ("mm_spread",  "MM Spread"),  ("vol_score",  "Vol Score"),
    ("shares",     "△Shares"),    ("diff",       "Diff"),       ("vol_mil",    "Vol(Mil)"),
    ("delta_shr",  "Delta(Shr)"), ("delta_mil",  "Delta(Mil)"), ("theo_price", "Basis Ratio"),
    ("theo_basis", "Theo Basis"), ("ex1_bsp",    "Ex1 B-Sp"),   ("ex1_ssp",    "Ex1 S-Sp"),
    ("ex2_basis",  "Ex2 Basis"),  ("ex2_bsp",    "Ex2 B-Sp"),   ("ex2_ssp",    "Ex2 S-Sp"),
    ("mtm_pnl",    "MTM PnL"),    ("theo_pnl",   "Theo PnL"),
]
HIST_TEXT_COLS = {"stock_name", "mm_spread"}
_MM_CIDX_BY_NAME = {name: cidx for cidx, name, _ in MM_COLS}
HIST_CIDX = [(col, _MM_CIDX_BY_NAME[name]) for col, name in HIST_COLS]
# INSERT·덤프가 같은 목록을 쓴다 — 덤프 파일 컬럼 순서 = 저장 순서
HIST_DB_COLS = ["ts", "stock"] + [c for c, _ in HIST_COLS]

# DB 저장 허용 시간대 (HH, MM) — END 는 **미포함**(15:34:59 까지 저장)
#   덤프가 END 와 같은 시각에 돌므로, 포함이면 덤프 SELECT~DELETE 사이에 들어온 행은
#   덤프 없이 지워지고 DELETE 뒤에 들어온 행은 DB 에 영영 남았다.
DB_SAVE_START = (9, 5)
DB_SAVE_END   = (15, 35)
# 일별 SQL 덤프 시각 (장 마감 후)
DB_DUMP_TIME  = (15, 35)



# ColorScale 그라디언트 적용 컬럼 (cidx 기준)
# F=4(Amt Mil), R=16(Delta Shr), S=17(Delta Mil), AB=26(Theo PnL)
COLORSCALE_CIDX = {4, 17, 18, 27}

# cidx → 스케일 기준 cidx (값도 기준 컬럼에서 가져옴)
# Delta(Shr) cidx17 는 Delta(Mil) cidx18 기준으로 색상 결정
COLORSCALE_REF = {17: 18}


def _raw_str(v):
    """Excel raw 값 → 문자열. 숫자도 그대로 str 변환 (텍스트 컬럼용)."""
    if v is None or v == "": return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if _is_xl_error(v): return ""
        return str(int(round(v)))
    s = str(v)
    if s.startswith("#"): return ""
    return s

def _raw(v):
    """Excel raw 값 → 문자열. 숫자는 천단위 콤마, 0은 '-'.
    #BLOCKED! / #VALUE! 등 Excel 에러값은 빈 문자열로 처리.
    """
    if v is None or v == "": return ""
    if isinstance(v, datetime.datetime):
        return v.strftime("%H:%M:%S") if v.date() == datetime.date.today() else v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if _is_xl_error(v): return ""
        return _num(v, 0)
    s = str(v)
    if s.startswith("#"): return ""   # #BLOCKED!, #VALUE!, #REF!, #N/A 등
    return s


def _read_mm(bulk):
    """SSF_RANGE bulk 데이터 → MM_SECTIONS 슬라이싱 → 섹션 리스트 반환."""
    cols = [(c[0], c[1], MM_COL_SUBS.get(c[0], "")) for c in MM_COLS]
    sections = []
    for sec in MM_SECTIONS:
        rows, meta = _read_section(bulk[sec["row_s"]: sec["row_e"] + 1], MM_COLS)
        sections.append({
            "id":       sec["id"],
            "cols":     cols,
            "num_cidx": list(MM_NUM_CIDX),
            "rows":     rows,
            "row_meta": meta,
        })
    return sections


_IDX2_THEO_PNL_RCI = 6   # 7열 섹션에서 Theo PnL의 relative column index

def _read_idx2(bulk):
    """SSF_RANGE bulk 데이터 → IDX2_SECTIONS 슬라이싱 → {v, bg} 2D 배열 반환."""
    sections = []
    ncols = len(bulk[0]) if bulk else 0
    for sec in IDX2_SECTIONS:
        text_ci      = sec.get("text_ci", set())
        skip_rci     = sec.get("skip_rci", set())
        skip_rows    = sec.get("skip_rows", set())
        empty_dash   = sec.get("empty_dash", False)
        dec4_rci     = sec.get("dec4_rci", set())    # 소수 4자리로 표시할 rci(예: idx6 Vol/Sprd Score)
        ncol_sec     = sec["col_e"] - sec["col_s"] + 1
        has_theo     = ncol_sec == 7 and sec.get("colorscale", True)
        theo_pnl_rci = sec.get("theo_pnl_rci", _IDX2_THEO_PNL_RCI)

        # Theo PnL colorscale 사전 계산 (헤더 행 제외)
        theo_rank = {}
        if has_theo:
            theo_ci = sec["col_s"] + theo_pnl_rci
            start   = 1 if sec["has_header"] else 0
            vals    = []
            for row_data in bulk[sec["row_s"] + start: sec["row_e"] + 1]:
                if row_data is None: continue
                v = row_data[theo_ci] if theo_ci < len(row_data) else None
                if isinstance(v, (int, float)) and not isinstance(v, bool) and not _is_xl_error(v):
                    vals.append(float(v))
            theo_rank = _colorscale_rank(vals)

        rows = []
        for abs_ri, row_data in enumerate(bulk[sec["row_s"]: sec["row_e"] + 1], start=sec["row_s"]):
            if abs_ri in skip_rows:
                continue
            if sec.get("skip_blank") and (row_data is None or all(
                    v in (None, "") for v in row_data[sec["col_s"]: sec["col_e"] + 1])):
                continue                      # 표 사이 빈 행 (행 번호를 박지 않는다)
            if row_data is None:
                row_data = [None] * ncols
            row = []
            for rci, ci in enumerate(range(sec["col_s"], sec["col_e"] + 1)):
                if rci in skip_rci:
                    continue
                raw_v = row_data[ci] if ci < len(row_data) else None
                if rci in text_ci:
                    val = _raw_str(raw_v)
                elif rci in dec4_rci:
                    if isinstance(raw_v, str):
                        val = _raw(raw_v)                # 라벨(헤더 "Vol Score"·"Avg") 그대로
                    elif (isinstance(raw_v, (int, float)) and not isinstance(raw_v, bool)
                          and not _is_xl_error(raw_v)):
                        val = "-" if float(raw_v) == 0 else f"{float(raw_v):,.4f}"  # 0→"-", 그 외 소수4자리
                    else:
                        val = "-"                        # 없음(None/빈값)·에러 → "-"
                else:
                    val = _raw(raw_v)
                if empty_dash and val == "": val = "-"
                bg    = ""
                if has_theo and rci == theo_pnl_rci and isinstance(raw_v, (int, float)) and not isinstance(raw_v, bool) and not _is_xl_error(raw_v):
                    bg = theo_rank.get(float(raw_v), "")
                row.append({"v": val, "bg": bg})
            rows.append(row)
        sections.append({
            "id":         sec["id"],
            "has_header": sec["has_header"],
            "header":     sec.get("header"),
            "raw":        True,
            "rows":       rows,
        })
    return sections


def _read_section(all_vals, cols):
    """raw Excel 2D 튜플을 섹션 rows / row_meta 로 변환."""
    rows, row_meta = [], []
    ncols = len(all_vals[0]) if all_vals else 0

    first_cidx = cols[0][0]
    first_hdr  = cols[0][1]

    # ColorScale 순위 기반 색상 사전 계산 (REF 컬럼은 기준 컬럼 스케일 사용)
    scale_cidx = {COLORSCALE_REF.get(c, c) for c in COLORSCALE_CIDX}
    cs_vals = {cidx: [] for cidx in scale_cidx}
    for row_data in all_vals:
        if row_data is None:
            continue
        for cidx in scale_cidx:
            if cidx < len(row_data):
                v = row_data[cidx]
                try:
                    cs_vals[cidx].append(float(v))
                except (TypeError, ValueError):
                    pass

    cs_rank = {cidx: _colorscale_rank(vals) for cidx, vals in cs_vals.items()}

    for row_data in all_vals:
        if row_data is None:
            row_data = [None] * ncols

        # 헤더 행 건너뜀
        if str(row_data[first_cidx] or "").strip() == first_hdr:
            row_meta.append({"sep": True, "total": False})
            rows.append({})
            continue

        cells = {}
        any_val = False
        for cidx, _, fmt in cols:
            raw  = row_data[cidx]
            fval = fmt(raw) if (raw is not None and raw != "") else ""
            if fval: any_val = True

            # ColorScale 배경색 계산 (REF 컬럼이 있으면 그 컬럼 값·순위 사용)
            bg = ""
            if cidx in COLORSCALE_CIDX:
                ref = COLORSCALE_REF.get(cidx, cidx)
                ref_raw = row_data[ref] if ref != cidx else raw
                try:
                    bg = cs_rank.get(ref, {}).get(float(ref_raw), "")
                except (TypeError, ValueError):
                    bg = ""

            cells[str(cidx)] = {
                "v":   fval,
                "raw": raw,
                "bg":  bg,
            }

        if not any_val:
            row_meta.append({"sep": True, "total": False})
            rows.append({})
            continue

        is_total = (
            cells.get("0", {}).get("v", "") in TOTAL_VALS or
            cells.get("1", {}).get("v", "") in TOTAL_VALS
        )
        row_meta.append({"sep": False, "total": is_total})
        rows.append(cells)

    return rows, row_meta


class DashboardMonitor:
    """
    Excel DashBoard 탭을 주기적으로 읽어 변경분을 SSE 클라이언트에 push하는 모니터.
    - _full_data : 최신 전체 섹션 데이터 (신규 브라우저 접속 시 제공)
    - _clients   : 연결된 SSE 클라이언트 큐 목록
    """

    def __init__(self):
        self._clients_lock = threading.Lock()
        self._clients      = []
        self._full_lock    = threading.Lock()
        self._full_data    = None
        self.db_save_enabled = True
        self._db_conn        = None
        self._last_status_ts = 0      # 마지막 상태 출력 시각
        self._changes_since  = 0      # 마지막 상태 출력 이후 변경 건수
        threading.Thread(target=self._dump_scheduler, daemon=True).start()
        self._read_ok        = False  # 마지막 Excel 읽기 성공 여부
        self._running        = False  # 기본값: 중지 (터미널에서 r 입력으로 시작)
        self._wake           = threading.Event()   # resume() 시 sleep 즉시 해제
        self._raw_lock       = threading.Lock()
        self._raw_grid       = None   # SSF_RANGE 원본 값 (틀 기반 화면용)
        self._db_err_ts      = 0.0   # 마지막 DB 에러 로그 시각 (스팸 방지)
        self._db_ok          = False  # DB 연결 성공 여부 (status 표시용, 네트워크 I/O 없이 읽음)

    # ── 모니터 시작/중지 ──────────────────────────────────────────────────

    def pause(self):
        self._running = False
        self._push(json.dumps({"type": "monitor_paused", "mon": "ssf"}))

    def resume(self):
        self._running = True
        self._wake.set()  # 대기 중인 sleep 즉시 해제
        self._push(json.dumps({"type": "monitor_resumed", "mon": "ssf"}))

    def is_running(self):
        return self._running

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
        """가공 전 SSF_RANGE 원본 그리드. 틀(layout_ssf.json)과 인덱스가 1:1 대응."""
        with self._raw_lock:
            return self._raw_grid

    def get_full(self):
        with self._full_lock:
            return self._full_data

    def toggle_db_save(self):
        self.db_save_enabled = not self.db_save_enabled
        return self.db_save_enabled

    def _get_db_conn(self):
        import socket
        import mysql.connector
        from db_manager import DB_HOST, DB_PORT, DB_USER, DB_PASSWORD, DB_NAME

        # 기존 연결 상태 확인 (is_connected가 내부 에러 낼 수 있으므로 통째로 방어)
        if self._db_conn is not None:
            try:
                self._db_conn.ping(reconnect=False)
                return self._db_conn
            except Exception:
                try: self._db_conn.close()
                except Exception: pass
                self._db_conn = None

        # 포트 열려있는지 먼저 확인 (hang 방지)
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            s.settimeout(2)
            s.connect((DB_HOST, DB_PORT))
            s.close()
        except Exception:
            raise ConnectionError(f"MySQL 미연결 ({DB_HOST}:{DB_PORT})")

        self._db_conn = mysql.connector.connect(
            host=DB_HOST, port=DB_PORT,
            user=DB_USER, password=DB_PASSWORD,
            database=DB_NAME, charset="utf8mb4",
            connection_timeout=3,
            ssl_disabled=True,
        )
        return self._db_conn

    def _save_to_db(self, data, ts):
        def _parse(v):
            if v is None or v == "": return None
            try: return float(str(v).replace(",", "").replace("%", "").strip())
            except: return None

        main_sec = next((s for s in data["sections"] if s["id"] == "main"), None)
        if main_sec is None:
            return

        def _r(row, cidx):
            """raw 값 우선 사용, 없으면 포매팅 값으로 fallback."""
            cell = row.get(str(cidx), {})
            raw  = cell.get("raw")
            return _parse(raw) if raw is not None else _parse(cell.get("v"))

        rows_to_insert = []
        for row in main_sec["rows"]:
            stock = row.get("0", {}).get("v", "")
            if not stock or stock in TOTAL_VALS:
                continue
            vals = [ts, stock]
            for col, cidx in HIST_CIDX:
                if col in HIST_TEXT_COLS:
                    vals.append(row.get(str(cidx), {}).get("v") or None)
                else:
                    vals.append(_r(row, cidx))
            rows_to_insert.append(tuple(vals))

        if not rows_to_insert:
            return
        try:
            conn = self._get_db_conn()
            cur  = conn.cursor()
            cur.executemany(
                f"INSERT IGNORE INTO ssf_history ({', '.join(HIST_DB_COLS)}) "
                f"VALUES ({','.join(['%s'] * len(HIST_DB_COLS))})", rows_to_insert)
            conn.commit()
            cur.close()
            self._db_ok = True
            log.info(f"db saved {len(rows_to_insert)} rows  ts={ts:.3f}")
        except Exception as e:
            self._db_ok = False
            now = time.time()
            if now - self._db_err_ts >= 60:
                log.error(f"db save error: {e}")
                self._db_err_ts = now
            self._db_conn = None

    def _dump_scheduler(self):
        """매일 DB_DUMP_TIME에 _dump_and_cleanup 실행."""
        while True:
            now   = datetime.datetime.now()
            target = now.replace(hour=DB_DUMP_TIME[0], minute=DB_DUMP_TIME[1],
                                 second=0, microsecond=0)
            if now >= target:
                target += datetime.timedelta(days=1)
            wait_sec = (target - now).total_seconds()
            time.sleep(wait_sec)
            dump_date = datetime.datetime.now().date()
            log.warning(f"dump 스케줄 실행 ({dump_date})")
            self._dump_and_cleanup(dump_date)

    def _new_db_conn(self):
        """덤프 전용 독립 커넥션 (공유 _db_conn 사용 안 함)."""
        import socket
        import mysql.connector
        from db_manager import DB_HOST, DB_PORT, DB_USER, DB_PASSWORD, DB_NAME
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            s.settimeout(2)
            s.connect((DB_HOST, DB_PORT))
            s.close()
        except Exception:
            raise ConnectionError(f"MySQL 미연결 ({DB_HOST}:{DB_PORT})")
        return mysql.connector.connect(
            host=DB_HOST, port=DB_PORT,
            user=DB_USER, password=DB_PASSWORD,
            database=DB_NAME, charset="utf8mb4",
            connection_timeout=3,
            ssl_disabled=True,
        )

    def _dump_and_cleanup(self, dump_date):
        """당일 ssf_history 데이터를 SQL 파일로 덤프하고 DB에서 삭제."""
        log.warning(f"dump 시작 ({dump_date})")
        day_start = datetime.datetime.combine(dump_date, datetime.time.min).timestamp()
        day_end   = datetime.datetime.combine(
            dump_date + datetime.timedelta(days=1), datetime.time.min
        ).timestamp()

        dump_dir = os.path.join(BASE_DIR, "ssf_history")
        os.makedirs(dump_dir, exist_ok=True)
        base  = f"ssf_history_{dump_date.strftime('%Y%m%d')}"
        fname = os.path.join(dump_dir, f"{base}.sql")
        if os.path.exists(fname):
            n = 1
            while os.path.exists(os.path.join(dump_dir, f"{base}_{n}.sql")):
                n += 1
            fname = os.path.join(dump_dir, f"{base}_{n}.sql")

        conn = None
        try:
            log.warning("dump: DB 연결 중...")
            conn = self._new_db_conn()
            cur  = conn.cursor()
            log.warning("dump: SELECT 실행 중...")
            # SELECT * 가 아니라 저장과 같은 컬럼 목록으로 — 파일 컬럼 순서를 고정
            cur.execute(
                f"SELECT {', '.join(HIST_DB_COLS)} FROM ssf_history "
                "WHERE ts >= %s AND ts < %s ORDER BY ts",
                (day_start, day_end),
            )
            rows = cur.fetchall()
            cols = list(HIST_DB_COLS)
            log.warning(f"dump: {len(rows)} rows 조회 완료")

            if rows:
                def _sql_val(v):
                    if v is None:               return "NULL"
                    if isinstance(v, str):      return "'" + v.replace("'", "''") + "'"
                    return str(v)

                col_str = ", ".join(cols)
                log.warning(f"dump: SQL 파일 작성 중 → {fname}")
                with open(fname, "w", encoding="utf-8") as f:
                    f.write(f"-- ssf_history {dump_date}  ({len(rows)} rows)\n")
                    f.write(f"INSERT INTO ssf_history ({col_str}) VALUES\n")
                    lines = [
                        "  (" + ", ".join(_sql_val(v) for v in row) + ")"
                        for row in rows
                    ]
                    f.write(",\n".join(lines) + ";\n")

                log.warning("dump: DB DELETE 중...")
                # 파일에 쓴 마지막 ts 까지만 지운다 — SELECT 뒤에 들어온 행이 덤프 없이 지워지지 않게
                cur.execute(
                    "DELETE FROM ssf_history WHERE ts >= %s AND ts <= %s",
                    (day_start, rows[-1][0]),
                )
                conn.commit()
                log.warning(f"dumped {len(rows)} rows → {fname}, DB 정리 완료")
            else:
                log.warning(f"dump 대상 없음 ({dump_date})")

            cur.close()
        except Exception as e:
            log.error(f"dump error: {e}")
        finally:
            if conn is not None:
                try: conn.close()
                except Exception: pass

        # 스냅샷 HTML 아카이브 저장
        self._archive_html(dump_date)

        # 로그 아카이브 (log/archive/web_monitor_YYYYMMDD.log)
        try:
            import logger as _logger_mod
            _logger_mod.archive_log(dump_date)
        except Exception as e:
            log.error(f"log archive error: {e}")

    def _archive_html(self, dump_date):
        """ssf_mm / ssf_mm2 / sso_mm 스냅샷을 archive/ 폴더에 날짜 접미사로 저장."""
        import reader_sso
        archive_dir = os.path.join(BASE_DIR, "archive")
        os.makedirs(archive_dir, exist_ok=True)
        date_str = dump_date.strftime("%Y%m%d")

        # 메모리에 캐시된 데이터 우선 사용 (COM 재호출·스레드 충돌 방지)
        with self._full_lock:
            ssf_data = self._full_data
        with reader_sso.monitor._full_lock:
            sso_data = reader_sso.monitor._full_data

        try:
            generate_html(os.path.join(archive_dir, f"ssf_mm_{date_str}.html"),
                          open_browser=False, _data=ssf_data)
            generate_html_idx(os.path.join(archive_dir, f"ssf_mm2_{date_str}.html"),
                              open_browser=False, _data=ssf_data)
            reader_sso.generate_html(os.path.join(archive_dir, f"sso_mm_{date_str}.html"),
                                     open_browser=False, _data=sso_data)
            log.warning(f"archive saved → ssf_mm_{date_str}.html, ssf_mm2_{date_str}.html, sso_mm_{date_str}.html")
        except Exception as e:
            log.error(f"archive error: {e}")

    def _refresh_db_ok(self):
        """DB 연결 가능 여부를 확인해 _db_ok 플래그 업데이트 (별도 스레드에서 호출)."""
        try:
            self._get_db_conn()
            self._db_ok = True
        except Exception:
            self._db_ok = False

    def _print_status(self):
        now_str = datetime.datetime.now().strftime("%H:%M:%S")
        issues  = []

        # Excel 읽기 상태
        xl_str = "Excel:OK" if self._read_ok else "Excel:ERR ⚠"
        if not self._read_ok:
            issues.append("Excel 읽기 실패")

        # DB 상태 (_db_ok 플래그만 읽음 — 네트워크 I/O 없음)
        if not self.db_save_enabled:
            db_str = "DB:OFF"
        elif self._db_ok:
            db_str = "DB:OK"
        else:
            db_str = "DB:ERR ⚠"
            issues.append("MySQL 연결 안됨")

        # SSE 클라이언트 수
        with self._clients_lock:
            n_clients = len(self._clients)

        # 시스템 부하 (psutil 있으면)
        load_str = ""
        try:
            import psutil
            cpu = psutil.cpu_percent(interval=None)
            mem = psutil.virtual_memory().percent
            load_str = f" | CPU:{cpu:.0f}% MEM:{mem:.0f}%"
        except ImportError:
            pass

        changes = self._changes_since
        self._changes_since = 0

        run_str = "SSF:실행중" if self._running else "SSF:중지"
        status  = "OK" if not issues else " / ".join(issues)
        log.info(f"{run_str} | {xl_str} | {db_str} | 클라이언트:{n_clients} | 변경:{changes}건/30s{load_str} | {status}")

    def _push(self, payload_str):
        with self._clients_lock:
            dead = []
            for q in self._clients:
                try: q.put_nowait(payload_str)
                except: dead.append(q)
            for q in dead:
                self._clients.remove(q)

    def _get_xl_ws(self):
        """실행 중인 Excel에서 BOOK_NAME 워크북을 이름으로 찾아 (xl, ws) 반환.
        GetObject(path) 대신 GetActiveObject 사용 — OneDrive 경로 불일치 문제 회피.
        """
        xl = win32com.client.GetActiveObject("Excel.Application")
        for i in range(1, xl.Workbooks.Count + 1):
            wb = xl.Workbooks.Item(i)
            if wb.Name == BOOK_NAME:
                return xl, wb.Sheets("DashBoard")
        raise RuntimeError(f"'{BOOK_NAME}' 파일이 Excel에서 열려있지 않음")

    def _read_full(self, ws):
        # SSF_RANGE 단일 COM 호출 — 헤더·MM·IDX 전 영역 커버
        bulk = ws.Range(SSF_RANGE).Value

        # 틀 기반 화면(ssf_mm)용 — 가공 전 원본 그리드를 그대로 보관한다.
        # build_layout.py 가 뜬 틀과 같은 범위라 [행][열] 인덱스가 그대로 맞는다.
        with self._raw_lock:
            self._raw_grid = bulk

        # 실시간 셀(장중 갱신) — bulk[행-2][열-2] (B2=bulk[0][0])
        def _cell(r, c):
            return bulk[r][c] if len(bulk) > r and len(bulk[r]) > c else None
        def _valid(x):
            # 숫자만 통과; Excel 오류값(#N/A·#VALUE!·#REF! 등 CVErr ≈ ±2.1468e9)은 쓰레기로 간주 → None
            if not isinstance(x, (int, float)) or isinstance(x, bool):
                return None
            return None if abs(x) >= 2_000_000_000 else x
        def _f2(x):
            v = _valid(x)
            return round(float(v), 2) if v is not None else None
        def _fi(x):   # 정수(음수 가능)
            v = _valid(x)
            return int(round(v)) if v is not None else None
        # 행은 common.py 범위 변수에서 — SK하이닉스·삼성전자 표 첫 두 행(Basis),
        # 맨 아래 표 첫 두 행(Spread·Book/Mkt Amount). 열: AG=31, AH=32, AM=37 (B=0)
        _b, _s = grid_row(SSF_SUM1_ROWS[0]), grid_row(SSF_SUM2_ROWS[0])
        book_latest = _f2(_cell(_s, 37))       # AM{SUM2 첫 행}   = Outstanding Book Value(실시간)
        eval_latest = _f2(_cell(_s + 1, 37))   # AM{SUM2 첫 행+1} = Outstanding Market Value(실시간)
        # 종목 Basis/Spread(정수, AG열) + Ratio(소수, AH열) — Global MM 실시간 엑셀
        hy_basis   = _fi(_cell(_b, 31))        # AG{SUM1 첫 행}   = SK Hynix Basis
        hy_bratio  = _fi(_cell(_b, 32))        # AH{SUM1 첫 행}   = SK Hynix Basis Ratio
        sec_basis  = _fi(_cell(_b + 1, 31))    # AG{SUM1 첫 행+1} = SEC Basis
        sec_bratio = _fi(_cell(_b + 1, 32))    # AH{SUM1 첫 행+1} = SEC Basis Ratio
        hy_spread  = _fi(_cell(_s, 31))        # AG{SUM2 첫 행}   = SK Hynix Spread
        hy_sratio  = _fi(_cell(_s, 32))        # AH{SUM2 첫 행}   = SK Hynix Spread Ratio
        sec_spread = _fi(_cell(_s + 1, 31))    # AG{SUM2 첫 행+1} = SEC Spread
        sec_sratio = _fi(_cell(_s + 1, 32))    # AH{SUM2 첫 행+1} = SEC Spread Ratio

        # 최신값 유지 — 소스 셀이 일시적으로 비면(None) 직전 값 보존(세션 메모리, 전 클라이언트 공유)
        if not hasattr(self, "_last_quote"):
            self._last_quote = {}
        _cache = self._last_quote
        def _hold(k, v):
            if v is not None:
                _cache[k] = v
                return v
            return _cache.get(k)
        eval_latest = _hold("eval_latest", eval_latest)
        book_latest = _hold("book_latest", book_latest)
        hy_basis   = _hold("hy_basis", hy_basis)
        hy_bratio  = _hold("hy_bratio", hy_bratio)
        hy_spread  = _hold("hy_spread", hy_spread)
        hy_sratio  = _hold("hy_sratio", hy_sratio)
        sec_basis  = _hold("sec_basis", sec_basis)
        sec_bratio = _hold("sec_bratio", sec_bratio)
        sec_spread = _hold("sec_spread", sec_spread)
        sec_sratio = _hold("sec_sratio", sec_sratio)

        header = {
            "base_date": _date(bulk[0][1]),   # C2
            "ytd":       _date(bulk[1][1]),   # C3
            "ir":        _pct(bulk[0][4]),    # F2
            "exp1":      _date(bulk[0][7]),   # I2
            "exp2":      _date(bulk[1][7]),   # I3
            "u2": _raw(bulk[0][20]), "v2": _raw(bulk[0][21]),  # V2, W2
            "u3": _raw(bulk[1][20]), "v3": _raw(bulk[1][21]),  # V3, W3
            #   2026-09-01 N열 신설로 U/V → V/W 로 밀렸다 (Delta Alert / Excel Updated)
            "eval_latest": eval_latest,       # Mkt Amount  — Outstanding Market Value(실시간)
            "book_latest": book_latest,       # Book Amount — Outstanding Book Value(실시간)
            # 종목 Basis/Ratio/Spread/Ratio (실시간)
            "hy_basis": hy_basis, "hy_bratio": hy_bratio, "hy_spread": hy_spread, "hy_sratio": hy_sratio,
            "sec_basis": sec_basis, "sec_bratio": sec_bratio, "sec_spread": sec_spread, "sec_sratio": sec_sratio,
        }

        mm_sections  = _read_mm(bulk)
        idx_sections = _read_idx2(bulk)

        result = {
            "header": header,
            "sections": mm_sections + idx_sections,
            "updated": datetime.datetime.now().strftime("%H:%M:%S"),
        }
        return result

    def run(self):
        pythoncom.CoInitialize()
        prev_data = None
        ws        = None
        xl        = None
        _last_db_save = 0.0   # DB 저장은 루프속도와 무관하게 ~1초 간격 유지
        _save_thread  = None  # 직전 저장 스레드 — 겹침 방지용
        # ── 루프 타이밍 진단 누적 (30초마다 요약 로그) ──
        _lp_n = _lp_sum = _lp_max = 0.0     # 루프 전체 소요
        _com_n = _com_sum = _com_max = 0.0  # COM read 소요
        _push_max = 0.0                     # SSE push 소요
        _fb   = FailBackoff(log, "SSF")     # Excel 실패 시 대기 늘림 + 같은 오류 로그 억제
        _wait = 0.05

        while True:
            if not self._running:
                if ws is not None:
                    ws        = None   # COM 참조 해제
                    xl        = None
                    prev_data = None
                    self._read_ok = False
                self._wake.wait(timeout=0.5)
                self._wake.clear()
                continue

            _loop_t0 = time.time()
            try:
                _t0 = time.time()
                with EXCEL_LOCK:            # 다른 리더의 COM 호출과 겹치지 않게
                    if ws is None:
                        xl, ws = self._get_xl_ws()
                    data = self._read_full(ws)
                _dt  = time.time() - _t0
                _com_n += 1; _com_sum += _dt
                if _dt > _com_max: _com_max = _dt
                if _dt > 0.5:
                    log.warning(f"COM read slow: {_dt:.2f}s")
                self._read_ok = True
                _fb.ok()
                now_str = datetime.datetime.now().strftime("%H:%M:%S")

                if prev_data is None:
                    with self._full_lock:
                        self._full_data = data
                    prev_data = data
                    log.warning("initial load done")
                    threading.Thread(target=self._refresh_db_ok, daemon=True).start()
                    self._wake.wait(timeout=1.0)
                    self._wake.clear()
                    continue

                changes = []
                for sec_new, sec_old in zip(data["sections"], prev_data["sections"]):
                    sid = sec_new["id"]
                    if sec_new.get("raw"):
                        for ri, (new_row, old_row) in enumerate(zip(sec_new["rows"], sec_old["rows"])):
                            for ci, (nc, oc) in enumerate(zip(new_row, old_row)):
                                if nc["v"] != oc["v"] or nc["bg"] != oc["bg"]:
                                    changes.append({"key": f"{sid}_{ri}_{ci}", "v": nc["v"], "bg": nc["bg"]})
                    else:
                        for ri, (new_row, old_row) in enumerate(zip(sec_new["rows"], sec_old["rows"])):
                            for cidx, *_ in sec_new["cols"]:
                                new_cell = new_row.get(str(cidx), {})
                                old_cell = old_row.get(str(cidx), {})
                                new_v  = new_cell.get("v", "")
                                old_v  = old_cell.get("v", "")
                                new_bg = new_cell.get("bg", "")
                                old_bg = old_cell.get("bg", "")
                                if new_v == old_v and new_bg == old_bg: continue
                                changes.append({
                                    "key": f"{sid}_{ri}_{cidx}",
                                    "v":   new_v,
                                    "bg":  new_bg,
                                })

                data["updated"] = now_str
                with self._full_lock:
                    self._full_data = data
                _pt0 = time.time()
                self._push(json.dumps({"cells": changes, "updated": now_str, "header": data["header"]}))
                _pd = time.time() - _pt0
                if _pd > _push_max: _push_max = _pd
                self._changes_since += len(changes)
                # (매 루프 'pushed N changes' INFO 로그 제거 — 동기 파일쓰기 부하 감소. 30초 요약으로 대체)

                # 30초마다 상태 출력 + 루프 타이밍 요약
                if time.time() - self._last_status_ts >= 30:
                    self._print_status()
                    if _lp_n:
                        log.info(f"[timing] loop avg {_lp_sum/_lp_n:.3f}s max {_lp_max:.2f}s (n={int(_lp_n)}) | "
                                 f"com avg {_com_sum/max(_com_n,1):.3f}s max {_com_max:.2f}s | push max {_push_max:.3f}s")
                    _lp_n = _lp_sum = _lp_max = 0.0
                    _com_n = _com_sum = _com_max = 0.0
                    _push_max = 0.0
                    self._last_status_ts = time.time()

                if self.db_save_enabled and (time.time() - _last_db_save) >= 1.0:
                    hhmm = (datetime.datetime.now().hour, datetime.datetime.now().minute)
                    if DB_SAVE_START <= hhmm < DB_SAVE_END:
                        # 이전 저장 스레드가 끝났을 때만 새로 시작 — 겹침 금지
                        # (공유 연결 동시사용 손상 + 에러시 _db_conn=None 재연결 churn 방지)
                        if _save_thread is None or not _save_thread.is_alive():
                            _last_db_save = time.time()
                            _save_thread = threading.Thread(
                                target=self._save_to_db,
                                args=(data, time.time()),
                                daemon=True,
                            )
                            _save_thread.start()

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
                xl        = None
            except Exception as e:
                _wait = _fb.fail(f"error: {e}")
                self._read_ok = False
                prev_data = None
                ws        = None
                xl        = None

            _lp = time.time() - _loop_t0
            _lp_n += 1; _lp_sum += _lp
            if _lp > _lp_max: _lp_max = _lp

            self._wake.wait(timeout=_wait)
            self._wake.clear()
            _wait = 0.05


monitor = DashboardMonitor()


# ── 단독 실행: 스냅샷 HTML 생성 ──────────────────────────────────────────

_SPREAD_CIDX_SET = {21, 22, 24, 25}
# 굵은 세로선(오른쪽 테두리) 적용 컬럼
_VLINE_CIDX = {1, 3, 4, 6, 7, 10, 11, 13, 14, 16, 18, 19, 20, 22, 23, 25}

def _spread_style_py(sp, last_price):
    """스냅샷용 spread 셀 인라인 스타일 반환."""
    from common import get_stock_tick
    tick = get_stock_tick(last_price)
    if sp > 0:            return "background:#ffff00;color:#cc0000;font-weight:bold;"
    if sp + tick > 0:     return "color:#cc0000;font-weight:bold;"
    return ""

def generate_html(out_path=None, open_browser=True, _data=None):
    """MM 섹션(main/sum1/sum2) 스냅샷 HTML 생성.
    _data: 이미 읽어둔 데이터 dict. None이면 Excel COM에서 직접 읽음.
    """
    import pythoncom, webbrowser
    pythoncom.CoInitialize()

    if out_path is None:
        out_path = os.path.join(BASE_DIR, "ssf_snapshot.html")

    if _data is not None:
        data = _data
    else:
        _, ws = monitor._get_xl_ws()
        data  = monitor._read_full(ws)

    header      = data["header"]
    mm_sections = [s for s in data["sections"] if not s.get("raw")]
    cols        = mm_sections[0]["cols"]
    num_set     = set(mm_sections[0]["num_cidx"])
    now         = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # 헤더 (sub 포함)
    ths = ""
    for cidx, hdr, sub in cols:
        sub_html = f'<span style="display:block;font-weight:normal;font-size:9px;opacity:0.65">{sub}</span>' if sub else ""
        vline = ' style="border-right:1px solid #000"' if cidx in _VLINE_CIDX else ""
        ths += f"<th{vline}>{hdr}{sub_html}</th>"

    tbody = ""
    for si, sec in enumerate(mm_sections):
        for row, meta in zip(sec["rows"], sec["row_meta"]):
            if meta["sep"]:
                tbody += f'<tr><td colspan="{len(cols)}" style="height:5px;background:#f0f0f0"></td></tr>'
                continue
            last_price = 0
            try: last_price = float(str(row.get("2", {}).get("v", "0")).replace(",", "")) or 0
            except: pass
            if meta.get("total"):
                # 합계: 앞 2칼럼(Stock+StockName) 병합, 라벨 가운데 정렬
                label = ""
                for cc in (cols[0][0], cols[1][0]):
                    lv = row.get(str(cc), {}).get("v", "")
                    if str(lv).strip():
                        label = lv
                        break
                tb = "font-weight:bold;border-top:1px solid #000;border-bottom:1px solid #000;box-shadow:inset 0 1px 0 #000;"
                tds = f'<td colspan="2" style="{tb}text-align:center;background:#e2efda;border-right:1px solid #000;">{label}</td>'
                for cidx, *_ in cols[2:]:
                    v     = row.get(str(cidx), {"v": ""})["v"]
                    align = "center" if cidx == 10 else ("right" if cidx in num_set else "left")
                    vline = "border-right:1px solid #000;" if cidx in _VLINE_CIDX else ""
                    tds += f'<td style="{tb}{vline}text-align:{align};background:#fff;">{v}</td>'
                tbody += f"<tr>{tds}</tr>"
                continue
            tds = ""
            for cidx, *_ in cols:
                cell  = row.get(str(cidx), {"v": "", "bg": ""})
                v     = cell["v"]
                bg    = cell.get("bg", "")
                align = "center" if cidx == 10 else ("right" if cidx in num_set else "left")
                bold  = "font-weight:bold;" if meta.get("total") else ""
                topb  = "border-top:1px solid #000;border-bottom:1px solid #000;box-shadow:inset 0 1px 0 #000;" if meta.get("total") else ""
                vline = "border-right:1px solid #000;" if cidx in _VLINE_CIDX else ""
                amtw  = "width:56px;min-width:56px;max-width:56px;" if cidx in (5, 6) else ""
                if cidx in (19, 22): amtw += "min-width:50px;"
                extra = ""
                if cidx == 10 and v == "Alert":
                    extra = "background:#ffff00;color:#cc0000;font-weight:bold;"
                elif cidx in _SPREAD_CIDX_SET:
                    try: extra = _spread_style_py(float(v.replace(",", "")), last_price)
                    except: pass
                elif cidx == 3:
                    try:
                        n = float(v.replace("%", "").replace(",", ""))
                        if n > 0:   extra = "color:#ff0000;"
                        elif n < 0: extra = "color:#0000ff;"
                    except: pass
                elif cidx == 12:
                    try:
                        n = float(v.replace(",", ""))
                        extra = "color:#ff0000;" if n < 0 else "color:#000;"
                    except: pass
                elif cidx in (5, 6):
                    try:
                        if float(v.replace(",", "")) < 0: extra = "color:#ff0000;"
                    except: pass
                elif bg:
                    extra = f"background:{bg};"
                # 합계 행: "합계" 셀만 녹색, 나머지는 회색
                if meta.get("total"):
                    extra = "background:#e2efda;" if v.strip() == "합계" else "background:#D9D9D9;"
                tds += f'<td style="{bold}{topb}{vline}{amtw}text-align:{align};{extra}">{v}</td>'
            tbody += f"<tr>{tds}</tr>"
        if si < len(mm_sections) - 1:
            tbody += f'<tr><td colspan="{len(cols)}" style="height:5px;background:#f0f0f0"></td></tr>'

    # idx(raw) 표 — 라이브 ssf_mm과 동일하게 MM 표 우측에 함께 표시
    idx_sections = [s for s in data["sections"] if s.get("raw")]
    idx_body     = _idx_tables_html(idx_sections)

    html = f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="UTF-8"/>
<title>SSF MM Snapshot</title>
<style>
  body {{ margin:0; padding:8px; font-family:'Segoe UI',sans-serif; font-size:12px; }}
  .info {{ display:flex; gap:20px; padding:5px 10px; background:#eef2f6; margin-bottom:6px; font-size:11px; }}
  .info span {{ font-weight:bold; }}
  .ts {{ margin-left:auto; color:#888; }}
  table {{ border-collapse:collapse; white-space:nowrap; outline:1px solid #000; outline-offset:-1px; }}
  th {{ background:#202123; color:#fff; padding:4px 7px; font-size:11px; text-align:center; border:1px solid #444; border-bottom:1px solid #000; vertical-align:bottom; }}
  td {{ padding:2px 6px; border:1px solid #e0e0e0; }}
  tr:hover td {{ background:#fffde7 !important; }}
  .idxcol {{ display:flex; flex-direction:column; }}
  .idxcol th {{ background:#DEE7ED; color:#000; border:1px solid #b6c2cc; }}
</style></head><body>
<div class="info">
  <div>BaseDate: <span>{header["base_date"]}</span></div>
  <div>Ytd: <span>{header["ytd"]}</span></div>
  <div>I/R: <span>{header["ir"]}</span></div>
  <div>Expiry1: <span>{header["exp1"]}</span></div>
  <div>Expiry2: <span>{header["exp2"]}</span></div>
  <div class="ts">Snapshot: {now}</div>
</div>
<div style="display:flex;align-items:flex-start;gap:10px">
  <table><thead><tr>{ths}</tr></thead><tbody>{tbody}</tbody></table>
  <div class="idxcol">{idx_body}</div>
</div>
</body></html>"""

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)
    log.info(f"saved → {out_path}")
    if open_browser:
        webbrowser.open("file:///" + out_path.replace("\\", "/"))


_SUBHDR_VALS = {"△Amount", "Strike", "Theo PnL", "MTM PnL"}
# 회색 배경 적용 컬럼 헤더 (IdxCode/IndexName/Fund/Udly)
_GRAY_HDRS = {"IdxCode", "IndexCode", "IndexName", "Fund", "Udly"}
# 세로줄(오른쪽 1px 검정) 적용 컬럼 헤더 (Fund/Volume/Udly)
_VLINE_HDRS = {"Fund", "Volume", "Udly"}
# 양옆(좌우) 1px 세로줄 적용 컬럼 헤더 (△Shares) — 자기+왼쪽 칼럼에 right-border
_VLINE_BOTH_HDRS = {"△Shares"}


def _idx_tables_html(sections):
    """idx(raw) 섹션들 → 표 HTML 조각(<div><table>…</table></div> 반복) 반환.
    스냅샷 공용: 단독 ssf_mm2 + ssf_mm 통합 양쪽에서 사용."""
    body = ""
    for sec in sections:
        rows = sec["rows"]
        if not rows:
            continue
        is_idx7 = sec["id"] == "idx7"
        is_idx5 = sec["id"] == "idx5"

        # 컬럼 판별 (회색 / 세로줄)
        header_vals = [c["v"] for c in rows[0]] if sec["has_header"] else (sec.get("header") or [])
        gray_ci  = {i for i, h in enumerate(header_vals) if str(h).strip() in _GRAY_HDRS}
        vline_ci = {i for i, h in enumerate(header_vals) if str(h).strip() in _VLINE_HDRS}
        for i, h in enumerate(header_vals):
            if str(h).strip() in _VLINE_BOTH_HDRS:
                vline_ci.add(i)
                if i > 0:
                    vline_ci.add(i - 1)
        # idx6(Udly 표) Delta/Gamma/Amt 오른쪽 세로줄
        if sec["id"] == "idx6":
            for i, h in enumerate(header_vals):
                if str(h).strip() in ("Delta", "Gamma", "Amt"):
                    vline_ci.add(i)
        if sec["id"] in ("idx2", "idxS"):
            gray_ci.add(0)
        if sec["id"] in ("idx2", "idxS", "idx7"):
            vline_ci.add(0)

        start_row = 1 if sec["has_header"] else 0
        if header_vals:
            ths = ""
            for i, h in enumerate(header_vals):
                vl = ' style="border-right:1px solid #000"' if i in vline_ci else ""
                ths += f"<th{vl}>{h}</th>"
            thead_html = f"<thead><tr>{ths}</tr></thead>"
        else:
            thead_html = ""

        tbody = ""
        for ri in range(start_row, len(rows)):
            row = rows[ri]
            is_total = bool(row) and str(row[0].get("v", "")).strip() == "합계"
            if is_total:
                # 합계: 앞 3칼럼(IdxCode·IndexName·Fund) 병합, 가운데 정렬
                span = min(3, len(row))
                merge_vline = "border-right:1px solid #000;" if (span - 1) in vline_ci else ""
                tds = f'<td colspan="{span}" style="background:#e2efda;font-weight:bold;text-align:center;box-shadow:inset 0 1px 0 #000;{merge_vline}">합계</td>'
                for ci in range(span, len(row)):
                    vl = "border-right:1px solid #000;" if ci in vline_ci else ""
                    tds += f'<td style="background:#fff;font-weight:bold;box-shadow:inset 0 1px 0 #000;{vl}">{row[ci]["v"]}</td>'
                tbody += f"<tr>{tds}</tr>"
                continue
            is_cost_row = any(str(c.get("v", "")).strip() == "Cost" for c in row)
            u0 = str(row[0].get("v", "")).strip() if row else ""
            # 가로줄: Cost 위아래 / idx6 KSQ150 위 / idx6 맨 아랫줄(합산) 위
            top_line    = is_cost_row or (sec["id"] == "idx6" and (u0 == "KSQ150" or ri == len(rows) - 1))
            bottom_line = is_cost_row or (sec["id"] == "idx3" and u0 == "K2G01P")
            _sh = []
            if top_line:    _sh.append("inset 0 1px 0 #000")
            if bottom_line: _sh.append("inset 0 -1px 0 #000")
            box_shadow = ("box-shadow:" + ",".join(_sh)) if _sh else ""
            tds = ""
            for ci, cell in enumerate(row):
                v  = cell["v"]
                bg = cell.get("bg", "")
                style = ""
                if is_idx7 and ci == 0:
                    style = "background:#DEE7ED;color:#000;font-weight:bold"
                elif is_idx5 and v in _SUBHDR_VALS:
                    _bs = "inset 0 2px 0 #000" if v in ("Theo PnL", "MTM PnL") else "inset 0 2px 0 #000,inset 0 -2px 0 #000"
                    style = "background:#DEE7ED;color:#000;font-weight:bold;text-align:center;box-shadow:" + _bs
                elif ci == 0 and v == "Alert":
                    style = "background:#ffff00;color:#cc0000;font-weight:bold;text-align:center"
                elif bg:
                    style = f"background:{bg}"
                elif ci in gray_ci and not (is_cost_row and ci < 2):
                    style = "background:#D9D9D9"
                if ci in vline_ci and not (is_cost_row and str(v).strip() == "Cost"):
                    style += (";" if style else "") + "border-right:1px solid #000"
                if box_shadow:
                    style += (";" if style else "") + box_shadow
                tds += f'<td{f" style=\"{style}\"" if style else ""}>{v}</td>'
            tbody += f"<tr>{tds}</tr>"

        body += f'<div style="margin-bottom:10px"><table>{thead_html}<tbody>{tbody}</tbody></table></div>'
    return body


def generate_html_idx(out_path=None, open_browser=True, _data=None):
    """IDX2 섹션 스냅샷 HTML 생성.
    _data: 이미 읽어둔 데이터 dict. None이면 Excel COM에서 직접 읽음.
    """
    import webbrowser
    pythoncom.CoInitialize()

    if out_path is None:
        out_path = os.path.join(BASE_DIR, "ssf_idx_snapshot.html")

    if _data is not None:
        sections = [s for s in _data["sections"] if s.get("raw")]
    else:
        _, ws    = monitor._get_xl_ws()
        bulk     = ws.Range(SSF_RANGE).Value
        sections = _read_idx2(bulk)
    now      = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    body = _idx_tables_html(sections)

    html = f"""<!DOCTYPE html>
<html lang="ko"><head><meta charset="UTF-8"/>
<title>SSF MM2 Snapshot</title>
<style>
  body {{ margin:0; padding:8px; font-family:'Segoe UI',sans-serif; font-size:12px; }}
  .ts {{ text-align:right; color:#888; font-size:11px; margin-bottom:6px; }}
  table {{ border-collapse:collapse; white-space:nowrap; outline:1px solid #000; outline-offset:-1px; }}
  th {{ background:#DEE7ED; color:#000; font-weight:bold; padding:4px 7px; font-size:11px; text-align:center; border:1px solid #b6c2cc; border-bottom:1px solid #000; }}
  td {{ padding:2px 6px; border:1px solid #e0e0e0; }}
  tr:hover td {{ background:#fffde7 !important; }}
</style></head><body>
<div class="ts">Snapshot: {now}</div>
{body}
</body></html>"""

    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)
    log.info(f"saved → {out_path}")
    if open_browser:
        webbrowser.open("file:///" + out_path.replace("\\", "/"))


if __name__ == "__main__":
    generate_html()
    generate_html_idx()
