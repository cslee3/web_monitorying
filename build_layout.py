# -*- coding: utf-8 -*-
"""
build_layout.py — 엑셀에서 화면 '틀'을 떠서 JSON 으로 저장한다.

왜 나눠 두는가 (실측 근거)
    값 일괄 읽기      1 ms      ← 0.05초 루프가 매번 하는 일
    셀별 서식 읽기    11~30 초   ← 1만 배 이상 (엑셀이 바쁘면 더)
  둘을 같은 주기로 돌릴 수 없다. 그래서
    · **틀**(헤더·병합·색·자릿수·정렬)은 이 스크립트로 **이벤트성 1회** 추출 → JSON
    · **값**은 지금처럼 리더가 0.05초마다 일괄로 읽어 틀에 채운다
  한 번 만든 틀은 다시 만들기 전까지 그대로 쓴다(서버를 재시작해도 유지).

화면은 **구역(pane) 여러 개**로 이뤄진다. 나란히 놓을 수도(row) 위아래로
쌓을 수도(column) 있다. 값은 리더가 읽는 origin 기준 그리드에서 잘라 쓰므로,
구역이 늘어도 COM 읽기는 그대로 1회다.

화면마다 프리셋이 있다(PRESETS). 첫 인자로 고른다.
    ssf = DashBoard        B5:AC45 | AG5:AM45        (나란히)
    sso = Option_DashBoard B2:M10  / B12:X*          (위아래, 행 자동)
  행 번호는 common.py 의 범위 변수(SSF_* / SSO_*)에서 온다 — 종목이 늘면 거기만 고친다.

실행:
    python build_layout.py                                 # ssf (기본)
    python build_layout.py sso
    python build_layout.py sso --show
    python build_layout.py --help                          # 옵션 설명

범위를 바꾸려면 아래 **'뜰 범위' 변수**만 고친다 (PRESETS 바로 위).
  화면은 구역 2개로 이뤄지고, 구역마다 **첫 칸 / 끝 칸** 두 개를 적는다.
    ssf : main(개별종목 표) | idx(지수 표)
    sso : master(마스터 표) / detail(종목 덩어리)

엑셀 서식을 바꿨을 때만 다시 돌리면 된다.
"""

import os
import re
import sys
import json
import time
import datetime

import pythoncom
import pywintypes
import win32com.client

from common import BASE_DIR, BOOK_NAME, EXCEL_LOCK, _is_xl_error
from common import SSF_MAIN_ROWS, SSF_LAST_ROW, SSO_MASTER_LAST_ROW, SSO_DETAIL_FIRST_ROW

_COM_BUSY = {-2147418111, -2147417846}

# ══ 뜰 범위 — 구역마다 **첫 칸 / 끝 칸** 두 개만 적는다 ════════════════════
#  화면은 구역 2개로 이뤄진다:
#     ssf → main(개별종목 표) | idx(오른쪽 지수 표)
#     sso → master(마스터 표) / detail(종목 덩어리)
#  기본값은 common.py 의 범위 변수에서 온다(리더가 읽는 범위와 어긋나지 않게).
#  다르게 뜨려면 칸 주소를 직접 적으면 된다.  예) SSF_MAIN_END = "AC46"
#  **끝 칸의 행을 '*' 로 두면 값이 있는 행까지 자동**으로 잡는다. 예) "X*"
#  고친 뒤: 콘솔에서 t(모니터 정지) → y(틀 다시 뜨기) → t(재개).
SSF_MAIN_START,   SSF_MAIN_END   = f"B{SSF_MAIN_ROWS[0]}",  f"AC{SSF_LAST_ROW}"
SSF_IDX_START,    SSF_IDX_END    = f"AG{SSF_MAIN_ROWS[0]}", f"AM{SSF_LAST_ROW}"
SSO_MASTER_START, SSO_MASTER_END = "B2",                    f"M{SSO_MASTER_LAST_ROW}"
SSO_DETAIL_START, SSO_DETAIL_END = f"B{SSO_DETAIL_FIRST_ROW}", "X*"


# ── 화면 프리셋 ─────────────────────────────────────────────────────────
#  origin = 리더가 통째로 읽는 그리드의 좌상단. 각 구역은 이 안의 부분집합이라
#           값은 이 그리드에서 잘라 쓴다 — 구역이 늘어도 COM 읽기는 그대로 1회.
#  dir    = 구역 배치. row=왼쪽부터 나란히, column=위에서 아래로 쌓기
PRESETS = {
    "ssf": {
        "sheet":  "DashBoard",
        "origin": "B2",
        "out":    "layout_ssf.json",
        "dir":    "row",                    # 개별종목 표 | 지수 표 나란히
        "panes":  [("main", f"{SSF_MAIN_START}:{SSF_MAIN_END}"),   # MM 개별종목 + 소계/합계
                   ("idx",  f"{SSF_IDX_START}:{SSF_IDX_END}")],    # 지수 정보
    },
    "sso": {
        "sheet":  "Option_DashBoard",
        "origin": "B2",
        "out":    "layout_sso.json",
        "dir":    "column",                 # 마스터 표 위, 종목 덩어리 아래
        # 종목 덩어리는 포지션에 따라 행 수가 바뀐다 → 끝 행을 '*' 로 자동 탐지.
        # 마스터 행 수는 **의무 종목 수**라 늘 수 있다. 늘면 이 두 줄을 같이
        # 밀어야 한다 (2026-09-01 효성중공업 추가로 M9→M10, B11→B12 이 됐다).
        # 리더(reader_sso._split_grid)는 값을 보고 찾으므로 안 고쳐도 된다.
        "panes":  [("master", f"{SSO_MASTER_START}:{SSO_MASTER_END}"),    # 상단 마스터 도표 (2행이 헤더)
                   ("detail", f"{SSO_DETAIL_START}:{SSO_DETAIL_END}")],   # 종목별(소계/선물/옵션) 덩어리
    },
}
DEFAULT_PRESET = "ssf"

DEFAULT_SHEET = PRESETS[DEFAULT_PRESET]["sheet"]
DEFAULT_OUT   = PRESETS[DEFAULT_PRESET]["out"]
GRID_ORIGIN   = PRESETS[DEFAULT_PRESET]["origin"]
DEFAULT_PANES = PRESETS[DEFAULT_PRESET]["panes"]

# 엑셀은 재계산 중이거나 사용자가 셀을 만지면 COM 호출을 거부한다
# (RPC_E_CALL_REJECTED). 틀 뜨기는 수십 초짜리라 그 사이 한 번만 못 버텨도
# 통째로 날아간다. 짧게 시작해 배로 늘리며 합계 ~25초까지 기다린다.
BUSY_RETRIES  = 12
BUSY_WAIT_SEC = 0.2
BUSY_WAIT_MAX = 3.0

# Excel 상수
_XL_NONE_COLORINDEX = -4142          # 채우기 없음
# 가로 맞춤. xlGeneral(1)만 값에 따라 달라지므로 여기 없다 — _cell_css 가 따로 표시한다.
_XL_GENERAL = 1
_ALIGN  = {-4152: "right", -4131: "left", -4108: "center",
           -4130: "justify", -4117: "justify",       # justify / distributed
           5: "left", 7: "center"}                   # fill=left, centerAcross=center
# 세로 정렬 — 셀 안에 줄바꿈이 있는 헤더(예: 'Amount\n(Mil KRW)')는
# 아래 맞춤인 경우가 많아, 이걸 안 가져오면 화면에서 위로 붙어 보인다.
_VALIGN = {-4107: "bottom", -4108: "middle", -4160: "top", -4130: "middle"}

# ── 테두리 ──────────────────────────────────────────────────────────────────
#  엑셀 표는 굵은 구분선으로 섹션을 나눈다. 이걸 안 가져오면 화면이 밋밋해진다.
#  읽기 비용 3.07 ms/셀(4방향) — 이벤트성 실행이라 감수한다.
BORDER_EDGES = ((7, "left"), (8, "top"), (9, "bottom"), (10, "right"))
_DIAG_EDGES  = ((5, "down"), (6, "up"))      # xlDiagonalDown / xlDiagonalUp

# 대각선 테두리는 **기본으로 안 읽는다**. 네 구역 4,906칸을 전수 조사했더니
# 대각선이 **0개**인데, 없는 걸 확인하는 데만 11.5초(SSO 만 12초)를 썼다.
# 대각선을 쓰는 시트를 틀로 뜰 일이 생기면 이걸 True 로.
READ_DIAGONALS = False
_LS_NONE  = -4142                            # xlLineStyleNone
_LS_STYLE = {1: "solid", -4115: "dashed", -4118: "dotted", -4119: "double",
             4: "dashed", 5: "dashed", 13: "solid"}
# Weight: 1=가는(hairline) 2=얇은(thin) -4138=중간(medium) 4=굵은(thick)
_LS_WIDTH = {1: "1px", 2: "1px", -4138: "2px", 4: "3px"}

# 글꼴 크기는 절대 pt 가 아니라 **기준 글꼴 대비 비율**로 넣는다.
# 엑셀은 맑은 고딕 9pt, 화면은 Segoe UI 11.9px 라 pt 를 그대로 쓰면 다 깨진다.
BASE_FONT_PX = 11.9

# 기준 글꼴을 A1 에서 가져오면 안 된다. Option_DashBoard 는 A1 만 11pt 이고
# 표는 전부 9pt 라, 화면 글씨가 통째로 11.9×9/11 = 9.7px 로 쪼그라들었다.
# 그래서 **구역 안에서 제일 많이 쓰인 글꼴**을 기준으로 삼는다.
FONT_SAMPLE = 6            # 구역당 표본 격자 (6x6 = 최대 36칸)


def _survey_font(ws, panes):
    """(글꼴이름, 크기). 구역들을 성기게 훑어 최빈값을 고른다."""
    from collections import Counter
    names, sizes = Counter(), Counter()
    for _, rng in panes:
        r1, c1, r2, c2 = _split_addr(rng)
        if r2 == 0:                            # 'B11:X*' — 아직 안 정해진 범위
            r2 = r1
        rstep = max(1, (r2 - r1 + 1) // FONT_SAMPLE)
        cstep = max(1, (c2 - c1 + 1) // FONT_SAMPLE)
        for r in range(r1, r2 + 1, rstep):
            for c in range(c1, c2 + 1, cstep):
                try:
                    f = _rty(lambda r=r, c=c: ws.Cells(r, c).Font)
                    names[str(_rty(lambda: f.Name))] += 1
                    sizes[float(_rty(lambda: f.Size))] += 1
                except Exception:              # noqa: BLE001
                    pass
    name = names.most_common(1)[0][0] if names else ""
    size = sizes.most_common(1)[0][0] if sizes else 9.0
    return name, size


def _pt2px(pt):
    """엑셀 pt(1/72인치) → 화면 px(1/96인치)"""
    try:
        return round(float(pt) * 96.0 / 72.0, 1)
    except Exception:                          # noqa: BLE001
        return None


# 눈금선 — 테두리가 **없는** 자리에 엑셀이 깔아두는 회색 격자.
#  엑셀 기본은 '자동'(xlAutomatic)이고 실제 색은 테마가 정하므로 COM 이 0 을
#  돌려준다. 그 경우 엑셀이 실제로 그리는 색을 쓴다.
_XL_AUTOMATIC   = -4105
GRIDLINE_AUTO   = "#d0d7de"


def _gridline(wb, xl):
    """(보임 여부, CSS 색). 창이 없으면 보임/기본색으로 친다."""
    win = None
    try:
        if int(_rty(lambda: wb.Windows.Count)) > 0:
            win = _rty(lambda: wb.Windows.Item(1))
    except Exception:                          # noqa: BLE001
        pass
    if win is None:
        try:
            win = _rty(lambda: xl.ActiveWindow)
        except Exception:                      # noqa: BLE001
            return True, GRIDLINE_AUTO
    try:
        show = bool(_rty(lambda: win.DisplayGridlines))
    except Exception:                          # noqa: BLE001
        show = True
    try:
        if int(_rty(lambda: win.GridlineColorIndex)) == _XL_AUTOMATIC:
            return show, GRIDLINE_AUTO
        return show, (_color(_rty(lambda: win.GridlineColor)) or GRIDLINE_AUTO)
    except Exception:                          # noqa: BLE001
        return show, GRIDLINE_AUTO


def _rty(fn):
    wait = BUSY_WAIT_SEC
    for i in range(BUSY_RETRIES):
        try:
            return fn()
        except pywintypes.com_error as e:
            if (e.args[0] if e.args else 0) not in _COM_BUSY or i == BUSY_RETRIES - 1:
                raise
            time.sleep(wait)
            wait = min(wait * 2, BUSY_WAIT_MAX)


def _get_sheet(sheet):
    try:
        xl = _rty(lambda: win32com.client.GetActiveObject("Excel.Application"))
    except pywintypes.com_error as e:
        if (e.args[0] if e.args else 0) == -2147221021:
            raise RuntimeError("Excel 이 실행되어 있지 않습니다") from None
        raise
    for i in range(1, _rty(lambda: xl.Workbooks.Count) + 1):
        wb = _rty(lambda i=i: xl.Workbooks.Item(i))
        if BOOK_NAME.lower() in str(_rty(lambda: wb.Name)).lower():
            return _rty(lambda: wb.Sheets(sheet)), wb, xl
    raise RuntimeError(f"'{BOOK_NAME}' 이(가) Excel 에 열려있지 않습니다")


def _col_num(letters):
    """'B' → 2, 'AL' → 38"""
    n = 0
    for ch in letters.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def _split_addr(addr):
    """'B5:AB44' → (row1, col1, row2, col2) 1-based.
    끝 행이 '*' 면 0 을 돌려준다 — _resolve_range 가 실제 행 수를 채운다."""
    import re as _re
    m = _re.match(r"^\$?([A-Za-z]+)\$?(\d+):\$?([A-Za-z]+)\$?(\d+|\*)$", addr.strip())
    if not m:
        raise ValueError(f"범위 형식이 이상합니다: {addr!r}")
    r2 = m.group(4)
    return (int(m.group(2)), _col_num(m.group(1)),
            (0 if r2 == "*" else int(r2)), _col_num(m.group(3)))


# 종목 덩어리처럼 **행 수가 유동적인** 구역이 있다. SSO 는 포지션에 따라 옵션
# 행이 늘고 준다. 범위를 크게 잡으면 빈 행까지 훑느라 틀 뜨기가 몇 배로 길어지고,
# 작게 잡으면 잘린다. 그래서 'B11:X*' 로 두면 여기서 실제 끝 행을 찾는다.
AUTO_MAX_ROW = 1000        # 안전 상한 — 이보다 아래는 안 본다
AUTO_MARGIN  = 3           # 여유 행 (장중에 한두 줄 늘어도 안 잘리게)


def _resolve_range(ws, rng, verbose=False):
    """'B11:X*' → 'B11:X58'. 별표가 없으면 그대로 돌려준다."""
    if "*" not in rng:
        return rng
    r1, c1, _, c2 = _split_addr(rng)
    probe = ws.Range(ws.Cells(r1, c1), ws.Cells(AUTO_MAX_ROW, c2))
    vals = _rty(lambda: probe.Value)
    last = 0
    for i, row in enumerate(vals):
        if any(v is not None and str(v).strip() != "" for v in row):
            last = i + 1
    r2 = min(AUTO_MAX_ROW, r1 + max(last, 1) - 1 + AUTO_MARGIN)
    out = f"{_col_letters(c1)}{r1}:{_col_letters(c2)}{r2}"
    if verbose:
        print(f"   범위 자동: {rng} → {out} (값 있는 마지막 행 {r1 + last - 1})")
    return out


def _col_letters(n):
    """2 → 'B', 38 → 'AL'"""
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def _color(v):
    """Excel COM BGR int → CSS #rrggbb."""
    try:
        c = int(v)
        if c < 0:
            return ""
        r = c & 0xFF
        g = (c >> 8) & 0xFF
        b = (c >> 16) & 0xFF
        return f"#{r:02x}{g:02x}{b:02x}"
    except Exception:                          # noqa: BLE001
        return ""


# ── 조건부 서식 ─────────────────────────────────────────────────────────────
#  화면의 빨강/파랑 그라디언트·노란 강조는 **조건부 서식**이라 정적 서식과 다르다.
#    · cell.Interior.Color        → 정적 채우기만. 조건부 색은 안 잡힌다(#ffffff).
#    · cell.DisplayFormat.…       → 실제 칠해진 색이 나오지만 1.0 ms/셀(1548셀=1.5초)
#      게다가 **값이 바뀌면 색도 바뀌므로** 한 번 뜬 틀에 박아둘 수 없다.
#  그래서 색 자체가 아니라 **규칙**을 떠 둔다. 색은 화면이 값으로 계산한다.
_FC_COLORSCALE = 3     # xlColorScale
_FC_CELLVALUE  = 1     # xlCellValue
_FC_EXPRESSION = 2     # xlExpression
_FC_DATABAR    = 4     # xlDatabar

# ColorScaleCriteria.Type
_CS_MIN, _CS_MAX, _CS_NUM, _CS_PCT, _CS_FORMULA, _CS_PERCENTILE = 1, 2, 0, 3, 4, 5

# xlFormatConditionOperator
_FC_OP = {1: "between", 2: "notBetween", 3: "equal", 4: "notEqual",
          5: "greater", 6: "less", 7: "greaterEqual", 8: "lessEqual"}


def _read_conditions(ws, r1, c1, r2, c2, verbose=False):
    """구역 범위에 걸린 조건부 서식 규칙을 뽑는다. 좌표는 구역 기준 0-based 로 환산."""
    out = []
    try:
        area = _rty(lambda: ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)))
        fcs = _rty(lambda: area.FormatConditions)
        n = int(_rty(lambda: fcs.Count))
    except Exception:                          # noqa: BLE001
        return out
    for i in range(1, n + 1):
        try:
            f = _rty(lambda i=i: fcs.Item(i))
            t = int(_rty(lambda: f.Type))
        except Exception:                      # noqa: BLE001
            continue
        rule = {"type": t}
        try:                                    # 적용 범위 → 구역 기준 사각형들
            ap = _rty(lambda: f.AppliesTo)
            boxes = []
            for k in range(1, int(_rty(lambda: ap.Areas.Count)) + 1):
                a = _rty(lambda k=k: ap.Areas.Item(k))
                ar1 = int(_rty(lambda: a.Row)); ac1 = int(_rty(lambda: a.Column))
                ar2 = ar1 + int(_rty(lambda: a.Rows.Count)) - 1
                ac2 = ac1 + int(_rty(lambda: a.Columns.Count)) - 1
                boxes.append([ar1 - r1, ac1 - c1, ar2 - r1, ac2 - c1])
            rule["areas"] = boxes
        except Exception:                      # noqa: BLE001
            rule["areas"] = [[0, 0, r2 - r1, c2 - c1]]

        if t == _FC_COLORSCALE:
            try:
                cc = _rty(lambda: f.ColorScaleCriteria)
                stops = []
                for k in range(1, int(_rty(lambda: cc.Count)) + 1):
                    c = _rty(lambda k=k: cc.Item(k))
                    try:
                        val = _rty(lambda: c.Value)
                    except Exception:          # noqa: BLE001
                        val = None
                    stops.append({"t": int(_rty(lambda: c.Type)),
                                  "v": (float(val) if isinstance(val, (int, float)) else val),
                                  "c": _color(_rty(lambda: c.FormatColor.Color))})
                rule["stops"] = stops
            except Exception:                  # noqa: BLE001
                continue
        elif t in (_FC_CELLVALUE, _FC_EXPRESSION):
            try:
                if t == _FC_CELLVALUE:
                    rule["op"] = _FC_OP.get(int(_rty(lambda: f.Operator)), "")
                for key, attr in (("f1", "Formula1"), ("f2", "Formula2")):
                    try:
                        v = _rty(lambda attr=attr: getattr(f, attr))
                        if v not in (None, ""):
                            rule[key] = str(v)
                    except Exception:          # noqa: BLE001
                        pass
                css = []
                try:
                    # 채우기를 **안 건드리는** 규칙인지 먼저 본다. 글자색만 바꾸는
                    # 규칙인데도 FormatCondition.Interior.Color 는 0(=검정)을
                    # 돌려준다 — 그대로 믿으면 음수 칸이 전부 까매진다.
                    # (Range.Interior.Color 와 같은 거짓말. 2026-09-07 에 겪음)
                    if _rty(lambda: f.Interior.ColorIndex) != _XL_NONE_COLORINDEX                             and int(_rty(lambda: f.Interior.Pattern)) != _XL_NONE_COLORINDEX:
                        bg = _color(_rty(lambda: f.Interior.Color))
                        if bg:
                            css.append(f"background:{bg}")
                except Exception:              # noqa: BLE001
                    pass
                try:
                    fg = _color(_rty(lambda: f.Font.Color))
                    if fg and fg != "#000000":
                        css.append(f"color:{fg}")
                except Exception:              # noqa: BLE001
                    pass
                try:
                    if _rty(lambda: f.Font.Bold):
                        css.append("font-weight:bold")
                except Exception:              # noqa: BLE001
                    pass
                rule["css"] = "; ".join(css)
            except Exception:                  # noqa: BLE001
                continue
        else:
            rule["unsupported"] = True         # 데이터막대·아이콘셋 등은 아직 미재현
        out.append(rule)
    if verbose and out:
        kinds = {}
        for r in out:
            k = ("색조" if r["type"] == _FC_COLORSCALE else
                 "셀값" if r["type"] == _FC_CELLVALUE else
                 "수식" if r["type"] == _FC_EXPRESSION else f"기타({r['type']})")
            kinds[k] = kinds.get(k, 0) + 1
        print("   조건부서식: " + ", ".join(f"{k} {v}개" for k, v in kinds.items()))
    return out


# 구역 전체에 한 번만 물어볼 속성. 엑셀은 여러 칸에 걸친 Range 의 속성이
# 제각각이면 None 을 준다 — 값이 나오면 **모든 칸이 같다**는 뜻이라 칸마다
# 다시 물어볼 필요가 없다. 실측: 17개 중 10개가 균일했다.
#
# ※ 테두리에는 이 수를 쓰면 안 된다. Borders(InsideVertical) 은 섞여 있어도
#   None 이 아니라 '없음(-4142)' 을 돌려준다 — DashBoard!B5:AB44 는 안쪽 칸
#   27개 중 18개에 세로선이 있는데도 '없음' 이라고 답한다. 그대로 믿으면
#   세로 구분선이 전부 날아간다.
_UNI_PROPS = (
    ("int_idx",  lambda a: a.Interior.ColorIndex),
    ("int_col",  lambda a: a.Interior.Color),
    ("f_color",  lambda a: a.Font.Color),
    ("f_bold",   lambda a: a.Font.Bold),
    ("f_italic", lambda a: a.Font.Italic),
    ("f_under",  lambda a: a.Font.Underline),
    ("f_strike", lambda a: a.Font.Strikethrough),
    ("f_name",   lambda a: a.Font.Name),
    ("f_size",   lambda a: a.Font.Size),
    ("h_align",  lambda a: a.HorizontalAlignment),
    ("v_align",  lambda a: a.VerticalAlignment),
    ("wrap",     lambda a: a.WrapText),
    ("indent",   lambda a: a.IndentLevel),
    ("orient",   lambda a: a.Orientation),
    ("merged",   lambda a: a.MergeCells),
    ("numfmt",   lambda a: a.NumberFormat),
)


PROBE_SAMPLES = 3          # 구역 조회값을 대조해 볼 표본 칸 수


def _probe_pane(area, nrow, ncol, verbose=False):
    """구역 전체가 같은 값인 속성만 골라 돌려준다. 키가 없으면 칸마다 읽어야 한다.

    구역 조회값을 그냥 믿지 않고 **표본 칸과 대조**한다 (위 주석의 거짓말 때문).
    한 칸이라도 다르면 그 속성은 버리고 칸마다 읽는다."""
    cand = {}
    for key, get in _UNI_PROPS:
        try:
            v = _rty(lambda get=get: get(area))
        except Exception:                      # noqa: BLE001
            continue
        if v is not None:
            cand[key] = v
    if not cand:
        return {}

    # 표본 칸 — 처음·가운데·끝
    picks = []
    for i in range(PROBE_SAMPLES):
        r = 1 + (nrow - 1) * i // max(1, PROBE_SAMPLES - 1)
        c = 1 + (ncol - 1) * i // max(1, PROBE_SAMPLES - 1)
        picks.append((r, c))

    getters = dict(_UNI_PROPS)
    liars = set()
    for r, c in picks:
        try:
            cell = _rty(lambda r=r, c=c: area.Cells(r, c))
        except Exception:                      # noqa: BLE001
            continue
        for key in list(cand):
            if key in liars:
                continue
            try:
                cv = _rty(lambda key=key: getters[key](cell))
            except Exception:                  # noqa: BLE001
                liars.add(key)
                continue
            if cv != cand[key]:
                liars.add(key)

    uni = {k: v for k, v in cand.items() if k not in liars}
    if verbose:
        msg = (f"   구역 균일 서식 {len(uni)}/{len(_UNI_PROPS)}종 "
               f"— 이만큼은 칸마다 안 묻는다")
        if liars:
            msg += f"  (구역 조회가 틀린 항목 {len(liars)}개는 버림: "
            msg += ", ".join(sorted(liars)) + ")"
        print(msg)
    return uni


def _cell_css(cell, std_font, std_size, uni=None):
    """셀 하나의 서식을 (CSS 조각 목록, General정렬여부) 로.

    엑셀 **General 맞춤**은 고정값이 아니라 값 종류로 정해진다(숫자=오른쪽,
    문자=왼쪽). CSS 로 못 박으므로 'General 이다'만 표시하고 화면이 정하게 한다.
    이걸 버리면 숫자가 전부 왼쪽으로 붙는다."""
    css = []
    general = False
    uni = uni or {}

    def U(key, read):
        """구역 전체가 균일하면 그 값을, 아니면 이 칸에서 읽는다."""
        return uni[key] if key in uni else _rty(read)

    # ── 채우기 ──────────────────────────────────────────────────────────
    try:
        if U("int_idx", lambda: cell.Interior.ColorIndex) != _XL_NONE_COLORINDEX:
            bg = _color(U("int_col", lambda: cell.Interior.Color))
            if bg and bg.lower() != "#ffffff":
                css.append(f"background:{bg}")
    except Exception:                          # noqa: BLE001
        pass

    # ── 글꼴 ────────────────────────────────────────────────────────────
    try:
        fg = _color(U("f_color", lambda: cell.Font.Color))
        if fg and fg.lower() != "#000000":
            css.append(f"color:{fg}")
    except Exception:                          # noqa: BLE001
        pass
    try:
        if U("f_bold", lambda: cell.Font.Bold):
            css.append("font-weight:bold")
    except Exception:                          # noqa: BLE001
        pass
    try:
        if U("f_italic", lambda: cell.Font.Italic):
            css.append("font-style:italic")
    except Exception:                          # noqa: BLE001
        pass
    try:
        deco = []
        if int(U("f_under", lambda: cell.Font.Underline)) != -4142:  # xlUnderlineStyleNone
            deco.append("underline")
        if U("f_strike", lambda: cell.Font.Strikethrough):
            deco.append("line-through")
        if deco:
            css.append("text-decoration:" + " ".join(deco))
    except Exception:                          # noqa: BLE001
        pass
    try:                                        # 시트 기본과 다를 때만
        nm = str(U("f_name", lambda: cell.Font.Name) or "")
        if nm and nm != std_font:
            css.append(f"font-family:'{nm}',sans-serif")
    except Exception:                          # noqa: BLE001
        pass
    try:
        sz = float(U("f_size", lambda: cell.Font.Size) or 0)
        if sz and std_size and abs(sz - std_size) > 0.1:
            css.append(f"font-size:{round(BASE_FONT_PX * sz / std_size, 1)}px")
    except Exception:                          # noqa: BLE001
        pass

    # ── 맞춤 ────────────────────────────────────────────────────────────
    try:
        h  = int(U("h_align", lambda: cell.HorizontalAlignment))
        if h == _XL_GENERAL:
            general = True                     # 값 종류에 따라 화면이 정한다
        else:
            al = _ALIGN.get(h, "")
            if al:
                css.append(f"text-align:{al}")
    except Exception:                          # noqa: BLE001
        pass
    try:
        va = _VALIGN.get(U("v_align", lambda: cell.VerticalAlignment), "")
        if va and va != "bottom":              # 표의 기본값이 bottom 이라 생략
            css.append(f"vertical-align:{va}")
    except Exception:                          # noqa: BLE001
        pass
    try:                                        # 자동 줄바꿈 켜진 칸만 흘려 쓴다
        if U("wrap", lambda: cell.WrapText):
            css.append("white-space:pre-wrap")
    except Exception:                          # noqa: BLE001
        pass
    try:
        ind = int(U("indent", lambda: cell.IndentLevel) or 0)
        if ind:
            css.append(f"padding-left:{5 + ind * 9}px")
    except Exception:                          # noqa: BLE001
        pass
    try:                                        # 세로쓰기·기울인 헤더
        ori = int(U("orient", lambda: cell.Orientation) or 0)
        if ori in (-4166, -4170):               # xlVertical / xlDownward
            css.append("writing-mode:vertical-rl")
        elif ori == -4171:                      # xlUpward
            css.append("writing-mode:vertical-rl; transform:rotate(180deg)")
        elif ori not in (0, -4128):             # 각도(-90~90)
            css.append(f"display:inline-block; transform:rotate({-ori}deg)")
    except Exception:                          # noqa: BLE001
        pass

    # ── 테두리 ──────────────────────────────────────────────────────────
    #  기본 격자(1px #e6e6e6)를 덮어쓴다. 굵은 구분선이 표의 섹션을 나눈다.
    #  Borders 컬렉션을 매번 가져오면 0.24ms 씩 더 든다 — 칸당 한 번만.
    #  실측 3.85 → 2.78 ms/셀
    bs = _rty(lambda: cell.Borders)
    for edge, side in BORDER_EDGES:
        try:
            b  = _rty(lambda edge=edge: bs(edge))
            ls = int(_rty(lambda: b.LineStyle))
            if ls == _LS_NONE:
                continue
            style = _LS_STYLE.get(ls, "solid")
            width = _LS_WIDTH.get(int(_rty(lambda: b.Weight)), "1px")
            col   = _color(_rty(lambda: b.Color)) or "#000000"
            css.append(f"border-{side}:{width} {style} {col}")
        except Exception:                      # noqa: BLE001
            pass

    # ── 대각선 ──────────────────────────────────────────────────────────
    #  CSS 에 대각 테두리가 없어 그라디언트로 그린다. background 뒤에 와야
    #  단축 속성(background:)에 안 지워진다.
    for edge, kind in (_DIAG_EDGES if READ_DIAGONALS else ()):
        try:
            b = _rty(lambda edge=edge: bs(edge))
            if int(_rty(lambda: b.LineStyle)) == _LS_NONE:
                continue
            col = _color(_rty(lambda: b.Color)) or "#000000"
            to  = "to bottom right" if kind == "down" else "to top right"
            css.append(f"background-image:linear-gradient({to},"
                       f"transparent 49.4%,{col} 49.4%,{col} 50.6%,transparent 50.6%)")
        except Exception:                      # noqa: BLE001
            pass

    return css, general


# 엑셀 General 맞춤은 **값 종류**가 정한다 — 숫자·날짜는 오른쪽, 문자는 왼쪽,
# 오류값은 가운데. CSS 로는 표현할 수 없으니 틀을 뜨는 지금 값을 보고 확정한다.
# 이걸 버리면 숫자가 전부 왼쪽으로 붙는다.
def _general_align(v, nf):
    """'' 을 돌려주면 판단 보류 — 그 열의 다른 칸을 보고 정한다."""
    if nf and nf not in ("General", "@", "G/표준"):
        return "right"                         # 숫자 서식이 걸린 칸 = 숫자 칸
    if isinstance(v, bool):
        return "center"
    if isinstance(v, datetime.datetime):
        return "right"
    if isinstance(v, (int, float)):
        return "center" if _is_xl_error(v) else "right"
    if v is None or v == "":
        return ""                              # 비어 있으면 열 다수결에 맡긴다
    return "left"


def _fill_general(cells, nrow, ncol):
    """비어서 판단 못 한 칸을 **같은 열의 다수결**로 채운다.

    장 시작 전처럼 값이 비어 있을 때 틀을 뜨면 숫자 칸도 '' 이 된다.
    열 단위로 보면 그 열이 숫자 열인지 문자 열인지는 거의 항상 드러난다."""
    for c in range(ncol):
        votes = {}
        for r in range(nrow):
            a = cells[r][c][2]
            if a:
                votes[a] = votes.get(a, 0) + 1
        if not votes:
            continue
        win = max(votes.items(), key=lambda kv: kv[1])[0]
        for r in range(nrow):
            if cells[r][c][2] == "":
                cells[r][c][2] = win


def _build_pane(area, vals, nrow, ncol, style_id, std_font, std_size, verbose=False):
    """한 구역의 셀 서식을 훑어 [행][열] 메타 배열을 만든다.

    General 맞춤은 값을 봐야 정해지므로 **두 번에 나눠** 만든다.
      ① 셀마다 CSS 조각과 맞춤 후보를 모은다
      ② 열 다수결로 빈 칸을 채우고, 그제서야 팔레트에 넣는다"""
    with EXCEL_LOCK:
        uni = _probe_pane(area, nrow, ncol, verbose)

    grid = []
    for r in range(1, nrow + 1):
        row = []
        # 모니터를 세우고 돌리는 게 원칙이지만(serve.py 'y' 가 강제한다),
        # 켜진 채로 돌더라도 서로 호출을 밀어내지 않게 한 행씩 잡았다 놓는다.
        with EXCEL_LOCK:
            for c in range(1, ncol + 1):
                cell = _rty(lambda r=r, c=c: area.Cells(r, c))
                css, general = _cell_css(cell, std_font, std_size, uni)

                # 병합 — 슬레이브 셀은 렌더링에서 건너뛴다
                cs = rs = 1
                skip = False
                try:
                    if (uni["merged"] if "merged" in uni
                            else _rty(lambda: cell.MergeCells)):
                        ma = _rty(lambda: cell.MergeArea)
                        m  = _rty(lambda: ma.Cells(1, 1))
                        if (_rty(lambda: cell.Row) == _rty(lambda: m.Row)
                                and _rty(lambda: cell.Column) == _rty(lambda: m.Column)):
                            cs = int(_rty(lambda: ma.Columns.Count))
                            rs = int(_rty(lambda: ma.Rows.Count))
                        else:
                            skip = True
                except Exception:              # noqa: BLE001
                    pass

                item = {}
                if cs != 1:
                    item["cs"] = cs
                if rs != 1:
                    item["rs"] = rs
                if skip:
                    item["skip"] = 1
                try:
                    nf = str((uni["numfmt"] if "numfmt" in uni
                              else _rty(lambda: cell.NumberFormat)) or "")
                    if nf and nf not in ("General", "@", "G/표준"):
                        item["nf"] = nf
                except Exception:              # noqa: BLE001
                    nf = ""
                v = vals[r - 1][c - 1] if vals else None
                row.append([css, item, (_general_align(v, nf) if general else None)])
        grid.append(row)
        if verbose and r % 10 == 0:
            print(f"   .. {r}/{nrow}행")

    _fill_general(grid, nrow, ncol)

    cells = []
    for r in range(nrow):
        out = []
        for c in range(ncol):
            css, item, ga = grid[r][c]
            if ga:                              # General 이었던 칸 — 여기서 확정
                css = css + [f"text-align:{ga}"]
            item["s"] = style_id("; ".join(css))
            out.append(item)
        cells.append(out)
    return cells



def _pane_metrics(ws, r1, c1, r2, c2, verbose=False):
    """열 너비·행 높이·숨김 여부. 엑셀 비율을 그대로 화면에 옮기기 위한 값."""
    colw, colhide, rowh, rowhide = [], [], [], []
    for c in range(c1, c2 + 1):
        col = _rty(lambda c=c: ws.Columns(c))
        try:
            colhide.append(1 if _rty(lambda: col.Hidden) else 0)
        except Exception:                      # noqa: BLE001
            colhide.append(0)
        try:
            colw.append(_pt2px(_rty(lambda: col.Width)))
        except Exception:                      # noqa: BLE001
            colw.append(None)
    for r in range(r1, r2 + 1):
        row = _rty(lambda r=r: ws.Rows(r))
        try:
            rowhide.append(1 if _rty(lambda: row.Hidden) else 0)
        except Exception:                      # noqa: BLE001
            rowhide.append(0)
        try:
            rowh.append(_pt2px(_rty(lambda: row.Height)))
        except Exception:                      # noqa: BLE001
            rowh.append(None)
    if verbose:
        print(f"   너비/높이: 숨긴 열 {sum(colhide)}개, 숨긴 행 {sum(rowhide)}개")
    return colw, colhide, rowh, rowhide


def build(sheet=DEFAULT_SHEET, panes=None, out=DEFAULT_OUT,
          origin=GRID_ORIGIN, direction="row", verbose=True):
    """구역들의 틀을 떠서 JSON 하나로 저장. 저장 경로 반환.

    구역은 direction 대로 배치된다(row=나란히, column=위아래로).
    값은 리더가 읽는 origin 기준 그리드에서 잘라 쓰므로,
    각 구역의 (row_off, col_off) 를 함께 적어 둔다 — 추가 COM 읽기가 없다."""
    panes = panes if panes is not None else DEFAULT_PANES
    ws, wb, xl = _get_sheet(sheet)
    grid_show, grid_color = _gridline(wb, xl)

    o_row, o_col = _split_addr(origin + ":" + origin)[:2]
    palette, pidx = [], {}

    def style_id(css):
        if not css:
            return -1
        if css not in pidx:
            pidx[css] = len(palette)
            palette.append(css)
        return pidx[css]

    t0 = time.time()
    # '*' 범위를 먼저 확정한다 — 글꼴 표본도 이 범위 안에서 떠야 한다
    with EXCEL_LOCK:
        panes = [(nm, _resolve_range(ws, rg, verbose)) for nm, rg in panes]

    # 기준 글꼴 — 셀마다 이것과 다를 때만 글꼴/크기를 적는다.
    # A1 이 아니라 구역들의 최빈 글꼴이다 (위 _survey_font 주석 참고)
    try:
        with EXCEL_LOCK:
            std_font, std_size = _survey_font(ws, panes)
    except Exception:                          # noqa: BLE001
        std_font, std_size = "", 9.0
    if verbose:
        print(f"[layout] 기준 글꼴 {std_font} {std_size}pt (= 화면 {BASE_FONT_PX}px)")

    out_panes = []
    for name, rng in panes:
        r1, c1, r2, c2 = _split_addr(rng)
        nrow, ncol = r2 - r1 + 1, c2 - c1 + 1
        if verbose:
            print(f"[layout] {name}: {sheet}!{rng} = {nrow}행 x {ncol}열 "
                  f"({nrow*ncol}셀) 읽는 중...")
        area = _rty(lambda rng=rng: ws.Range(rng))
        # 값을 먼저 읽는다 — General 맞춤이 값 종류로 정해지기 때문
        with EXCEL_LOCK:
            vals = _rty(lambda: area.Value)
        cells = _build_pane(area, vals, nrow, ncol, style_id,
                            std_font, std_size, verbose)
        with EXCEL_LOCK:
            colw, colhide, rowh, rowhide = _pane_metrics(
                ws, r1, c1, r2, c2, verbose)
        with EXCEL_LOCK:
            conds = _read_conditions(ws, r1, c1, r2, c2, verbose)
        text = [[("" if v is None else str(v)) for v in rw] for rw in vals]
        out_panes.append({
            "name": name, "range": rng,
            "rows": nrow, "cols": ncol,
            "row_off": r1 - o_row,          # 원본 그리드에서 잘라낼 위치
            "col_off": c1 - o_col,
            "cells": cells, "text": text,
            "colw": colw, "colhide": colhide,   # 엑셀 열 너비(px)·숨김
            "rowh": rowh, "rowhide": rowhide,   # 엑셀 행 높이(px)·숨김
            "conds": conds,                 # 조건부 서식 규칙(색은 화면이 값으로 계산)
        })

    data = {
        "built_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "book":  BOOK_NAME,
        "sheet": sheet,
        "origin": origin,
        "dir": direction,        # 구역 배치 방향
        "std_font": std_font, "std_size": std_size,
        # 테두리가 없는 자리에 깔 격자. 엑셀에서 눈금선을 끄면 화면도 꺼진다.
        "gridlines": grid_show, "gridline_color": grid_color,
        "palette": palette,                  # 구역들이 공유
        "panes": out_panes,
    }
    moved = _transfer_hidden_borders(data)
    if verbose and moved:
        print(f"[layout] 숨긴 열 테두리 {moved}개를 이웃 열로 옮김")

    merged = _dedupe_hidden_run_borders(data)
    if verbose and merged:
        print(f"[layout] 숨긴 열을 사이에 둔 겹선 {merged}개를 한 줄로 합침")

    path = out if os.path.isabs(out) else os.path.join(BASE_DIR, out)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
    if verbose:
        size = os.path.getsize(path) / 1024
        print(f"[layout] 저장: {path}  ({size:.0f} KB, 구역 {len(out_panes)}개, "
              f"스타일 {len(palette)}종, {time.time()-t0:.1f}초)")
    return path



def out_for(preset):
    """프리셋 이름 → 틀 파일 이름. 모르는 이름이면 그대로 파일명으로 본다."""
    return PRESETS.get(preset, {}).get("out", preset)


def _transfer_hidden_borders(data):
    """숨긴 열의 테두리를 이웃한 보이는 열로 옮긴다 (위 주석 참고).

    화면은 숨긴 칸을 폭 0 으로 접는데, 테두리를 그대로 두면 칸마다 1px 씩
    자리를 먹어 경계가 두꺼워진다. 그렇다고 지우면 그 열에만 정의된 선이
    사라진다. 그래서 **이웃으로 넘기고** 숨긴 칸에서는 없앤다."""
    palette = data["palette"]
    pidx = {css: i for i, css in enumerate(palette)}

    def sid(css):
        if not css:
            return -1
        if css not in pidx:
            pidx[css] = len(palette)
            palette.append(css)
        return pidx[css]

    def parts(cell):
        css = palette[cell["s"]] if cell["s"] >= 0 else ""
        return [p for p in css.split("; ") if p]

    def get(ps, side):
        for p in ps:
            if p.startswith(f"border-{side}:"):
                return p
        return None

    def put(ps, side, decl):
        ps = [p for p in ps if not p.startswith(f"border-{side}:")]
        if decl:
            ps.append(re.sub(r"^border-\w+:", f"border-{side}:", decl))
        return ps

    moved = 0
    for pn in data["panes"]:
        hide = pn.get("colhide") or []
        if not any(hide):
            continue
        vis = [c for c in range(pn["cols"]) if not (c < len(hide) and hide[c])]
        for r in range(pn["rows"]):
            row = pn["cells"][r]
            for c in range(pn["cols"]):
                if not (c < len(hide) and hide[c]):
                    continue
                hp = parts(row[c])
                left, right = get(hp, "left"), get(hp, "right")
                prev = max((v for v in vis if v < c), default=None)
                nxt  = min((v for v in vis if v > c), default=None)
                if left and prev is not None:
                    pp = parts(row[prev])
                    if not get(pp, "right"):
                        row[prev]["s"] = sid("; ".join(put(pp, "right", left)))
                        moved += 1
                if right and nxt is not None:
                    np_ = parts(row[nxt])
                    if not get(np_, "left"):
                        row[nxt]["s"] = sid("; ".join(put(np_, "left", right)))
                        moved += 1
                # 숨긴 칸에서는 테두리를 없앤다 — 폭 0 으로 완전히 접히게
                hp = [p for p in hp if not p.startswith("border-")]
                row[c]["s"] = sid("; ".join(hp))
    return moved


def _dedupe_hidden_run_borders(data):
    """숨긴 열 구간을 사이에 둔 두 칸의 세로선을 **한 줄로** 합친다.

    맞닿은 칸끼리는 border-collapse 가 알아서 한 줄로 합치지만, 사이에 폭 0인
    숨긴 칸이 끼면 경계가 둘로 늘어 1px 이 2px 로 보인다(Sprd Score|MM Spread).
    앞 칸의 오른쪽 선을 남기고 뒤 칸의 왼쪽 선을 지운다 — 굵기가 다르면 굵은 쪽을 남긴다."""
    palette = data["palette"]
    pidx = {css: i for i, css in enumerate(palette)}

    def sid(css):
        if not css:
            return -1
        if css not in pidx:
            pidx[css] = len(palette)
            palette.append(css)
        return pidx[css]

    def parts(cell):
        css = palette[cell["s"]] if cell["s"] >= 0 else ""
        return [p for p in css.split("; ") if p]

    def get(ps, side):
        for p in ps:
            if p.startswith(f"border-{side}:"):
                return p
        return None

    def width(decl):
        try:
            return float(decl.split(":", 1)[1].strip().split("px")[0])
        except (IndexError, ValueError):
            return 1.0

    merged = 0
    for pn in data["panes"]:
        hide = pn.get("colhide") or []
        if not any(hide):
            continue
        hidden = lambda c: c < len(hide) and hide[c]
        # 숨긴 열 구간의 (앞 보이는 열, 뒤 보이는 열) 쌍
        pairs = []
        c = 0
        while c < pn["cols"]:
            if hidden(c):
                s = c
                while c < pn["cols"] and hidden(c):
                    c += 1
                if s - 1 >= 0 and c < pn["cols"]:
                    pairs.append((s - 1, c))
            else:
                c += 1
        for r in range(pn["rows"]):
            row = pn["cells"][r]
            for left, right in pairs:
                lp, rp = parts(row[left]), parts(row[right])
                lb, rb = get(lp, "right"), get(rp, "left")
                if not (lb and rb):
                    continue
                if width(rb) > width(lb):          # 뒤 칸 선이 더 굵으면 그쪽을 남긴다
                    row[left]["s"] = sid("; ".join(p for p in lp if p is not lb))
                else:
                    row[right]["s"] = sid("; ".join(p for p in rp if p is not rb))
                merged += 1
    return merged


def load(out=DEFAULT_OUT):
    """저장된 틀을 읽어 dict 반환. 없으면 None."""
    path = out if os.path.isabs(out) else os.path.join(BASE_DIR, out)
    if not os.path.exists(path):
        return None
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def show(out=DEFAULT_OUT):
    d = load(out)
    if not d:
        print(f"[layout] 저장된 틀이 없습니다: {out}")
        return 1
    print(f"[layout] {d['sheet']}  기준 {d['origin']}  배치 {d.get('dir', 'row')}"
          f"  만든 시각 {d['built_at']}")
    print(f"         기본글꼴 {d.get('std_font')} {d.get('std_size')}pt · "
          f"눈금선 {'켬' if d.get('gridlines') else '끔'} {d.get('gridline_color')}")
    print(f"         스타일 {len(d['palette'])}종, 구역 {len(d['panes'])}개")
    for pn in d["panes"]:
        merged = sum(1 for rw in pn["cells"] for c in rw
                     if c.get("cs", 1) > 1 or c.get("rs", 1) > 1)
        fmts = sum(1 for rw in pn["cells"] for c in rw if c.get("nf"))
        print()
        print(f"  [{pn['name']}] {pn['range']}  {pn['rows']}행 x {pn['cols']}열"
              f"  (그리드 오프셋 r{pn['row_off']} c{pn['col_off']})")
        al = {}
        for rw in pn["cells"]:
            for c in rw:
                css = d["palette"][c["s"]] if c["s"] >= 0 else ""
                k = next((x.split(":")[1] for x in css.split("; ")
                          if x.startswith("text-align")), "없음")
                al[k] = al.get(k, 0) + 1
        print(f"        병합 {merged}칸 · 표시형식 {fmts}칸")
        print("        맞춤: " + ", ".join(f"{k} {v}칸" for k, v in
                                          sorted(al.items(), key=lambda kv: -kv[1])))
        print(f"        첫 행: {[x[:12] for x in pn['text'][0][:8]]} ...")
    return 0


def main(argv):
    # 첫 인자가 프리셋 이름이면 그걸 바탕으로 시작한다 (예: build_layout.py sso)
    preset = DEFAULT_PRESET
    if argv and argv[0] in PRESETS:
        preset = argv[0]
        argv = argv[1:]
    cfg   = PRESETS[preset]
    sheet, out   = cfg["sheet"], cfg["out"]
    origin, direction = cfg["origin"], cfg["dir"]
    panes = list(cfg["panes"])
    i = 0
    while i < len(argv):
        a = argv[i]
        if a == "--sheet" and i + 1 < len(argv):
            i += 1; sheet = argv[i]
        elif a == "--panes" and i + 1 < len(argv):
            # --panes "main=B5:AC44,idx=AG5:AM44"  (이름 생략 시 p1,p2…)
            i += 1
            panes = []
            for k, item in enumerate(argv[i].split(","), 1):
                item = item.strip()
                if "=" in item:
                    nm, rg = item.split("=", 1)
                else:
                    nm, rg = f"p{k}", item
                panes.append((nm.strip(), rg.strip()))
        elif a == "--out" and i + 1 < len(argv):
            i += 1; out = argv[i]
        elif a == "--origin" and i + 1 < len(argv):
            i += 1; origin = argv[i]
        elif a == "--dir" and i + 1 < len(argv):
            i += 1; direction = argv[i]
        i += 1

    if "--show" in argv:
        return show(out)

    print(f"[layout] 프리셋 {preset} · 시트 {sheet} · 구역 " +
          ", ".join(f"{nm}={rg}" for nm, rg in panes))


    pythoncom.CoInitialize()
    try:
        build(sheet=sheet, panes=panes, out=out,
              origin=origin, direction=direction)
    except Exception as e:                     # noqa: BLE001
        print(f"[layout] 실패: {e}")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
