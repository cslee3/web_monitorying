# -*- coding: utf-8 -*-
"""
export_html.py — MM파트_일별손익.xlsb → 웹용 PnL 리포트 2종 생성 (일회성)

매일 아침 한 번 실행하면 같은 워크북에서 둘 다 생성:
  1) PnL Trend    : 'Report' 탭 월별 손익/장부금액 → templates/pnl_trend.html (날짜 없음)
  2) Daily Report : 'PnL' 탭 W3:AA24 셀 스타일 덤프 → archive/PnL_Report_<날짜>.html (날짜 입력)
기준일은 'PnL' 탭 C2. 라이브 아님(serve.py와 별개 일회성).

차트는 폐쇄망용 로컬 chart.umd.js 사용 → 이 스크립트 폴더(BASE_DIR)에 chart.umd.js 를 둘 것.
실행:  python export_html.py
"""

import os
import json
import datetime
import pythoncom
import win32com.client

# ── 설정 ─────────────────────────────────────────────────────────────────────
BOOK_NAME   = "0. MM파트_일별손익.xlsb"   # 열려있는 Excel 파일명 (부분일치, '0. ' 접두어 등 무관)
SHEET_NAME  = "Report"                  # 월별 트렌드 표(주식/지수/차익/합계/장부금액 × 1~12월)가 있는 탭
DATE_SHEET  = "PnL"                     # 기준일이 있는 탭
DATE_CELL   = "C2"                      # 기준일 셀
ANCHOR      = "장부금액"                # 월별 블록의 기준 라벨(시트에서 유일)
ROW_LABELS  = ["주식파생", "지수파생", "차익거래", "합계", "장부금액"]
PNL_ROWS    = ["주식파생", "지수파생", "차익거래", "합계"]   # 손익(좌축)
NOTIONAL    = "장부금액"                # 자산(우축)
MONTHS      = 12
UNIT_LABEL  = "단위 백만원"             # PnL Trend
OUT_UNIT_LABEL = "단위 억"              # Outstanding Trend (숫자는 억 단위로 맞춰둠)
SHOW_BASEDATE = True                    # 헤더에 기준일(C2) 표기 여부

BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
OUTPUT      = os.path.join(BASE_DIR, "templates", "pnl_trend.html")
CHART_JS    = "chart.umd.js"            # BASE_DIR 에 위치, /chart.umd.js 로 서빙됨

# Daily Report (옛 보고서): PnL 시트 셀을 스타일 보존 덤프 → archive/PnL_Report_<날짜>.html
DAILY_SHEET = "PnL"
DAILY_RANGE = "W3:AA24"
ARCHIVE_DIR = os.path.join(BASE_DIR, "archive")

# Outstanding Trend: Report 탭의 장부금액·평가금액 월별 → templates/outstanding_trend.html
OUT_LABELS = ["장부금액", "평가금액"]
OUT_OUTPUT = os.path.join(BASE_DIR, "templates", "outstanding_trend.html")
# ─────────────────────────────────────────────────────────────────────────────


def _get_ws():
    """열려있는 모든 Excel 인스턴스에서 BOOK_NAME 워크북의 SHEET_NAME 시트를 찾는다.
    못 찾으면 파일을 읽기전용으로 직접 연다."""
    # 1) Running Object Table 전수 검색 (인스턴스 여러 개여도 탐색)
    try:
        rot = pythoncom.GetRunningObjectTable()
        ctx = pythoncom.CreateBindCtx(0)
        for mon in rot:
            try:
                name = mon.GetDisplayName(ctx, None)
            except Exception:
                continue
            if name and BOOK_NAME.lower() in name.lower():
                try:
                    obj = rot.GetObject(mon)
                    wb = win32com.client.Dispatch(obj)
                    return wb.Sheets(SHEET_NAME)
                except Exception:
                    continue
    except Exception:
        pass

    # 2) 활성 인스턴스의 Workbooks 검색
    try:
        xl = win32com.client.GetActiveObject("Excel.Application")
        for i in range(1, xl.Workbooks.Count + 1):
            wb = xl.Workbooks.Item(i)
            if (BOOK_NAME.lower() in wb.Name.lower()
                    or BOOK_NAME.lower() in wb.FullName.lower()):
                return wb.Sheets(SHEET_NAME)
    except Exception:
        xl = None

    # 3) 파일을 읽기전용으로 직접 열기 (BASE_DIR에서 이름 맞는 .xlsb 중 가장 최근 파일)
    import glob
    stem = os.path.splitext(BOOK_NAME)[0]
    cands = glob.glob(os.path.join(BASE_DIR, f"*{stem}*.xlsb"))
    if not cands:
        raise RuntimeError(f"열려있는 '{BOOK_NAME}'를 못 찾고, BASE_DIR에 파일도 없음")
    book_path = max(cands, key=os.path.getmtime)
    if xl is None:
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
    print(f"[export] '{BOOK_NAME}' 읽기전용으로 여는 중...")
    wb = xl.Workbooks.Open(book_path, ReadOnly=True, UpdateLinks=0)
    return wb.Sheets(SHEET_NAME)


def _num(v):
    """셀 값 → 숫자 또는 None (빈칸·대시·Excel 오류값은 None)."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if abs(v) >= 2_000_000_000:   # Excel 오류값(#N/A·#REF! 등 CVErr) 쓰레기
            return None
        n = round(float(v), 2)
        return int(n) if float(n).is_integer() else n
    s = str(v).strip().replace(",", "")
    if s in ("", "-"):
        return None
    try:
        n = round(float(s), 2)
        if abs(n) >= 2_000_000_000:
            return None
        return int(n) if float(n).is_integer() else n
    except ValueError:
        return None


def _read_basedate(ws):
    """Report 탭의 부모 워크북 → PnL 탭 기준일(C2) 문자열."""
    try:
        ds = ws.Parent.Sheets(DATE_SHEET)
        return str(ds.Range(DATE_CELL).Text).strip()
    except Exception:
        return ""


def _basedate_month(basedate):
    """기준일 문자열 → 월(1~12); 못 읽으면 None."""
    digits = "".join(ch for ch in str(basedate) if ch.isdigit())
    if len(digits) >= 6:
        try:
            m = int(digits[4:6])
            if 1 <= m <= 12:
                return m
        except ValueError:
            pass
    return None


def _cut_future(vals, m):
    """기준월(m) 이후 미래월 값을 None으로 (12개월 리스트). m 없으면 원본."""
    if not m or vals is None:
        return vals
    return [v if i < m else None for i, v in enumerate(vals)]


def _read_report_rows(ws):
    """Report 탭의 데이터 행을 시트 순서 그대로 반환(하위행 합치지 않음).
    각 행: {'label':주라벨 or '', 'sub':하위라벨 or '', 'vals':[12개월], 'ytd':연간합계}
    - 라벨 열: '장부금액' 앵커가 있는 열, 하위라벨 열: 그 다음 열
    - 월 시작 열: '1월' 헤더 열(라벨↔월 사이 하위열이 끼어도 자동 대응), 연간합계: 12월 다음 열
    예) 차익거래 행(sub=주식) + 다음 행(label='', sub=ELW) 으로 따로 보존.
    """
    used = ws.UsedRange
    vals = used.Value
    if vals is None:
        raise RuntimeError(f"'{SHEET_NAME}' 시트 UsedRange가 비어있음")
    lab_col = None
    for row in vals:
        for j, v in enumerate(row):
            if isinstance(v, str) and v.strip() == ANCHOR:
                lab_col = j; break
        if lab_col is not None:
            break
    if lab_col is None:
        raise RuntimeError(f"'{ANCHOR}' 라벨을 '{SHEET_NAME}' 시트에서 못 찾음")
    month_col = None
    for row in vals:
        for j, v in enumerate(row):
            if isinstance(v, str) and v.strip() == "1월":
                month_col = j; break
        if month_col is not None:
            break
    if month_col is None:
        month_col = lab_col + 1
    sub_col = lab_col + 1
    yc = month_col + MONTHS
    rows = []
    for row in vals:
        lab = row[lab_col] if lab_col < len(row) else None
        labs = lab.strip() if isinstance(lab, str) else ""
        sub = ""
        if sub_col < month_col:                       # 하위라벨 열이 따로 있을 때만
            sv = row[sub_col] if sub_col < len(row) else None
            sub = sv.strip() if isinstance(sv, str) else ""
        mvals = []
        for k in range(MONTHS):
            cidx = month_col + k
            mvals.append(_num(row[cidx]) if cidx < len(row) else None)
        yv = _num(row[yc]) if yc < len(row) else None
        if (labs or sub) and any(v is not None for v in mvals):
            rows.append({"label": labs, "sub": sub, "vals": mvals, "ytd": yv})
    return rows


def _extract(ws):
    """Report 탭 → (차트용 series, 표용 tableRows[하위행 분리], 기준일).
    - series: 라벨 있는 행만 {라벨:[12]} (차트는 합계·장부금액만 사용)
    - tableRows: 처음~장부금액(평가금액 제외), 차익거래의 주식/ELW 하위행 각각 보존."""
    rows = _read_report_rows(ws)
    basedate = _read_basedate(ws)
    m = _basedate_month(basedate)              # 기준월 이후(미래)는 값 잘라냄
    series = {}
    for r in rows:
        if r["label"] and r["label"] not in series:   # 중복 라벨(장부/평가금액 2벌) 중 첫 번째만
            series[r["label"]] = _cut_future(r["vals"], m)
    table_rows = []
    for r in rows:
        if r["label"] == "평가금액":
            break
        table_rows.append({"label": r["label"], "sub": r["sub"],
                           "vals": _cut_future(r["vals"], m), "ytd": r["ytd"]})
    for need in ("합계", NOTIONAL):
        if need not in series:
            print(f"[export] 경고: 차트용 '{need}' 행 없음")
    return series, table_rows, (basedate if SHOW_BASEDATE else "")


def _render(series, table_rows, basedate):
    payload = {
        "months":    [f"{m}월" for m in range(1, MONTHS + 1)],
        "notional":  NOTIONAL,
        "series":    series,
        "tableRows": table_rows,
        "basedate":  basedate,
        "unit":      UNIT_LABEL,
    }
    data_json = json.dumps(payload, ensure_ascii=False)
    return _HTML_HEAD + f"<script>window.PNL_DATA = {data_json};</script>\n" + _HTML_BODY


def _extract_outstanding(ws):
    """Report 탭 → ({장부금액, 평가금액: [12개월]}, {라벨: 연간합계}) (Outstanding Trend용)."""
    rows = _read_report_rows(ws)
    m = _basedate_month(_read_basedate(ws))    # 기준월 이후(미래)는 값 잘라냄
    data = {l: [None] * MONTHS for l in OUT_LABELS}
    ytd  = {l: None for l in OUT_LABELS}
    seen = set()
    for r in rows:
        if r["label"] in OUT_LABELS and r["label"] not in seen:   # 장부/평가금액 2벌 중 첫 번째만
            data[r["label"]] = _cut_future(r["vals"], m)
            ytd[r["label"]]  = r["ytd"]
            seen.add(r["label"])
    return data, ytd


def _read_outstanding_daily(ws):
    """Report 탭 하단 '최근 N영업일' 일별 표 → (labels[MM-DD], {장부금액:[...], 평가금액:[...]}).
    '장부금액' 라벨의 두 번째(하단) 블록: 바로 위 행=날짜 헤더, 그 아래 행=평가금액."""
    used = ws.UsedRange
    vals = used.Value
    r0, c0 = used.Row, used.Column
    LAB = 0                                        # 라벨 열(0-based)
    book_rows = [i for i, row in enumerate(vals)
                 if isinstance(row[LAB], str) and row[LAB].strip() == "장부금액"]
    if len(book_rows) < 2:                          # 일별 블록 없으면 빈값
        return [], {"장부금액": [], "평가금액": []}
    di = book_rows[1]
    hdr  = vals[di - 1]
    brow = vals[di]
    erow = vals[di + 1] if di + 1 < len(vals) else []
    labels, book, evalv = [], [], []
    for c in range(2, len(hdr)):                    # 2 = 첫 데이터 열(월표 1월과 동일 시작)
        h = hdr[c]
        if h is None or (isinstance(h, str) and not h.strip()):
            break                                   # 날짜 헤더 끝
        labels.append(str(ws.Cells(r0 + (di - 1), c0 + c).Text).strip())   # "06-03" 표시값
        book.append(_num(brow[c]) if c < len(brow) else None)
        evalv.append(_num(erow[c]) if c < len(erow) else None)
    return labels, {"장부금액": book, "평가금액": evalv}


def _render_outstanding(data, ytd, basedate):
    payload = {
        "months":   [f"{m}월" for m in range(1, MONTHS + 1)],
        "rows":     OUT_LABELS,
        "series":   {k: data[k] for k in OUT_LABELS},
        "ytd":      {k: ytd[k] for k in OUT_LABELS},
        "basedate": basedate,
        "unit":     OUT_UNIT_LABEL,
    }
    data_json = json.dumps(payload, ensure_ascii=False)
    return _HTML_HEAD + f"<script>window.OUT_DATA = {data_json};</script>\n" + _OUT_BODY


def export():
    pythoncom.CoInitialize()
    try:
        ws = _get_ws()
    except Exception as e:
        print(f"[export] Excel 연결 실패: {e}")
        return
    series, table_rows, basedate = _extract(ws)
    html = _render(series, table_rows, basedate)
    os.makedirs(os.path.dirname(OUTPUT), exist_ok=True)
    with open(OUTPUT, "w", encoding="utf-8") as f:
        f.write(html)
    if not os.path.exists(os.path.join(BASE_DIR, CHART_JS)):
        print(f"[export] 경고: {CHART_JS} 가 {BASE_DIR} 에 없음 → 차트가 안 그려집니다. "
              f"chart.umd.js(Chart.js v4 UMD)를 이 폴더에 두세요.")
    print(f"[export] 저장 완료: {OUTPUT}  (기준일 {basedate or '미상'})")

    # Outstanding Trend (장부금액·평가금액)
    try:
        odata, oytd = _extract_outstanding(ws)
        with open(OUT_OUTPUT, "w", encoding="utf-8") as f:
            f.write(_render_outstanding(odata, oytd, basedate))
        print(f"[out] 저장 완료: {OUT_OUTPUT}")
    except Exception as e:
        print(f"[out] Outstanding Trend 생성 실패: {e}")

    # P&L Statement(4지표 섹션) : PnL 탭 → Daily Report 아카이브 + 대시보드 동적 갱신
    try:
        attrib = _read_pnl_attribution(ws.Parent)
    except Exception as e:
        print(f"[stmt] PnL attribution 읽기 실패: {e}")
        attrib = None
    try:
        _export_daily_report(ws.Parent, basedate, attrib)
    except Exception as e:
        print(f"[daily] Daily Report 생성 실패: {e}")
    if attrib is not None:
        try:
            _inject_dashboard_statement(attrib)
        except Exception as e:
            print(f"[dash] P&L Statement 주입 실패: {e}")

    # 대시보드 PL Trend / Outstanding Trend 데이터도 export 결과로 동적 주입(연결)
    try:
        _day_labels, _day_series = _read_outstanding_daily(ws)   # 최근 N영업일 일별
        _inject_dashboard_data(_dashboard_pnl_payload(series, table_rows, basedate),
                               _dashboard_out_payload(_day_labels, _day_series, basedate))
    except Exception as e:
        print(f"[dash] Trend 데이터 주입 실패: {e}")


# ── Daily Report : PnL 시트 W3:AA24 셀 스타일 보존 덤프 ───────────────────────
def _xl_color(xl_color):
    """Excel COM BGR int → CSS #rrggbb."""
    try:
        c = int(xl_color)
        if c < 0:
            return ""
        r = c & 0xFF; g = (c >> 8) & 0xFF; b = (c >> 16) & 0xFF
        return f"#{r:02x}{g:02x}{b:02x}"
    except Exception:
        return ""


def _cell_style(cell):
    """cell 서식 → CSS style 문자열 (배경/글자색/볼드/정렬)."""
    styles = []
    try:
        if cell.Interior.ColorIndex != -4142:
            bg = _xl_color(cell.Interior.Color)
            if bg and bg.lower() != "#ffffff":
                styles.append(f"background:{bg}")
    except Exception:
        pass
    try:
        fg = _xl_color(cell.Font.Color)
        if fg and fg.lower() != "#000000":
            styles.append(f"color:{fg}")
    except Exception:
        pass
    try:
        if cell.Font.Bold:
            styles.append("font-weight:bold")
    except Exception:
        pass
    try:
        align_map = {-4152: "center", -4161: "right", -4131: "left"}
        align = align_map.get(cell.HorizontalAlignment, "")
        if align:
            styles.append(f"text-align:{align}")
    except Exception:
        pass
    return "; ".join(styles)


def _merge_info(cell):
    """(is_master, colspan, rowspan). 병합 슬레이브면 is_master=False."""
    try:
        if not cell.MergeCells:
            return True, 1, 1
        area = cell.MergeArea
        master = area.Cells(1, 1)
        if cell.Row == master.Row and cell.Column == master.Column:
            return True, area.Columns.Count, area.Rows.Count
        return False, 0, 0
    except Exception:
        return True, 1, 1


# ── P&L Statement (4지표 섹션) : PnL 탭 → 대시보드/아카이브 공용 ─────────────────
# PnL 탭은 "항목별 × 4지표", 대시보드는 "4지표별 × 항목"으로 전치(transpose)한 표.
PNL_GUBUN = ("시장", "괴리", "자금", "이론")
PNL_ITEMS = ("합계", "주식파생", "지수파생", "주식차익", "ELW차익")
# (대시보드 섹션명, PnL 탭 구분)
_STMT_SECTIONS = [("Book PL", "이론"), ("Market PL (After Funding Cost)", "시장순"),
                  ("Funding Cost", "자금")]
# (그룹명, [(하위명, PnL 탭 항목), ...])
_STMT_GROUPS = [("MM",  [("Stock", "주식파생"), ("Index", "지수파생")]),
                ("Arb", [("Stock", "주식차익"), ("Warrant", "ELW차익")])]
# 대시보드 P&L Statement <table> 시작 태그(고유) — 이 태그~다음 </table> 사이를 교체
_STMT_TABLE_OPEN = ("<table style=\"width:100%;border-collapse:collapse;table-layout:fixed;"
                    "font-family:'Oswald',sans-serif;font-weight:400;\">")

# P&L Statement 카드 하단 SK hynix 호가 표(정적 구조; 값은 추후 실시간 연결)
_SK_HYNIX_TABLE = """        <!-- 종목 Basis/Spread 표 (값은 실시간 연결 예정) -->
        <table style="border-collapse:collapse;margin:12px 0 2px;font-family:'Oswald',sans-serif;font-size:15px;table-layout:fixed;">
          <colgroup><col style="width:80px"><col style="width:74px"><col style="width:74px"><col style="width:74px"><col style="width:74px"></colgroup>
          <tr style="background:#dce8f4;">
            <td style="padding:4px 8px;font-size:14px;color:#1a1a1a;letter-spacing:1px;text-transform:uppercase;text-align:center;">Stock</td>
            <td style="padding:4px 8px;font-size:14px;color:#1a1a1a;letter-spacing:1px;text-transform:uppercase;text-align:center;">Basis</td>
            <td style="padding:4px 8px;font-size:14px;color:#1a1a1a;letter-spacing:1px;text-align:center;">RATIO(bp)</td>
            <td style="padding:4px 8px;font-size:14px;color:#1a1a1a;letter-spacing:1px;text-transform:uppercase;text-align:center;">Spread</td>
            <td style="padding:4px 8px;font-size:14px;color:#1a1a1a;letter-spacing:1px;text-align:center;">RATIO(bp)</td>
          </tr>
          <tr>
            <td style="padding:3px 8px;font-size:15px;color:#1a1a1a;font-weight:300;text-align:center;border-top:1px solid #c8d0dc;">SK Hynix</td>
            <td id="hy_basis"  style="padding:3px 8px;text-align:center;font-family:'Times New Roman',serif;font-size:16px;border-top:1px solid #c8d0dc;"></td>
            <td id="hy_bratio" style="padding:3px 8px;text-align:center;font-family:'Times New Roman',serif;font-size:16px;border-top:1px solid #c8d0dc;"></td>
            <td id="hy_spread" style="padding:3px 8px;text-align:center;font-family:'Times New Roman',serif;font-size:16px;border-top:1px solid #c8d0dc;"></td>
            <td id="hy_sratio" style="padding:3px 8px;text-align:center;font-family:'Times New Roman',serif;font-size:16px;border-top:1px solid #c8d0dc;"></td>
          </tr>
          <tr>
            <td style="padding:3px 8px;font-size:15px;color:#1a1a1a;font-weight:300;text-align:center;">SEC</td>
            <td id="sec_basis"  style="padding:3px 8px;text-align:center;font-family:'Times New Roman',serif;font-size:16px;"></td>
            <td id="sec_bratio" style="padding:3px 8px;text-align:center;font-family:'Times New Roman',serif;font-size:16px;"></td>
            <td id="sec_spread" style="padding:3px 8px;text-align:center;font-family:'Times New Roman',serif;font-size:16px;"></td>
            <td id="sec_sratio" style="padding:3px 8px;text-align:center;font-family:'Times New Roman',serif;font-size:16px;"></td>
          </tr>
        </table>
"""


def _read_pnl_attribution(wb):
    """PnL 탭 detail → {항목: {구분: (당일, 당월, 누적)}}.
    항목=합계/주식파생/지수파생/주식차익/ELW차익, 구분=시장/괴리/자금/이론.
    열: W=항목, X=구분, Y=당일(DTD), Z=당월(MTD), AA=누적(YTD)."""
    ws = wb.Sheets(DATE_SHEET)            # "PnL"
    vals = ws.Range("W3:AA40").Value
    data, cur = {}, None
    for row in (vals or []):
        item = str(row[0]).strip() if row[0] is not None else ""
        gubun = str(row[1]).strip() if row[1] is not None else ""
        if item:
            cur = item
        if cur in PNL_ITEMS and gubun in PNL_GUBUN:
            data.setdefault(cur, {})[gubun] = (_num(row[2]), _num(row[3]), _num(row[4]))
    # Market PL = 시장 − 자금(Funding Cost) 파생 지표
    for m in data.values():
        si = m.get("시장", (None, None, None))
        fu = m.get("자금", (None, None, None))
        m["시장순"] = tuple(
            None if (si[k] is None and fu[k] is None) else (si[k] or 0) - (fu[k] or 0)
            for k in range(3))
    return data


def _stmt_num_td(v, pad="3px 8px"):
    """숫자 셀: None/0 → '-', 음수 → '- 1,234'(빨강), 양수 → '1,234'."""
    if v is None or v == 0:
        txt, color = "-", "#1a1a1a"
    else:
        neg = v < 0
        txt = ("- " if neg else "") + f"{abs(int(round(v))):,}"
        color = "#c8000a" if neg else "#1a1a1a"
    return (f'<td style="text-align:right;padding:{pad};'
            f"font-family:'Times New Roman',serif;font-size:16px;color:{color};\">{txt}</td>")


def _pnl_statement_inner(data):
    """대시보드 P&L Statement <table> 내부(colgroup+tbody) HTML 생성."""
    SUB = "font-size:15px;color:#1a1a1a;text-transform:capitalize;font-weight:300;"
    PAR = ("text-align:center;vertical-align:middle;" + SUB
           + "border-bottom:1px solid #e8eef8;")
    out = ['<colgroup><col style="width:110px"><col style="width:80px">'
           '<col style="width:120px"><col style="width:120px"><col style="width:120px"></colgroup>',
           "<tbody>"]
    for si, (title, gubun) in enumerate(_STMT_SECTIONS):
        if si == 0:   # 첫 섹션 헤더에만 DTD/MTD/YTD 열 라벨
            hdr = ('<td colspan="2" style="padding:4px 8px;font-size:14px;color:#1a1a1a;'
                   'letter-spacing:1.5px;text-transform:uppercase;">' + title + '</td>')
            hdr += "".join('<td style="text-align:center;padding:4px 8px;font-size:14px;'
                           'color:#1a1a1a;letter-spacing:1px;">' + p + '</td>'
                           for p in ("DTD", "MTD", "YTD"))
        else:
            hdr = ('<td colspan="5" style="padding:4px 8px;font-size:14px;color:#1a1a1a;'
                   'letter-spacing:1.5px;text-transform:uppercase;">' + title + '</td>')
        out.append('<tr style="background:#dce8f4;">' + hdr + '</tr>')
        for gname, subs in _STMT_GROUPS:
            n = len(subs)
            for k, (subname, item) in enumerate(subs):
                tri = data.get(item, {}).get(gubun, (None, None, None))
                cells = ""
                if k == 0:
                    cells += '<td rowspan="' + str(n) + '" style="' + PAR + '">' + gname + '</td>'
                cells += ('<td style="text-align:center;' + SUB + 'padding:3px 6px;">'
                          + subname + '</td>') + "".join(_stmt_num_td(tri[c]) for c in range(3))
                style = ' style="border-bottom:1px solid #e8eef8;"' if k == n - 1 else ''
                out.append('<tr' + style + '>' + cells + '</tr>')
        tot = data.get("합계", {}).get(gubun, (None, None, None))
        out.append('<tr style="background:#e8e8e8;border-top:1px solid #b0c8e4;">'
                   '<td colspan="2" style="text-align:left;padding:4px 8px;font-size:14px;color:#1a1a1a;"></td>'
                   + "".join(_stmt_num_td(tot[c], pad="4px 8px") for c in range(3)) + '</tr>')
        # Funding Cost(참고 지표)는 위·아래를 이중선으로 감쌈, 그 외 섹션은 얇은 간격
        nxt = _STMT_SECTIONS[si + 1][0] if si < len(_STMT_SECTIONS) - 1 else None
        if nxt == "Funding Cost" or title == "Funding Cost":
            out.append('<tr style="height:10px;"><td colspan="5"></td></tr>')
            out.append('<tr><td colspan="5" style="height:10px;border-top:4px double #1a3a6a;"></td></tr>')
        elif si < len(_STMT_SECTIONS) - 1:
            out.append('<tr style="height:8px;"><td colspan="5"></td></tr>')
    out.append("</tbody>")
    return "\n".join(out)


def _inject_dashboard_statement(data):
    """dashboard_main.html의 P&L Statement <table> 내부를 새로 채움(재실행 가능).
    _STMT_TABLE_OPEN ~ 그 다음 </table> 사이를 교체. (종목표는 별도 정적 카드)"""
    path = os.path.join(BASE_DIR, "templates", "dashboard_main.html")
    if not os.path.exists(path):
        print("[dash] dashboard_main.html 없음 — P&L Statement 주입 생략")
        return
    with open(path, encoding="utf-8") as f:
        html = f.read()
    i = html.find(_STMT_TABLE_OPEN)
    if i < 0:
        print("[dash] P&L Statement <table> 태그를 못 찾음 — 주입 생략")
        return
    j = html.find("</table>", i)
    if j < 0:
        print("[dash] P&L Statement </table> 못 찾음 — 주입 생략")
        return
    new_block = _STMT_TABLE_OPEN + "\n" + _pnl_statement_inner(data) + "\n        </table>"
    html = html[:i] + new_block + html[j + len("</table>"):]
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)
    print("[dash] dashboard_main.html P&L Statement 갱신 완료")


# ── 대시보드 PL Trend / Outstanding Trend 데이터 주입 (Report 탭 → 영문 라벨) ──────
_DASH_PNL_LABEL = {"시장조성": "MM", "차익거래": "Arb", "합계": "합계"}
_DASH_PNL_SUB   = {"주식": "Stock", "지수": "Index", "ELW": "Warrant"}
_DASH_OUT_ROW   = {"장부금액": "Book Value", "평가금액": "Market Value"}
_ENG_MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
               "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def _dashboard_pnl_payload(series, table_rows, basedate):
    """대시보드 PL Trend용 PNL_DATA(영문 라벨). 장부금액·평가금액 행 제외, 합계 series만."""
    rows = []
    for r in table_rows:
        lab = r.get("label", "")
        sub = r.get("sub", "")
        if lab in ("장부금액", "평가금액"):
            continue
        rows.append({"label": (_DASH_PNL_LABEL.get(lab, lab) if lab else ""),
                     "sub":   (_DASH_PNL_SUB.get(sub, sub) if sub else ""),
                     "vals":  r.get("vals"), "ytd": r.get("ytd")})
    return {"months": _ENG_MONTHS, "series": {"합계": series.get("합계", [None] * MONTHS)},
            "tableRows": rows, "basedate": basedate, "unit": UNIT_LABEL}


def _dashboard_out_payload(labels, series, basedate):
    """대시보드 Outstanding(최근 N영업일 일별) OUT_DATA(영문 라벨). labels=날짜, x축."""
    return {"months": labels,      # 날짜 라벨(x축) — JS는 D.months 를 x축 라벨로 사용
            "rows":   [_DASH_OUT_ROW[k] for k in OUT_LABELS],
            "series": {_DASH_OUT_ROW[k]: series.get(k, []) for k in OUT_LABELS},
            "ytd":    {k: None for k in OUT_LABELS},
            "basedate": basedate, "unit": OUT_UNIT_LABEL}


def _inject_dashboard_data(pnl_payload, out_payload):
    """dashboard_main.html의 window.PNL_DATA / window.OUT_DATA inline JSON을 교체."""
    path = os.path.join(BASE_DIR, "templates", "dashboard_main.html")
    if not os.path.exists(path):
        print("[dash] dashboard_main.html 없음 — Trend 데이터 주입 생략")
        return
    with open(path, encoding="utf-8") as f:
        html = f.read()

    def _replace_var(html, var, payload):
        anchor = "window." + var + " = "
        i = html.find(anchor)
        if i < 0:
            print(f"[dash] {var} 앵커 못 찾음 — 주입 생략"); return html, False
        end = html.find("};", i)          # inline JSON 은 '};' 로 끝남(내부 객체는 ',' 또는 '}'로만 닫힘)
        if end < 0:
            print(f"[dash] {var} 끝 못 찾음 — 주입 생략"); return html, False
        new = anchor + json.dumps(payload, ensure_ascii=False) + ";"
        return html[:i] + new + html[end + 2:], True

    html, ok1 = _replace_var(html, "PNL_DATA", pnl_payload)
    html, ok2 = _replace_var(html, "OUT_DATA", out_payload)
    if ok1 or ok2:
        with open(path, "w", encoding="utf-8") as f:
            f.write(html)
        print("[dash] dashboard_main.html PL/Outstanding Trend 데이터 갱신 완료")


def _export_daily_report(wb, basedate, data=None):
    """PnL 탭 → 4지표 섹션 P&L Statement를 archive/PnL_Report_<날짜>.html 로 저장."""
    if data is None:
        try:
            data = _read_pnl_attribution(wb)
        except Exception as e:
            print(f"[daily] PnL 탭 읽기 실패: {e}")
            return
    # 기준일자(PnL!C2)에서 숫자만 뽑아 YYYYMMDD; 못 읽으면 오늘
    digits = "".join(ch for ch in str(basedate) if ch.isdigit())
    if len(digits) >= 8:
        ymd = digits[:8]
        date_disp = f"{ymd[:4]}-{ymd[4:6]}-{ymd[6:8]}"
    else:
        _t = datetime.date.today()
        ymd = _t.strftime("%Y%m%d"); date_disp = _t.strftime("%Y-%m-%d")
    output_name = f"PnL_Report_{ymd}.html"
    os.makedirs(ARCHIVE_DIR, exist_ok=True)
    generated_at = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    table = _STMT_TABLE_OPEN + "\n" + _pnl_statement_inner(data) + "\n</table>"
    html = (_DAILY_HTML.replace("__DATE__", date_disp)
                       .replace("__GEN__", generated_at)
                       .replace("__TABLE__", table))
    out_path = os.path.join(ARCHIVE_DIR, output_name)
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[daily] 저장 완료: {out_path}")


_DAILY_HTML = """<!DOCTYPE html>
<html lang="ko">
<head>
  <meta charset="UTF-8" />
  <title>Daily Report __DATE__</title>
  <style>
    body { font-family: 'Segoe UI', sans-serif; padding: 16px 36px; background: #fff; color:#1a1a1a; }
    .meta { color: #aaa; font-size: 13px; margin-bottom: 16px; }
    table { border-collapse: collapse; }
  </style>
</head>
<body>
  <div class="meta">__DATE__ &nbsp;|&nbsp; Generated: __GEN__</div>
__TABLE__
</body>
</html>
"""


# ── 출력 HTML 템플릿 (정적·독립 실행, 폐쇄망 로컬 Chart.js) ──────────────────────
_HTML_HEAD = """<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="UTF-8" />
<title>PnL Trend</title>
<style>
  :root{ --pos:#A32D2D; --neg:#185FA5; --ink:#1f2328; --muted:#5F5E5A; --hint:#8a8a85;
         --line:#e3e3df; --line2:#cfcfca; --bg:#fff; --emph:#f4f6f9;
         --c-stk:#378ADD; --c-idx:#EF9F27; --c-arb:#9A9892; --c-book:#0C447C; --c-sum:#E0A82E; }
  *{ box-sizing:border-box; }
  body{ font-family:'Segoe UI','Malgun Gothic',sans-serif; color:var(--ink); background:var(--bg);
        margin:0; padding:18px 28px; }
  .lgrow{ display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:10px; margin:2px 0 12px; }
  .s{ font-size:13px; color:var(--hint); }
  .lg{ display:flex; flex-wrap:wrap; gap:16px; font-size:13px; color:var(--muted); }
  .lg span{ display:inline-flex; align-items:center; gap:5px; }
  .sw{ width:10px; height:10px; border-radius:2px; display:inline-block; }
  .ln{ width:16px; height:3px; border-radius:2px; display:inline-block; }
  .chart-wrap{ position:relative; width:100%; height:480px; margin-bottom:30px; }
  table{ border-collapse:collapse; width:100%; min-width:760px; }
  thead th{ font-size:13px; font-weight:600; color:var(--muted); text-align:right; padding:9px 13px; border-bottom:1.5px solid var(--line2); }
  thead th.lab{ text-align:center; border-right:1px solid var(--line2); }
  tbody td{ font-size:15px; text-align:right; padding:9px 13px; font-variant-numeric:tabular-nums; white-space:nowrap; border-bottom:1px solid var(--line); }
  tbody tr:last-child td{ border-bottom:none; }
  tbody td.lab{ text-align:center; color:var(--muted); white-space:nowrap; font-size:13px; padding-left:5px; padding-right:5px; border-right:1px solid var(--line2); }
  tr.sum td{ border-top:1.5px solid var(--line2); border-bottom-color:var(--line2); font-weight:600; }
  tr.sum td.lab{ color:var(--ink); }
  tr.book td{ color:var(--muted); }
  .ytd{ border-left:1px solid var(--line2); font-weight:600; }
  thead th.ytd{ color:var(--ink); }
  td.lab.parent{ vertical-align:middle; color:var(--ink); border-right:none; padding-left:3px; padding-right:3px; }
  td.lab.sub{ color:var(--muted); padding-left:3px; padding-right:5px; }
</style>
</head>
<body>
"""

_HTML_BODY = """<div class="lgrow">
  <div class="lg" id="legend"></div>
  <span class="s" id="sub"></span>
</div>
<div class="chart-wrap"><canvas id="pnlChart" role="img" aria-label="월별 누적손익(좌축)과 장부금액(우축) 추세"></canvas></div>
<div id="tbl" style="overflow-x:auto;"></div>

<script src="chart.umd.js"></script>
<script>
(function(){
  var D = window.PNL_DATA || {months:[],series:{},pnlRows:[],notional:'',basedate:'',unit:''};
  var C = { '주식파생':'#378ADD','지수파생':'#EF9F27','차익거래':'#9A9892','장부금액':'#0C447C','합계':'#E0A82E' };
  var POS='#A32D2D', NEG='#185FA5', MUTED='#5F5E5A';
  function fmt(v){ return (v===null||v===undefined) ? '' : Math.round(v).toLocaleString('en-US'); }
  function col(v){ return (v===null||v===undefined||v===0) ? '#8a8a85' : (v>0?POS:NEG); }

  document.getElementById('sub').textContent =
    (D.basedate ? '기준일 '+D.basedate+' · ' : '') + (D.unit||'');

  var lg = document.getElementById('legend'); var html='';
  html += '<span><span class="ln" style="background:'+C['합계']+'"></span>누적손익 <span style="color:#8a8a85">(좌축)</span></span>';
  html += '<span style="color:#d4d4d0">│</span>';
  html += '<span><span class="sw" style="background:'+C[D.notional]+'"></span>'+D.notional+' <span style="color:#8a8a85">(우축)</span></span>';
  lg.innerHTML = html;

  var colg = '<colgroup><col style="width:70px"><col style="width:46px">' + D.months.map(function(){ return '<col>'; }).join('') + '<col style="width:84px"><col style="width:64px"></colgroup>';
  var thM = D.months.map(function(m){ return '<th>'+m+'</th>'; }).join('');
  function vcells(r){
    var pnl = (r.label!==D.notional);
    var cs = (r.vals||[]).map(function(v){
      var c = pnl ? col(v) : (v==null?'#8a8a85':MUTED);
      return '<td style="color:'+c+'">'+fmt(v)+'</td>';
    }).join('');
    var yv = (r.ytd!=null) ? r.ytd : null;
    var yc = pnl ? col(yv) : (yv==null?'#8a8a85':MUTED);
    return cs + '<td class="ytd" style="color:'+yc+'">'+fmt(yv)+'</td><td></td>';
  }
  var rows = D.tableRows || [];
  var body = '';
  for(var i=0;i<rows.length;i++){
    var r = rows[i];
    if(r.sub){                                  // 하위행 그룹(예: 차익거래 = 주식+ELW)
      var grp=[r], j=i+1;
      while(j<rows.length && !rows[j].label && rows[j].sub){ grp.push(rows[j]); j++; }
      for(var g=0; g<grp.length; g++){
        var gr=grp[g];
        var ptd = (g===0) ? '<td class="lab parent" rowspan="'+grp.length+'">'+r.label+'</td>' : '';
        body += '<tr>'+ptd+'<td class="lab sub">'+gr.sub+'</td>'+vcells(gr)+'</tr>';
      }
      i = j-1;
    } else {                                    // 단일행
      var n=r.label, isSum=(n==='합계'), isBook=(n===D.notional);
      var cls=isSum?'sum':(isBook?'book':'');
      var disp=(n==='합계')?'손익':n;
      body += '<tr class="'+cls+'"><td class="lab" colspan="2">'+disp+'</td>'+vcells(r)+'</tr>';
    }
  }
  document.getElementById('tbl').innerHTML =
    '<table style="table-layout:fixed;width:100%">'+colg+'<thead><tr><th class="lab" colspan="2"></th>'+thM+'<th class="ytd">연간합계</th><th></th></tr></thead><tbody>'+body+'</tbody></table>';

  if(typeof Chart==='undefined'){ return; }
  if(Chart.Tooltip && Chart.Tooltip.positioners){
    Chart.Tooltip.positioners.bookRight = function(items){
      if(!items.length) return false;
      var chart=this.chart, it=null;
      for(var i=0;i<items.length;i++){
        var di=items[i].datasetIndex, dsx=chart.data.datasets[di];
        if(dsx && dsx.label==='장부금액'){ it=items[i]; break; }
      }
      if(!it) it=items[0];
      var el=it.element; var w=(el && el.width)?el.width:0;
      var ymid=(el.y!=null && el.base!=null) ? (el.y+el.base)/2 : el.y;
      return { x: el.x + w/2, y: ymid };
    };
  }
  function hexA(hex,a){ var h=(hex||'#888888').replace('#',''); if(h.length===3){h=h[0]+h[0]+h[1]+h[1]+h[2]+h[2];}
    return 'rgba('+parseInt(h.substr(0,2),16)+','+parseInt(h.substr(2,2),16)+','+parseInt(h.substr(4,2),16)+','+a+')'; }
  function bar(n,axis){ return {type:'bar',label:n,data:D.series[n],backgroundColor:hexA(C[n],0.65),
                               yAxisID:axis,borderRadius:2,categoryPercentage:0.8,barPercentage:0.9,maxBarThickness:40}; }
  var ds = [];
  ds.push(bar(D.notional,'y1'));
  // 손익선 = 월별 합계의 누적합(cumsum), 데이터 없는 월(null)은 끊음
  function cumsum(arr){ var out=[], run=0; (arr||[]).forEach(function(v){ if(v==null){ out.push(null); } else { run+=v; out.push(Math.round(run*100)/100); } }); return out; }
  var cum = cumsum(D.series['합계']);
  ds.push({type:'line',label:'누적손익',data:cum,yAxisID:'y',
           borderColor:C['합계'],backgroundColor:C['합계'],borderWidth:3.75,pointRadius:2.5,tension:0.3});
  // 두 축의 0(영점) 위치를 일치시킴: min/max 비율을 동일하게 맞춤
  var _L=cum.filter(function(v){ return v!=null; }), _R=(D.series[D.notional]||[]).filter(function(v){ return v!=null; });
  var Lmax=Math.max.apply(null,[0].concat(_L))*1.08, Lmin=Math.min.apply(null,[0].concat(_L))*1.08;
  var Rmax=Math.max.apply(null,[0].concat(_R))*1.08, Rmin=Math.min.apply(null,[0].concat(_R))*1.08;
  var _lo=Lmax?Lmin/Lmax:0, _ro=Rmax?Rmin/Rmax:0;
  if(_lo<_ro){ Rmin=Rmax*_lo; } else { Lmin=Lmax*_ro; }
  var _chart = new Chart(document.getElementById('pnlChart'),{
    data:{ labels:D.months, datasets:ds },
    options:{ responsive:true, maintainAspectRatio:false,
      interaction:{ mode:'index', intersect:false },
      plugins:{ legend:{display:false},
        tooltip:{ position:'bookRight', xAlign:'left',
          callbacks:{ label:function(c){ return c.dataset.label+': '+(c.parsed.y==null?'–':Math.round(c.parsed.y).toLocaleString()); } } } },
      scales:{
        x:{ grid:{display:false}, ticks:{ color:MUTED, font:{size:12} } },
        y:{ position:'left',  min:Lmin, max:Lmax, afterFit:function(a){ a.width=88; }, title:{display:true,text:'누적손익',color:MUTED,font:{size:12}},
            grid:{ color:'rgba(0,0,0,0.07)' }, ticks:{ color:MUTED, font:{size:12}, callback:function(v){ return Math.round(v).toLocaleString(); } } },
        y1:{ position:'right', min:Rmin, max:Rmax, afterFit:function(a){ a.width=64; }, title:{display:true,text:'장부금액',color:MUTED,font:{size:12}},
            grid:{ drawOnChartArea:false }, ticks:{ color:MUTED, font:{size:12}, callback:function(v){ return Math.round(v).toLocaleString(); } } }
      } }
  });
  var YTDW = 84, LABELW = 116, SPACERW = 58;   // 연간합계 폭 / 라벨 2칸 합(70+46) / 우측여백
  function _syncMonths(){
    var cg=document.querySelector('#tbl colgroup'), tbl=document.querySelector('#tbl table'), cont=document.getElementById('tbl');
    if(!cg || cg.children.length<16 || !tbl || !cont) return;
    // 라벨은 고정, 월 12칸+연간합계를 컨테이너 가용폭에 정확히 맞춤(가로 스크롤바 방지)
    var tw=cont.clientWidth - 2;
    var monthW=Math.max(26,(tw - LABELW - YTDW - SPACERW)/12);
    for(var k=0;k<12;k++){ cg.children[2+k].style.width=monthW+'px'; }
    cg.children[14].style.width=YTDW+'px';
    cg.children[15].style.width=SPACERW+'px';
  }
  requestAnimationFrame(function(){ _syncMonths(); requestAnimationFrame(_syncMonths); });
  window.addEventListener('resize', function(){ requestAnimationFrame(_syncMonths); });
})();
</script>
</body>
</html>
"""


_OUT_BODY = """<div class="lgrow">
  <div class="lg" id="legend"></div>
  <span class="s" id="sub"></span>
</div>
<div class="chart-wrap"><canvas id="outChart" role="img" aria-label="월별 장부금액·평가금액 추세"></canvas></div>
<div id="outtbl" style="overflow-x:auto;"></div>

<script src="chart.umd.js"></script>
<script>
(function(){
  var D = window.OUT_DATA || {months:[],series:{},rows:[],basedate:'',unit:''};
  var C = { '장부금액':'#0C447C', '평가금액':'#1D9E75' };
  var MUTED='#5F5E5A';
  function fmt(v){ return (v===null||v===undefined) ? '' : Math.round(v).toLocaleString('en-US'); }

  document.getElementById('sub').textContent =
    (D.basedate ? '기준일 '+D.basedate+' · ' : '') + (D.unit||'');

  var lg = document.getElementById('legend'); var html='';
  D.rows.forEach(function(n){
    html += '<span><span class="sw" style="background:'+(C[n]||'#888')+'"></span>'+n+'</span>';
  });
  lg.innerHTML = html;

  // 평가금액의 가장 최근월(마지막 non-null) 인덱스 — AL43 실시간 갱신 대상
  var EVAL='평가금액', evalArr=D.series[EVAL]||[], latestIdx=-1;
  for(var _i=evalArr.length-1;_i>=0;_i--){ if(evalArr[_i]!=null){ latestIdx=_i; break; } }

  var colg = '<colgroup><col style="width:88px">' + D.months.map(function(){ return '<col>'; }).join('') + '<col style="width:64px"></colgroup>';
  var thM = D.months.map(function(m){ return '<th>'+m+'</th>'; }).join('');
  var body = D.rows.map(function(n){
    var arr = D.series[n] || [];
    var cells = arr.map(function(v,i){
      var idAttr = (n===EVAL && i===latestIdx) ? ' id="evalCell"' : '';
      return '<td'+idAttr+'>'+fmt(v)+'</td>';
    }).join('');
    return '<tr><td class="lab" style="color:'+(C[n]||MUTED)+';font-weight:600">'+n+'</td>'+cells+'<td></td></tr>';
  }).join('');
  document.getElementById('outtbl').innerHTML =
    '<table style="table-layout:fixed;width:100%">'+colg+'<thead><tr><th class="lab"></th>'+thM+'<th></th></tr></thead><tbody>'+body+'</tbody></table>';

  if(typeof Chart==='undefined'){ return; }
  if(Chart.Tooltip && Chart.Tooltip.positioners){
    Chart.Tooltip.positioners.rightBar = function(items){
      if(!items.length) return false;
      var it=items[0];
      for(var i=1;i<items.length;i++){ if(items[i].element.x > it.element.x) it=items[i]; }
      var el=it.element; var w=(el && el.width)?el.width:0;
      var ymid=(el.y!=null && el.base!=null) ? (el.y+el.base)/2 : el.y;
      return { x: el.x + w/2, y: ymid };
    };
  }
  var ds = D.rows.map(function(n){
    return {type:'bar',label:n,data:D.series[n],backgroundColor:C[n]||'#888',
            borderRadius:2,categoryPercentage:0.7,barPercentage:0.9,maxBarThickness:40};
  });
  var _chart = new Chart(document.getElementById('outChart'),{
    data:{ labels:D.months, datasets:ds },
    options:{ responsive:true, maintainAspectRatio:false,
      interaction:{ mode:'index', intersect:false },
      plugins:{ legend:{display:false},
        tooltip:{ position:'rightBar', xAlign:'left',
          callbacks:{ label:function(c){ return c.dataset.label+': '+(c.parsed.y==null?'–':Math.round(c.parsed.y).toLocaleString()); } } } },
      scales:{
        x:{ grid:{display:false}, ticks:{ color:MUTED, font:{size:12} } },
        y:{ position:'left', afterFit:function(a){ a.width=88; }, grid:{ color:'rgba(0,0,0,0.07)' },
            ticks:{ color:MUTED, font:{size:12}, callback:function(v){ return Math.round(v).toLocaleString(); } } }
      } }
  });

  // ── AL43(최근월 평가금액) — SSF MM 스트림에 얹어 실시간 갱신 ──
  var _lastEval;
  function applyEval(v){
    if(v===null || v===undefined || latestIdx<0 || v===_lastEval) return;
    _lastEval = v;
    var di = D.rows.indexOf(EVAL);
    if(di>=0 && _chart.data.datasets[di]){ _chart.data.datasets[di].data[latestIdx] = v; _chart.update('none'); }
    var cell = document.getElementById('evalCell');
    if(cell) cell.textContent = fmt(v);
  }
  fetch('/api/dashboard').then(function(r){ return r.ok?r.json():null; })
    .then(function(d){ if(d && d.header) applyEval(d.header.eval_latest); }).catch(function(){});
  try{
    var _es = new EventSource('/api/stream');
    _es.onmessage = function(e){ try{ var d=JSON.parse(e.data); if(d && d.header) applyEval(d.header.eval_latest); }catch(_e){} };
  }catch(_e){}

  function _syncMonths(){
    var ca=_chart.chartArea, cg=document.querySelector('#outtbl colgroup'), tbl=document.querySelector('#outtbl table');
    if(!ca || !cg || !cg.children.length || !tbl) return;
    var tw=tbl.getBoundingClientRect().width;
    cg.children[0].style.width = Math.round(ca.left)+'px';
    cg.children[cg.children.length-1].style.width = Math.max(0, Math.round(tw-ca.right))+'px';
  }
  requestAnimationFrame(function(){ _syncMonths(); requestAnimationFrame(_syncMonths); });
  window.addEventListener('resize', function(){ requestAnimationFrame(_syncMonths); });
})();
</script>
</body>
</html>
"""


if __name__ == "__main__":
    export()
