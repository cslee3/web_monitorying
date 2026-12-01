# -*- coding: utf-8 -*-
"""
serve.py — Flask 웹 서버 진입점

엔드포인트:
  GET /                  통합 대시보드(dashboard_main.html) 서빙
  GET /api/dashboard     SSF MM/MM2 전체 데이터 JSON (초기 로드)
  GET /api/stream        SSF MM/MM2 SSE 스트림
  GET /api/sso           SSO MM 전체 데이터 JSON (초기 로드)
  GET /api/sso/stream    SSO MM SSE 스트림
  GET /<path>            정적 파일 서빙

실행: python serve.py  (포트 8080)
"""

from flask import Flask, send_from_directory, jsonify, Response, request, abort, g
import os, sys, threading, msvcrt
from queue import Empty
import reader_ssf
import reader_sso
import logger

app = Flask(__name__)
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TMPL_DIR = os.path.join(BASE_DIR, "templates")

# ── 접근 권한 IP 목록 (2단계) ─────────────────────────────────────────────────
#  · FULL_IPS      : 전체 탭 열람 (Dashboard + SSF MM + SSO MM)
#  · DASH_ONLY_IPS : 첫 탭(Dashboard)만 열람. SSF MM·SSO MM 페이지와 SSO API 차단
#  규칙:
#   · 두 목록 다 비어있으면 전체 허용 (제한 없음)
#   · 하나라도 있으면 목록에 있는 IP만 허용, 나머지는 403
#   · 끝이 '.' 이면 대역 매칭("10.115.31." → 10.115.31.*), 그 외 정확 IP 매칭
#   · 로컬(127.0.0.1 등)은 항상 FULL (서버 자신)
#   · DASH_ONLY를 FULL보다 먼저 검사 → 제한이 우선.
#     (예: FULL에 "10.115.31." 대역이 있어도, DASH_ONLY에 "10.115.31.50"을
#      넣으면 그 IP만 첫 탭으로 제한됨)
FULL_IPS = [
    "10.115.31.99",        # 나
    "10.115.31.100",        # 나
    "10.115.31.53",        # 김우현대리
    "10.115.31.55",        # 김우현대리
    "10.115.31.105",        # 박준우과장님
    "10.115.31.102",        # 태동 과장님
    "10.115.31.106",        # 박준우 과장님
    "10.115.31.107",        # 서범석 부장님
    "10.115.31.111",        # 실장님
    "10.115.41.73",        # 기획 실장님
    "10.115.31.32",        # 본부장님
    "10.115.31.127",        # 부문장님
    "10.115.41.18"        # 그룹장님
    # "10.115.32.10",    # 예) 개별 IP 추가
]

DASH_ONLY_IPS = [
    "10.115.31.114"        # 나
    # "10.115.31.50",    # 예) Dashboard(첫 탭)만 허용할 IP
]

_LOCAL_IPS = {"127.0.0.1", "::1", "localhost"}

# DASH(첫 탭) 권한에서 차단할 경로 — SSF MM / SSO MM 탭과 SSO 데이터
_FULL_ONLY_PAGES = {"/ssf_mm.html", "/sso_mm.html", "/dividend.html"}
_FULL_ONLY_PREFIXES = ("/api/sso", "/api/dividend", "/api/ssf/raw", "/api/ssf/layout",
                       "/archive/ssf_mm", "/archive/sso_mm")   # /api/sso 가 sso/raw·layout 도 덮는다


def _ip_match(ip, entries):
    for entry in entries:
        if (entry.endswith(".") and ip.startswith(entry)) or ip == entry:
            return True
    return False


@app.before_request
def _restrict_by_ip():
    if not FULL_IPS and not DASH_ONLY_IPS:   # 두 목록 다 비어있으면 전체 허용
        g.tier = "full"
        return
    ip = request.remote_addr or ""
    if ip.startswith("::ffff:"):             # IPv4-mapped IPv6 정규화
        ip = ip[7:]
    if ip in _LOCAL_IPS:                      # 로컬은 항상 FULL
        g.tier = "full"
        return

    # DASH_ONLY 를 먼저 검사(제한 우선) → 첫 탭만 허용
    if _ip_match(ip, DASH_ONLY_IPS):
        g.tier = "dash"
        path = request.path
        if path in _FULL_ONLY_PAGES or path.startswith(_FULL_ONLY_PREFIXES):
            abort(403)
        return
    # 전체 열람
    if _ip_match(ip, FULL_IPS):
        g.tier = "full"
        return
    abort(403)                               # 어느 목록에도 없으면 차단


@app.route("/api/access")
def access_tier():
    # 프런트(대시보드)가 자신의 권한을 조회 → DASH면 SSF/SSO 탭 숨김
    return jsonify({"tier": getattr(g, "tier", "full")})


def _sse_response(monitor):
    """SSE 응답 생성 헬퍼. monitor에 클라이언트 큐를 등록하고 스트림 반환."""
    import logger as _logger_mod
    _slog = _logger_mod.get_logger("sse")
    q = monitor.add_client()
    mon_name = type(monitor).__name__

    def generate():
        _slog.info(f"{mon_name} SSE connected (total={len(monitor._clients)})")
        try:
            running = str(monitor.is_running()).lower()
            yield f"data: {{\"type\":\"connected\",\"running\":{running}}}\n\n"
            while True:
                try:
                    data = q.get(timeout=20)
                    yield f"data: {data}\n\n"
                except Empty:
                    yield ": keepalive\n\n"
        except Exception as e:
            _slog.error(f"{mon_name} SSE generator error: {e}")
        finally:
            monitor.remove_client(q)
            _slog.info(f"{mon_name} SSE disconnected (total={len(monitor._clients)})")

    return Response(
        generate(),
        mimetype="text/event-stream",
        headers={"Cache-Control": "no-cache", "X-Accel-Buffering": "no"},
    )


import re as _re
_TAB_STRIP_RE = _re.compile(
    r'[ \t]*<a class="tab"[^>]*id="tab(?:SSF|SSO|DIV)"[^>]*>.*?</a>[ \t]*\n?')


def _render_dashboard():
    """dashboard_main.html 서빙.
    DASH(첫 탭) 권한이면 SSF MM/SSO MM 탭 링크를 서버에서 제거 → 애초에 렌더 안 됨(깜빡임 없음)."""
    with open(os.path.join(TMPL_DIR, "dashboard_main.html"), encoding="utf-8") as f:
        html = f.read()
    if getattr(g, "tier", "full") == "dash":
        html = _TAB_STRIP_RE.sub("", html)
    resp = Response(html, mimetype="text/html")
    resp.headers["Cache-Control"] = "no-store"
    return resp


@app.route("/")
def index():
    # 메인 = 통합 대시보드
    return _render_dashboard()


# ── SSF MM / SSF MM2 (DashBoard 탭) ──────────────────────────────────────

@app.route("/api/dashboard")
def api_ssf_full():
    data = reader_ssf.monitor.get_full()
    if data is None:
        return jsonify({"error": "not ready"}), 503
    return jsonify(data)


@app.route("/api/stream")
def api_ssf_stream():
    return _sse_response(reader_ssf.monitor)


# ── SSF MM NEW — 엑셀에서 뜬 '틀' + 원본 값 ────────────────────────────────
#  기존 화면은 파이썬이 컬럼·서식을 정해 내려주지만, 이쪽은 반대다.
#  엑셀 서식이 곧 화면 구조이고(build_layout.py 로 뜬 layout_ssf.json),
#  리더는 가공하지 않은 원본 그리드만 준다. 틀은 다시 뜨기 전까지 그대로 쓴다.

#  SSF 와 SSO 가 같은 구조라 한 벌로 처리한다.
#  프리셋 이름(build_layout.PRESETS) → 그 화면의 리더
_FRAME_READERS = {
    "ssf": lambda: reader_ssf.monitor,
    "sso": lambda: reader_sso.monitor,
}


def _layout_mtime(preset):
    """틀 파일의 수정 시각. 90KB JSON 을 매초 파싱하지 않으려고 mtime 만 본다."""
    import build_layout
    path = os.path.join(BASE_DIR, build_layout.out_for(preset))
    try:
        return int(os.path.getmtime(path))
    except OSError:
        return 0


@app.route("/api/sso/months")
def api_sso_months():
    """월물별(Expiry1/Expiry2) Delta·Gamma·Theo PnL.

    이 표만은 원본 그리드에 없다 — 엑셀 어느 범위에도 없고, reader_sso 가
    Position 시트를 만기별로 갈라 집계한 값이다. 값 폴링(1초)보다 느리게
    받아도 되는 성질이라 /api/sso 전체 대신 이 조각만 따로 준다."""
    d = reader_sso.monitor.get_full()
    if d is None:
        return jsonify({"error": "not ready"}), 503
    return jsonify({"months": d.get("months"), "updated": d.get("updated")})


@app.route("/api/<preset>/layout")
def api_frame_layout(preset):
    if preset not in _FRAME_READERS:
        abort(404)
    import build_layout
    d = build_layout.load(build_layout.out_for(preset))
    if d is None:
        return jsonify({"error": f"틀이 없습니다. 콘솔에서 't' 로 모니터를 멈추고 "
                                 f"'y' 를 눌러 틀을 뜨세요 ({preset})"}), 404
    return jsonify(d)


@app.route("/api/<preset>/raw")
def api_frame_raw(preset):
    """가공 전 원본 그리드. 틀과 [행][열] 인덱스가 1:1 대응."""
    if preset not in _FRAME_READERS:
        abort(404)
    grid = _FRAME_READERS[preset]().get_raw_grid()
    if grid is None:
        return jsonify({"error": "not ready"}), 503
    import datetime as _dt

    def _cell(v):
        if v is None:
            return ""
        if isinstance(v, _dt.datetime):
            return v.strftime("%Y-%m-%d %H:%M:%S")
        if isinstance(v, bool):
            return str(v)
        return v                      # 숫자는 숫자 그대로 — 서식은 화면이 틀대로 적용

    return jsonify({
        "rows":    len(grid),
        "cols":    len(grid[0]) if grid else 0,
        "values":  [[_cell(v) for v in row] for row in grid],
        "updated": _dt.datetime.now().strftime("%H:%M:%S"),
        # 콘솔 'y' 로 틀을 다시 뜨면 이 값이 바뀐다 → 화면이 알아서 새 틀을 받는다
        "layout_built": _layout_mtime(preset),
    })


# ── SSO MM (Option_DashBoard 탭) ──────────────────────────────────────────

@app.route("/api/sso")
def api_sso_full():
    data = reader_sso.monitor.get_full()
    if data is None:
        return jsonify({"error": "not ready"}), 503
    return jsonify(data)


@app.route("/api/sso/stream")
def api_sso_stream():
    return _sse_response(reader_sso.monitor)


# ── 배당(Dividend) 탭 ────────────────────────────────────────────────────────
# 원본: MySQL market_making.dividend (수집은 dividend/ 워처, CSV는 dividend_kind 생성)

@app.route("/api/dividend")
def api_dividend():
    """배당공시 목록 JSON.
    쿼리: year(연도) · gubun(MM/ARB) · q(회사명·종목코드 검색) · limit(쪽당 건수) · offset(건너뛸 건수).
    반환: rows(현재 쪽) · count(현재 쪽 건수) · total(필터 전체 건수) · years."""
    year  = (request.args.get("year")  or "").strip()
    gubun = (request.args.get("gubun") or "").strip().upper()
    q     = (request.args.get("q")     or "").strip()
    try:
        limit = min(int(request.args.get("limit", 3000)), 20000)
    except ValueError:
        limit = 3000
    try:
        offset = max(int(request.args.get("offset", 0)), 0)
    except ValueError:
        offset = 0

    cols = ["disclosed_at", "corp_name", "stock_code", "market", "dividend_class", "dividend_type",
            "dps_common", "stock_div_ratio", "dividend_yield", "total_amount",
            "record_date", "board_date", "category", "source_url", "acptno"]
    where, args = [], []
    if year:
        where.append("LEFT(disclosed_at, 4) = %s"); args.append(year)
    if gubun in ("MM", "ARB"):
        where.append("category = %s"); args.append(gubun)
    if q:
        where.append("(corp_name LIKE %s OR stock_code LIKE %s)"); args += [f"%{q}%", f"%{q}%"]
    where_sql = (" WHERE " + " AND ".join(where)) if where else ""
    sql = (f"SELECT {','.join('`'+c+'`' for c in cols)} FROM dividend" + where_sql
           + " ORDER BY disclosed_at DESC, acptno DESC LIMIT %s OFFSET %s")

    try:
        import mysql.connector as _mc
        conn = _mc.connect(host="127.0.0.1", port=3306, user="root", password="",
                           database="market_making", charset="utf8mb4")
        cur = conn.cursor()
        cur.execute(f"SELECT COUNT(*) FROM dividend{where_sql}", args)   # 필터 전체 건수(쪽 계산용)
        total = cur.fetchone()[0]
        cur.execute(sql, args + [limit, offset])
        rows = [dict(zip(cols, r)) for r in cur.fetchall()]
        cur.execute("SELECT DISTINCT LEFT(disclosed_at,4) y FROM dividend ORDER BY y DESC")
        years = [r[0] for r in cur.fetchall() if r[0]]
        cur.close(); conn.close()
    except Exception as e:                                  # noqa: BLE001
        return jsonify({"error": f"DB 연결 실패: {e}"}), 503
    return jsonify({"rows": rows, "cols": cols, "years": years,
                    "count": len(rows), "total": total,
                    "limit": limit, "offset": offset})


@app.route("/api/dividend.csv")
def api_dividend_csv():
    """배당 원천 CSV 다운로드 (dividend/dividend_export.csv).
    이 CSV 가 원천데이터 — 받아서 고친 뒤 dividend/csv_to_db.py 로 DB에 반영한다."""
    div_dir = os.path.join(BASE_DIR, "dividend")
    fname   = "dividend_export.csv"
    if not os.path.exists(os.path.join(div_dir, fname)):
        return jsonify({"error": f"{fname} 없음"}), 404
    import datetime
    today = datetime.date.today().strftime("%Y%m%d")
    return send_from_directory(div_dir, fname, as_attachment=True,
                               download_name=f"dividend_export_{today}.csv")


# ── 모니터 시작/중지 ──────────────────────────────────────────────────────────

_MONITORS = {"ssf": lambda: reader_ssf.monitor, "sso": lambda: reader_sso.monitor}

@app.route("/api/monitor/<mon>", methods=["GET"])
def api_monitor_status(mon):
    m = _MONITORS.get(mon)
    if m is None:
        return jsonify({"error": "not found"}), 404
    return jsonify({"running": m().is_running()})


@app.route("/api/monitor/<mon>", methods=["POST"])
def api_monitor_toggle(mon):
    m = _MONITORS.get(mon)
    if m is None:
        return jsonify({"error": "not found"}), 404
    monitor = m()
    if monitor.is_running():
        monitor.pause()
        logger.get_logger(__name__).warning(f"{mon} monitor PAUSED")
    else:
        monitor.resume()
        logger.get_logger(__name__).warning(f"{mon} monitor RESUMED")
    return jsonify({"running": monitor.is_running()})


# ── DB 저장 토글 ─────────────────────────────────────────────────────────────

@app.route("/api/db-save", methods=["GET"])
def api_db_save_status():
    return jsonify({"db_save": reader_ssf.monitor.db_save_enabled})


@app.route("/api/db-save", methods=["POST"])
def api_db_save_toggle():
    enabled = reader_ssf.monitor.toggle_db_save()
    logger.get_logger(__name__).warning(f"db_save {'ON' if enabled else 'OFF'}")
    return jsonify({"db_save": enabled})


# ── 정적 파일 ─────────────────────────────────────────────────────────────

ARCHIVE_DIR = os.path.join(BASE_DIR, "archive")

@app.route("/api/archive/pnl/latest")
def api_pnl_latest():
    """archive/ 폴더에서 가장 최신 PnL 파일의 날짜(YYYYMMDD) 반환."""
    import re
    pattern = re.compile(r'(?i)^pnl_report_(\d{8})\.html$')
    latest = None
    try:
        for fname in os.listdir(ARCHIVE_DIR):
            m = pattern.match(fname)
            if m:
                d = m.group(1)
                if latest is None or d > latest:
                    latest = d
    except FileNotFoundError:
        pass
    return jsonify({"date": latest})


@app.route("/archive/<path:filename>")
def archive_files(filename):
    resp = send_from_directory(ARCHIVE_DIR, filename)
    resp.headers["Cache-Control"] = "no-store"
    return resp



@app.route("/<path:filename>")
def static_files(filename):
    if filename == "dashboard_main.html":          # 대시보드는 권한별 탭 렌더
        return _render_dashboard()
    if filename.endswith(".html"):
        resp = send_from_directory(TMPL_DIR, filename)
        resp.headers["Cache-Control"] = "no-store"
    else:
        resp = send_from_directory(BASE_DIR, filename)
    return resp


# ── 터미널 상태 표시 ──────────────────────────────────────────────────────

def _enable_ansi() -> bool:
    """ANSI 이스케이프 코드 지원 여부 확인 및 활성화.
    IPython 환경에서는 sys.stdout이 래퍼 객체이므로 sys.__stdout__ 기준으로 판단.
    """
    raw = sys.__stdout__
    if raw is None or not raw.isatty():
        return False
    try:
        import ctypes
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.GetStdHandle(-11)
        mode   = ctypes.c_ulong()
        if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
            kernel32.SetConsoleMode(handle, mode.value | 0x0004)
    except Exception:
        pass
    return True


# 터미널 출력은 IPython 래퍼를 우회해 원본 콘솔로 직접 씀
_COUT = sys.__stdout__ or sys.stdout

_ANSI  = _enable_ansi()
_GREEN = "\x1b[32m" if _ANSI else ""
_RED   = "\x1b[31m" if _ANSI else ""
_RESET = "\x1b[0m"  if _ANSI else ""

# 전체 visible 폭 = 54자 (prefix 4 + content 50)
_SEP     = "    " + "#" * 50
_CMD_SEP = "    " + "#" * 50
#           9           10    2   10    2   4    2   11       → 48
_CMD1    = "    #  DB  :  b=저장모드  p=핑  a=수동저장  f=덤프   #"
#           9           10    2   10    17                    → 48
_CMD2    = "    #  LOG :  l=로그모드  x=로그저장                 #"
#           9           12    2    8    2    6    2    6   1  → 48
_CMD3    = "    #  ETC :  t=모니터모드  d=스냅샷  c=화면  q=종료 #"
_CMD4    = "    #  XL  :  o=포지션복사  z=일과종료(복사+정지)    #"
_CMD5    = "    #  NEW :  y=틀 다시뜨기 SSF+SSO (t 로 정지 후)   #"
#           9         10                                       → 48
_CMD_ROW = 19  # CMD> 가 출력되는 행 번호 (1-based)

_cmd_buf      = b""
_kbd_disabled = False
_prev_status  = None


def _db_connected(ssf) -> bool:
    """네트워크 I/O 없이 모니터 스레드가 업데이트한 플래그만 읽음."""
    return getattr(ssf, '_db_ok', False)


def _live(ok):
    # visible 8자: "  LIVE  " / "  DEAD  "
    return f"{_GREEN}  LIVE  {_RESET}" if ok else f"{_RED}  DEAD  {_RESET}"

def _onoff(ok):
    # visible 8자: "   ON   " / "  OFF   "
    return f"{_GREEN}   ON   {_RESET}" if ok else f"{_RED}  OFF   {_RESET}"

def _logmode(mode):
    # visible 8자
    if mode == "VERBOSE":  return f"{_GREEN} VERB   {_RESET}"
    if mode == "QUIET":    return f"{_GREEN} QUIET  {_RESET}"
    return                        f"{_RED}  OFF   {_RESET}"


def _collect():
    ssf = reader_ssf.monitor
    sso = reader_sso.monitor
    with ssf._clients_lock:
        ssf_cli = len(ssf._clients)
    with sso._clients_lock:
        sso_cli = len(sso._clients)
    import logger as _logger_mod
    return {
        'ssf_run': ssf.is_running(),
        'ssf_xl':  getattr(ssf, '_read_ok', False),
        'sso_run': sso.is_running(),
        'sso_xl':  getattr(sso, '_read_ok', False),
        'db_save': ssf.db_save_enabled,
        'db_conn': _db_connected(ssf),
        'ssf_cli': ssf_cli,
        'sso_cli': sso_cli,
        'log_mode': _logger_mod.log_mode_name(),
    }


def _pad(text, width):
    """표시폭(한글=2칸) 기준으로 잘라내고 오른쪽 공백을 채운다.
    한글이 섞인 상태 메시지가 상태판 폭을 밀어내지 않도록."""
    import unicodedata
    def w(ch):
        return 2 if unicodedata.east_asian_width(ch) in "WF" else 1
    out, used = [], 0
    for ch in str(text or ""):
        cw = w(ch)
        if used + cw > width:
            break
        out.append(ch); used += cw
    return "".join(out) + " " * (width - used)


def _build_rows(st, t_str):
    # 각 행의 visible 폭 = 46자
    # 구조: "    #  {label:<13}#" (22) + status_8 + "#  {info:<10}  #" (16) = 46
    # ─ label 열 visible: "  " + 13chars + "#" = 16  →  prefix "    #" + 16 = 22
    # ─ status 열 visible: 8 chars (LIVE/DEAD/ON/OFF)
    # ─ info 열 visible: "#  " + 10chars + "  #" = 16
    # 합계: 22 + 8 + 16 = 46 ✓
    xl_ssf  = "Excel: OK         " if st['ssf_xl'] else "Excel:WAIT        "
    xl_sso  = "Excel: OK         " if st['sso_xl'] else "Excel:WAIT        "
    db_info = "Connected         " if st['db_conn'] else "No Conn           "
    mode = st['log_mode']   # "VERBOSE" / "QUIET" / "OFF"
    log_info = f"{mode:<18}"
    # 전체 visible 폭 = 54:
    #   label열  22chars + status열 8chars + info열 24chars = 54
    return {
        'title': f"    #  WEB MONITOR  |  {t_str}                      #",
        'ssf':   "    #  SSF Monitor   #" + _live(st['ssf_run'])  + f"#  {xl_ssf}  #",
        'sso':   "    #  SSO Monitor   #" + _live(st['sso_run'])  + f"#  {xl_sso}  #",
        'db':    "    #  DB  Save      #" + _onoff(st['db_save']) + f"#  {db_info}  #",
        'cli':   f"    #  SSE Clients   #  SSF:{st['ssf_cli']:2d}  SSO:{st['sso_cli']:2d}               #",
        'log':   "    #  Log File      #" + _logmode(mode) + f"#  {log_info}  #",
    }


def _print_status():
    global _prev_status
    import datetime
    t_str = datetime.datetime.now().strftime("%H:%M:%S")
    st  = _collect()
    row = _build_rows(st, t_str)
    out = []
    W   = out.append

    if not _ANSI:
        # ANSI 미지원 환경: cls로 화면 클리어 후 전체 재출력
        os.system('cls')
        W("\n\n")
        W(_SEP           + "\n")
        W(row['title']   + "\n")
        W(_SEP           + "\n")
        W(row['ssf']     + "\n")
        W(row['sso']     + "\n")
        W(row['db']      + "\n")
        W(row['cli']     + "\n")
        W(row['log']     + "\n")
        W(_CMD_SEP       + "\n")
        W(_CMD1          + "\n")
        W(_CMD2          + "\n")
        W(_CMD3          + "\n")
        W(_CMD4          + "\n")
        W(_CMD5          + "\n")
        W(_CMD_SEP       + "\n")
        W("\n")
        W(f"    CMD> {_cmd_buf.decode('ascii', 'ignore')}\n")
    elif _prev_status is None:
        W("\033[2J\033[H")
        W("\n")                    # line  1
        W("\n")                    # line  2
        W(_SEP           + "\n")   # line  3
        W(row['title']   + "\n")   # line  4
        W(_SEP           + "\n")   # line  5
        W(row['ssf']     + "\n")   # line  6
        W(row['sso']     + "\n")   # line  7
        W(row['db']      + "\n")   # line  8
        W(row['cli']     + "\n")   # line  9
        W(row['log']     + "\n")   # line 10
        W(_CMD_SEP       + "\n")   # line 11
        W(_CMD1          + "\n")   # line 12
        W(_CMD2          + "\n")   # line 13
        W(_CMD3          + "\n")   # line 14
        W(_CMD4          + "\n")   # line 15
        W(_CMD5          + "\n")   # line 16
        W(_CMD_SEP       + "\n")   # line 17
        W("\n")                    # line 18
        W(f"    CMD> {_cmd_buf.decode('ascii', 'ignore')}\n")   # line 19
    else:
        prev = _prev_status
        W(f"\033[4;1H{row['title']}")
        if st['ssf_run'] != prev['ssf_run'] or st['ssf_xl'] != prev['ssf_xl']:
            W(f"\033[6;1H{row['ssf']}")
        if st['sso_run'] != prev['sso_run'] or st['sso_xl'] != prev['sso_xl']:
            W(f"\033[7;1H{row['sso']}")
        if st['db_save'] != prev['db_save'] or st['db_conn'] != prev['db_conn']:
            W(f"\033[8;1H{row['db']}")
        if st['ssf_cli'] != prev['ssf_cli'] or st['sso_cli'] != prev['sso_cli']:
            W(f"\033[9;1H{row['cli']}")
        if st['log_mode'] != prev.get('log_mode'):
            W(f"\033[10;1H{row['log']}")

    try:
        _COUT.write("".join(out))
        _COUT.flush()
    except Exception:
        pass
    _prev_status = {**st}


def _render_cmdline():
    if not _ANSI:
        return
    buf = _cmd_buf.decode('ascii', 'ignore')
    _COUT.write(f"\033[{_CMD_ROW};1H    CMD> {buf}\033[K")
    _COUT.flush()


def _read_commands():
    global _cmd_buf, _kbd_disabled
    if _kbd_disabled:
        return []
    cmds = []
    changed = False
    try:
        while msvcrt.kbhit():
            ch = msvcrt.getch()
            if ch in (b'\x00', b'\xe0'):
                if msvcrt.kbhit():
                    msvcrt.getch()
                continue
            if ch in (b'\r', b'\n'):
                cmd = _cmd_buf.decode('ascii', 'ignore').strip().lower()
                _cmd_buf = b""
                changed = True
                if cmd:
                    cmds.append(cmd)
                continue
            if ch in (b'\x08', b'\x7f'):
                if _cmd_buf:
                    _cmd_buf = _cmd_buf[:-1]
                    changed = True
                continue
            if 0x20 <= ch[0] < 0x7f:
                _cmd_buf += ch
                changed = True
    except Exception:
        _kbd_disabled = True
    if changed:
        try:
            _render_cmdline()
        except Exception:
            pass
    return cmds


# ── 커맨드 핸들러 ─────────────────────────────────────────────────────────

_log = None   # 모듈 레벨 로거 (start() 이후 초기화)


def _toggle_monitors():
    running = not reader_ssf.monitor.is_running()
    if running:
        reader_ssf.monitor.resume()
        reader_sso.monitor.resume()
        _log.warning("모니터 시작 (SSF + SSO)")
    else:
        reader_ssf.monitor.pause()
        reader_sso.monitor.pause()
        _log.warning("모니터 중지 (SSF + SSO)")


def _toggle_db_save():
    enabled = reader_ssf.monitor.toggle_db_save()
    _log.warning(f"DB 자동저장 {'ON' if enabled else 'OFF'}")


def _manual_snapshot():
    import datetime
    today = datetime.date.today()
    def _do():
        try:
            reader_ssf.monitor._archive_html(today)
            _log.warning(f"수동 스냅샷 저장 완료 ({today.strftime('%Y%m%d')})")
        except Exception as e:
            _log.error(f"수동 스냅샷 실패: {e}")
    threading.Thread(target=_do, daemon=True).start()


def _copy_position():
    """DashBoard 의 [Copy Pos] 버튼과 같은 일 — Position 을 T-1_Position 에 누적.
    수동 전용(자동 실행 없음). 같은 기준일자가 이미 있으면 스스로 중단한다."""
    def _do():
        import pythoncom
        pythoncom.CoInitialize()          # 스레드에서 Excel COM 을 쓰므로 필수
        try:
            import copy_position
            n, msg = copy_position.copy_position(verbose=False)
            if n < 0:
                _log.warning(f"포지션 복사 중단 — {msg}")
            else:
                _log.warning(f"포지션 복사 완료 — {msg}")
        except Exception as e:            # noqa: BLE001
            _log.error(f"포지션 복사 실패: {e}")
    threading.Thread(target=_do, daemon=True).start()


def _shutdown_routine():
    """일과 종료 — ① Copy Position ② 모니터 정지 ③ 저장 후 Excel 종료.
    오후 8시 30분에 자동으로도 돌지만(copy_position.scheduler) 수동으로도 실행한다.
    복사가 실패하면 Excel 을 닫지 않고 멈춘다."""
    def _do():
        import pythoncom
        pythoncom.CoInitialize()
        try:
            import copy_position
            ok, steps = copy_position.shutdown(
                pause_monitors=_pause_monitors, verbose=False, log=_log)
            _log.warning("일과종료 " + ("완료" if ok else "실패") + " — " + " / ".join(steps))
        except Exception as e:            # noqa: BLE001
            _log.error(f"일과종료 실패: {e}")
    threading.Thread(target=_do, daemon=True).start()


_layout_busy = False


def _rebuild_layout():
    """SSF MM NEW 화면의 '틀'을 엑셀에서 다시 뜬다 (build_layout.py 와 같은 일).

    **모니터를 세운 뒤에만 돈다.** 셀별 서식 읽기는 COM 을 12~30초 붙잡는 일이라
    리더와 같이 돌리면 서로 호출을 밀어내며 양쪽 다 느려진다. 그래서 't' 로 멈추고
    실행하는 것을 전제로 하고, 돌고 있으면 아예 거절한다.
    다 뜨면 화면이 다음 폴링에서 스스로 새 틀을 집어간다(layout_built 비교)."""
    global _layout_busy
    if _layout_busy:
        _log.warning("틀 뜨는 중입니다 — 잠시 기다리세요")
        return
    if reader_ssf.monitor.is_running() or reader_sso.monitor.is_running():
        _log.warning("틀 뜨기 취소 — 먼저 't' 로 모니터를 멈추세요")
        return

    _layout_busy = True

    def _do():
        global _layout_busy
        import time as _t
        import pythoncom
        pythoncom.CoInitialize()          # 스레드에서 Excel COM 을 쓰므로 필수
        t0 = _t.time()
        try:
            import build_layout
            _log.warning("틀 뜨기 시작 — 화면당 12~30초 걸립니다")
            for name, cfg in build_layout.PRESETS.items():
                build_layout.build(sheet=cfg["sheet"], panes=cfg["panes"],
                                   out=cfg["out"], origin=cfg["origin"],
                                   direction=cfg["dir"], verbose=False)
                d = build_layout.load(cfg["out"])
                rngs = " | ".join(f"{p['name']} {p['range']}"
                                  for p in (d or {}).get("panes", []))
                _log.warning(f"  [{name}] {cfg['sheet']} — {rngs}"
                             f" · 스타일 {len((d or {}).get('palette', []))}종")
            _log.warning(f"틀 뜨기 완료 ({_t.time()-t0:.0f}초)"
                         f" — 't' 로 모니터를 다시 켜세요")
        except Exception as e:            # noqa: BLE001
            _log.error(f"틀 뜨기 실패: {e}")
        finally:
            _layout_busy = False
            pythoncom.CoUninitialize()

    import threading
    threading.Thread(target=_do, daemon=True).start()


def _pause_monitors():
    """모니터 정지 ('t' 로 끄는 것과 동일). 종료 루틴이 COM 참조를 놓게 하려고 호출."""
    reader_ssf.monitor.pause()
    reader_sso.monitor.pause()
    _log.warning("모니터 중지 (SSF + SSO)")


def _manual_db_save():
    import time
    m = reader_ssf.monitor
    data = m._full_data
    if data is None:
        _log.warning("수동 DB 저장 실패: 데이터 없음")
        return
    def _do():
        try:
            m._save_to_db(data, time.time())
            _log.warning("수동 DB 저장 완료")
        except Exception as e:
            _log.error(f"수동 DB 저장 실패: {e}")
    threading.Thread(target=_do, daemon=True).start()


def _toggle_log():
    mode = logger.cycle_log_mode()
    name = logger.log_mode_name()
    if mode != 3:   # OFF가 아닐 때만 기록 가능
        _log.warning(f"로그 모드 변경: {name}")


def _archive_log_now():
    import datetime
    try:
        logger.archive_log(datetime.date.today())
        # archive_log 후 새 핸들러로 로그 기록
        _log.warning("로그 수동 아카이브 완료")
    except Exception as e:
        _log.error(f"로그 아카이브 실패: {e}")


def _clear_screen():
    global _prev_status
    _prev_status = None


def _manual_dump():
    import datetime
    today = datetime.date.today()
    m = reader_ssf.monitor
    def _do():
        try:
            _log.warning(f"수동 DB 덤프 시작 ({today.strftime('%Y%m%d')})")
            m._dump_and_cleanup(today)
            _log.warning("수동 DB 덤프 완료 (SQL 저장 + DB 클리어)")
        except Exception as e:
            _log.error(f"수동 DB 덤프 실패: {e}")
    threading.Thread(target=_do, daemon=True).start()


def _ping_db():
    import threading
    threading.Thread(target=reader_ssf.monitor._refresh_db_ok, daemon=True).start()
    _log.info("DB 연결 확인 중...")


def _dispatch(cmd):
    if   cmd == 't': _toggle_monitors()
    elif cmd == 'b': _toggle_db_save()
    elif cmd == 'p': _ping_db()
    elif cmd == 'd': _manual_snapshot()
    elif cmd == 'a': _manual_db_save()
    elif cmd == 'f': _manual_dump()
    elif cmd == 'o': _copy_position()
    elif cmd == 'z': _shutdown_routine()
    elif cmd == 'y': _rebuild_layout()
    elif cmd == 'l': _toggle_log()
    elif cmd == 'x': _archive_log_now()
    elif cmd == 'c':
        _clear_screen()
        if _log: _log.info("화면 새로고침")
    elif cmd == 'q':
        if _log: _log.warning("서버 종료 (q)")
        if _ANSI:
            _COUT.write("\033[?25h")   # 커서 복원
            _COUT.flush()
        os._exit(0)


def _status_loop():
    import time
    _interval = 1.0 if not _ANSI else 0.25
    while True:
        try:
            _print_status()
            time.sleep(_interval)
            for cmd in _read_commands():
                try:
                    _dispatch(cmd)
                except Exception as e:
                    if _log: _log.error(f"cmd '{cmd}' error: {e}")
            _print_status()
        except Exception as e:
            if _log: _log.error(f"status_loop error: {e}")
            time.sleep(1)
            _clear_screen()   # 다음 루프에서 전체 재출력


# ── 서버 시작 ─────────────────────────────────────────────────────────────

def start():
    """
    모니터 백그라운드 스레드 시작 후 Flask 서버 실행.
    Spyder 등 IPython 환경에서도 직접 호출 가능.
    use_reloader=False: Werkzeug 자동 리로더 비활성화 (Spyder 크래시 방지).
    """
    global _log
    import logging, flask.cli
    logging.getLogger("werkzeug").setLevel(logging.ERROR)
    flask.cli.show_server_banner = lambda *a, **kw: None
    logger.setup()
    _log = logger.get_logger(__name__)

    if _ANSI:
        _COUT.write("\033[?25l")   # 커서 숨김
        _COUT.flush()

    threading.Thread(target=reader_ssf.monitor.run, daemon=True).start()
    threading.Thread(target=reader_sso.monitor.run, daemon=True).start()
    threading.Thread(target=_status_loop, daemon=True).start()
    # 일과종료 예약 — 평일 SHUTDOWN_TIME(기본 20:00)에 'z' 와 같은 일을 한 번 수행
    import copy_position
    threading.Thread(target=copy_position.scheduler,
                     kwargs={"pause_monitors": _pause_monitors, "log": _log},
                     daemon=True).start()
    app.run(host="0.0.0.0", port=8080, debug=False, threaded=True, use_reloader=False)


if __name__ == "__main__":
    if "nosave" in sys.argv[1:]:
        reader_ssf.monitor.db_save_enabled = False
    start()
