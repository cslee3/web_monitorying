# -*- coding: utf-8 -*-
"""
dart_web.py — DART 웹(dart.fss.or.kr) 크롤링 기반 배당결정 공시 수집 (KIND 대체).

폐쇄망에서 opendart Open API는 막히지만 dart.fss.or.kr 웹은 열리므로,
공시통합검색의 내부 AJAX를 그대로 사용한다(인증키 불필요).

  목록   : POST /dsab007/detailSearch.ax  (option=report, reportName 정확일치)
  종목코드: POST /dsae001/selectPopup.ax   (selectKey=corp_code) — 목록/본문에 없어 별도 조회
  본문   : /dsaf001/main.do?rcpNo=..  → viewDoc 인자(dcmNo) 추출 → /report/viewer.do (euc-kr HTML)

dividend_store.py 가 기대하는 인터페이스를 제공:
  make_session(), fetch_dividend_disclosures(from,to,...), parse_dividend_detail(session,rcept_no), _norm_date()

requires: requests, beautifulsoup4, lxml, pandas
"""

import re
import time
import datetime as dt

import requests
import pandas as pd
from bs4 import BeautifulSoup

BASE       = "https://dart.fss.or.kr"
SEARCH_URL = BASE + "/dsab007/detailSearch.ax"
POPUP_URL  = BASE + "/dsae001/selectPopup.ax"
MAIN_URL   = BASE + "/dsaf001/main.do"
VIEWER_URL = BASE + "/report/viewer.do"

USER_AGENT = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
              "(KHTML, like Gecko) Chrome/126.0 Safari/537.36")

# 수집 대상 배당결정 보고서명(정확일치). DART는 앞부분 매칭이라 (분기배당)/(중간배당) 변형도 포함됨.
#  ※ '부동산투자회사금전배당결정'(REIT)은 관심 종목군이 아니라 조회 대상에서 제외.
#    (제목 기반 제외는 dividend_store.EXCLUDE_KEYWORDS 에서도 한 번 더 걸러짐)
DIVIDEND_REPORTS = ["현금ㆍ현물배당결정", "주식배당결정"]

# 시장 태그 → 표기
MARKET_MAP = {"kospi": "유가증권", "kosdaq": "코스닥", "konex": "코넥스"}

# 지주사가 자회사 배당을 대신 공시할 때 본문 제목에 붙는 문구(자회사공시 판정용)
_SUBSIDIARY_MARK = "자회사의 주요경영사항"

# DART 웹은 과속하면 IP를 일시 차단(RemoteDisconnected)한다 → 얌전한 간격 유지.
LIST_PAGE_SLEEP = 0.6      # 목록 페이지 간 간격(초)


def make_session() -> requests.Session:
    """DART 호출용 세션. 통합검색 메인을 한 번 GET 해서 쿠키를 받아둔다."""
    s = requests.Session()
    s.headers.update({"User-Agent": USER_AGENT})
    try:
        s.get(BASE + "/dsab007/main.do", timeout=15)
    except Exception:
        pass
    return s


def _norm_date(d):
    if isinstance(d, (dt.date, dt.datetime)):
        return d.strftime("%Y-%m-%d")
    return str(d)


def _ymd(d):
    """DART 파라미터용 YYYYMMDD."""
    return _norm_date(d).replace("-", "").replace(".", "")[:8]


# 재시도 대상 예외(연결 드롭·타임아웃 등 — DART가 rate-limit으로 연결을 끊는 경우 포함)
_RETRY_EXC = (
    requests.exceptions.ConnectionError,
    requests.exceptions.Timeout,
    requests.exceptions.ChunkedEncodingError,
)


def _request(session, method, url, tries=5, base_pause=1.0, timeout=20, **kwargs):
    """GET/POST 공통 요청 + 지수 백오프 재시도(1,2,4,8,16초). DART 연결 드롭 방어."""
    last = None
    for i in range(tries):
        try:
            r = session.request(method, url, timeout=timeout, **kwargs)
            return r
        except _RETRY_EXC as e:
            last = e
            time.sleep(base_pause * (2 ** i))
    raise last


def _post(session, url, data):
    headers = {"X-Requested-With": "XMLHttpRequest", "Referer": BASE + "/dsab007/main.do"}
    return _request(session, "POST", url, data=data, headers=headers)


# %% ────────────────────────────────────────────────────────────────────────
#    목록 (detailSearch.ax)
# ────────────────────────────────────────────────────────────────────────────
def _parse_list_page(html):
    """검색결과 HTML 조각 → 행 리스트."""
    soup = BeautifulSoup(html, "lxml")
    out = []
    for tr in soup.select("table.tbList tbody tr"):
        tds = tr.find_all("td")
        if len(tds) < 6:
            continue
        corp_a = tds[1].find("a")
        회사명 = corp_a.get_text(strip=True) if corp_a else ""
        m = re.search(r"openCorpInfoNew\('(\d+)'",
                      (corp_a.get("href", "") + corp_a.get("onclick", "")) if corp_a else "")
        corp_code = m.group(1) if m else ""
        market = ""
        tag = tds[1].find("span", class_=re.compile(r"tagCom_(kospi|kosdaq|konex)$"))
        if tag:
            cm = re.search(r"tagCom_(kospi|kosdaq|konex)", " ".join(tag.get("class", [])))
            market = MARKET_MAP.get(cm.group(1), "") if cm else ""
        rep_a = tds[2].find("a", href=re.compile("rcpNo"))
        if not rep_a:
            continue
        mm = re.search(r"rcpNo=(\d+)", rep_a.get("href", ""))
        rcpno = mm.group(1) if mm else ""
        제목 = re.sub(r"\s+", " ", rep_a.get_text(strip=True))
        제출인 = tds[3].get_text(strip=True)
        날짜 = tds[4].get_text(strip=True).replace(".", "-")   # 2026.07.14 → 2026-07-14
        if not rcpno:
            continue
        out.append({
            "acptno": rcpno, "corp_code": corp_code, "회사명": 회사명, "시장": market,
            "공시제목": 제목, "공시주체": 제출인, "공시일시": 날짜,
            "원문URL": MAIN_URL + "?rcpNo=" + rcpno,
        })
    return out


_STOCK_CACHE = {}

def to_ticker(short_code) -> str:
    """단축코드 → **숫자로만 된 코드일 때만** 'A' + 6자리 (앞 0 유지).
    예: '2230'→'A002230', '002230'·'A002230'→'A002230'.
    숫자가 아닌 값은 그대로(dividend_record.to_ticker 와 같은 규칙). 빈값은 ''."""
    s = str(short_code or "").strip()
    if not s:
        return ""
    digits = s[1:] if s[:1] in ("A", "a") else s
    if digits.isdigit():
        return "A" + digits.zfill(6)
    return s


def resolve_stock_code(session, corp_code):
    """corp_code(DART 8자리) → 종목코드 'A'+단축코드6 (예: A002230). 기업개황 팝업에서 추출, 캐시."""
    if not corp_code:
        return ""
    if corp_code in _STOCK_CACHE:
        return _STOCK_CACHE[corp_code]
    code = ""
    try:
        r = _post(session, POPUP_URL, {"selectKey": corp_code})
        txt = re.sub(r"<[^>]+>", " ", r.text)
        m = re.search(r"종목코드\s*([0-9A-Za-z]{6})", txt)
        code = to_ticker(m.group(1)) if m else ""
    except Exception:                              # noqa: BLE001
        code = ""
    _STOCK_CACHE[corp_code] = code
    return code


def fetch_dividend_disclosures(from_date, to_date, keyword="배당", market="전체",
                               reports=None, max_pages=1000, verbose=True,
                               resolve_codes=True):
    """
    DART 공시통합검색에서 배당결정 보고서명들을 기간으로 수집해 DataFrame 반환.
    (keyword/market 인자는 KIND 호환용 — DART는 reports 목록으로 대상 지정)

    반환 컬럼: 공시일시 · 회사명 · 종목코드 · 시장 · 공시제목 · 공시주체 · acptno · 원문URL · corp_code
    """
    reports = reports or DIVIDEND_REPORTS
    sess = make_session()
    bgn, end = _ymd(from_date), _ymd(to_date)

    rows, seen = [], set()
    for rep in reports:
        for page in range(1, max_pages + 1):
            data = {"currentPage": str(page), "maxResults": "100", "maxLinks": "10",
                    "sort": "date", "series": "desc", "startDate": bgn, "endDate": end,
                    "option": "report", "reportName": rep}
            html = _post(sess, SEARCH_URL, data).text
            page_rows = _parse_list_page(html)
            if not page_rows:
                break
            new = [pr for pr in page_rows if pr["acptno"] not in seen]
            for pr in new:
                seen.add(pr["acptno"])
            rows.extend(new)
            if verbose:
                print(f"[목록] {rep} p{page}: {len(page_rows)}건 (누적 {len(rows)})")
            if len(page_rows) < 100:
                break
            time.sleep(LIST_PAGE_SLEEP)

    # 종목코드 보충 (회사별 캐시). resolve_codes=False 면 건너뜀 —
    # 접수번호/원문URL 매핑만 필요할 때(대량 조회) 회사당 1회 POST 비용을 아낀다.
    for pr in rows:
        pr["종목코드"] = resolve_stock_code(sess, pr["corp_code"]) if resolve_codes else ""

    cols = ["공시일시", "회사명", "종목코드", "시장", "공시제목", "공시주체",
            "acptno", "원문URL", "corp_code"]
    return pd.DataFrame(rows, columns=cols)


# %% ────────────────────────────────────────────────────────────────────────
#    본문 파싱 (KIND 로직 이식) — main.do → viewer.do → xforms HTML 표
# ────────────────────────────────────────────────────────────────────────────
def _smart_decode(resp):
    """DART 본문은 euc-kr. 한글이 멀쩡한 인코딩으로 디코딩."""
    raw = resp.content
    for enc in ("euc-kr", "cp949", "utf-8"):
        try:
            txt = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        if "�" not in txt:
            return txt
    return raw.decode("euc-kr", "replace")


def _detail_field_map(doc_html):
    """본문 표를 '번호.라벨' 기준으로 평탄화해 {라벨: 값} 딕셔너리로 만든다."""
    soup = BeautifulSoup(doc_html, "lxml")
    tables = soup.find_all("table")
    if not tables:
        return {}
    # '번호. 라벨'(예: "1. 배당구분") 행이 가장 많은 표를 본문 배당표로 선택.
    #  우선주(종류주식) 상세표가 뒤에 붙는 종목은 마지막 표가 본문이 아니라
    #  tables[-1] 로는 배당구분/기준일/배당금을 못 읽었음(두산·SK케미칼·SK디스커버리 등).
    def _n_numbered(tb):
        c = 0
        for tr in tb.find_all("tr"):
            first = tr.find(["td", "th"])
            if first and re.match(r"^\s*\d+\.\s", first.get_text(strip=True)):
                c += 1
        return c
    tb = max(tables, key=_n_numbered)
    if _n_numbered(tb) == 0:          # 번호행이 아예 없으면 기존 동작(마지막 표)
        tb = tables[-1]
    fields, cur = {}, None
    for tr in tb.find_all("tr"):
        cells = [re.sub(r"\s+", " ", c.get_text(strip=True))
                 for c in tr.find_all(["td", "th"])]
        cells = [c for c in cells if c]
        if not cells:
            continue
        m = re.match(r"^\d+\.\s*(.+)$", cells[0])
        if m:
            label = m.group(1).strip()
            cur = label
            if len(cells) >= 3:
                fields[f"{label}::{cells[1]}"] = cells[2]
            elif len(cells) == 2:
                fields[label] = cells[1]
        else:
            if cur and len(cells) >= 2:
                fields[f"{cur}::{cells[0]}"] = cells[1]
    return fields


_MAX_LABEL_LEN = 40   # 정상 라벨은 '시가배당율(%)::보통주식'(16자) 수준. 그보다 길면 본문 비고문.


def _find(fields, *needles):
    """라벨에 needle(부분일치)이 모두 들어간 첫 값을 반환.

    비고/주석 블록이 통째로 키가 되는 경우가 있어(예: '…연간 시가배당률 : 우선주 3%…보통주 0원…'),
    정상 필드가 '-' 라 건너뛴 뒤 그 긴 주석이 부분일치로 걸려 엉뚱한 값을 돌려주는 일이 있었다.
    → 라벨 길이가 _MAX_LABEL_LEN 을 넘으면 필드로 보지 않는다.
    """
    for k, v in fields.items():
        if len(k) > _MAX_LABEL_LEN:
            continue
        if all(n in k for n in needles):
            if v and v not in ("-", "－"):
                return v
    return None


def _resolve_doc(session, rcept_no):
    """main.do 에서 viewDoc(rcpNo, dcmNo, eleId, offset, length, dtd, ...) 인자 추출."""
    html = _request(session, "GET", MAIN_URL, params={"rcpNo": rcept_no}).text
    m = re.search(r'viewDoc\("(\d+)",\s*"(\d+)",\s*"(\d*)",\s*"(\d*)",\s*"(\d*)",\s*"([^"]*)"', html)
    if not m:
        return None
    _, dcm, ele, off, ln, dtd = m.groups()
    return {"rcpNo": rcept_no, "dcmNo": dcm, "eleId": ele or "0",
            "offset": off or "0", "length": ln or "0", "dtd": dtd or "HTML"}


def parse_dividend_detail(session, rcept_no):
    """
    배당결정 공시 1건 본문에서 핵심 값 추출 → dict.
    keys: 배당구분 / 배당종류 / 주당배당금_보통·종류 / 주식배당_보통주 /
          시가배당율_보통 / 배당금총액 / 배당기준일 / 이사회결의일 / 원문URL /
          공시제목(본문 제목; 자회사공시면 '자회사의 주요경영사항' 포함)
    """
    doc = _resolve_doc(session, rcept_no)
    if not doc:
        return {"원문URL": MAIN_URL + "?rcpNo=" + rcept_no, "_parsed": False}
    vr = _request(session, "GET", VIEWER_URL, params=doc)
    html = _smart_decode(vr)
    f = _detail_field_map(html)
    soup = BeautifulSoup(html, "lxml")
    title = soup.find("title")
    title = re.sub(r"\s+", " ", title.get_text(strip=True)) if title else ""

    # 자회사 대신공시면 본문 제목에 문구가 있음 → 저장용 공시제목에 반영
    공시제목 = None
    if _SUBSIDIARY_MARK.replace(" ", "") in title.replace(" ", ""):
        공시제목 = title

    out = {
        "배당구분": _find(f, "배당구분"),
        "배당종류": _find(f, "배당종류"),
        "주당배당금_보통": _find(f, "1주당", "보통") or _find(f, "주당배당금", "보통"),
        "주당배당금_종류": _find(f, "1주당", "종류") or _find(f, "주당배당금", "종류"),
        "주식배당_보통주": _find(f, "신주배정", "보통") or _find(f, "주식배당", "보통"),
        "시가배당율_보통": _find(f, "시가배당", "보통"),
        "배당금총액": _find(f, "배당금총액") or _find(f, "총액"),
        "배당기준일": _find(f, "배당기준일") or _find(f, "기준일"),
        "이사회결의일": _find(f, "이사회결의일") or _find(f, "결의일"),
        # 원문 링크는 표준 공시뷰(main.do). report/viewer.do 는 브라우저에서 직접 열면
        # 빈 응답(0B)이 와서 화면의 '보기'가 안 뜬다.
        "원문URL": f"{MAIN_URL}?rcpNo={doc['rcpNo']}",
        "공시제목": 공시제목,
        "_parsed": True,
    }
    return out


if __name__ == "__main__":
    # 간단 자체 점검: 최근 2주 배당결정 목록 몇 건 + 본문 1건 파싱
    s = make_session()
    df = fetch_dividend_disclosures("2026-07-01", "2026-07-14", verbose=True)
    print(f"\n목록 {len(df)}건")
    print(df[["공시일시", "회사명", "종목코드", "시장", "공시제목", "acptno"]].head(10).to_string(index=False))
    if len(df):
        d = parse_dividend_detail(s, df.iloc[0]["acptno"])
        print("\n본문 파싱:", {k: v for k, v in d.items() if k != "_parsed"})
