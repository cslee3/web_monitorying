# -*- coding: utf-8 -*-
"""
_kind_dividend.py — KIND(한국거래소 전자공시, https://kind.krx.co.kr) 배당결정 공시 크롤러.

목록·본문 파싱을 담당하는 크롤러. `_kind_store.py` 가 이걸 import해서
CSV(dividend_export.csv)로 수집한다. 단독 CLI 실행 시엔 _kind_disc_*.csv 로 출력.

  배당결정 공시 (details.do)  : 날짜별 배당 관련 공시 목록
       공시일시 / 회사명 / 공시제목 / 공시주체 / 원문뷰어 URL / 시장 / KIND코드
  공시 원문(disclsviewer.do) : 주당배당금 / 주식배당 / 배당기준일 등 세부값

내부적으로 KIND 화면이 호출하는 AJAX 엔드포인트를 그대로 사용한다.
응답은 HTML 조각(UTF-8)이며 pandas / BeautifulSoup 으로 파싱한다.

requirements: requests, beautifulsoup4, lxml, pandas
"""

import re
import sys
import time
import argparse
import datetime as dt

import requests
import pandas as pd
from bs4 import BeautifulSoup

# %% ────────────────────────────────────────────────────────────────────────
#    공통 상수 / 세션
# ────────────────────────────────────────────────────────────────────────────
BASE = "https://kind.krx.co.kr"
DETAILS_URL = BASE + "/disclosure/details.do"            # 상세 공시검색
VIEWER_URL = BASE + "/common/disclsviewer.do"            # 공시 원문 뷰어

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/126.0 Safari/537.36"
)

# 시장 코드: '' 전체, '1' 유가증권, '2' 코스닥, '6' 코넥스
MARKET_CODE = {"전체": "", "유가": "1", "코스닥": "2", "코넥스": "6"}


def kind_code_to_ticker(kind_code):
    """
    KIND 목록의 회사 링크 코드 → KRX 종목 단축코드(6자리).

    KIND는 회사 링크 onclick(companysummary_open)에 6자리 종목코드에서
    끝자리 0을 뗀 5자리를 쓴다(상장 보통주 종목코드는 끝자리가 0).
      예) '10556'(KB금융) → '105560',  '00499'(롯데지주) → '004990'
    6자리로 들어오면 그대로, 숫자가 아니거나 비어 있으면 '' 반환.
    """
    k = str(kind_code or "").strip().upper()
    if not k.isalnum():          # 영문 섞인 코드도 허용(예: '0039P' → '0039P0')
        return ""
    if len(k) == 6:
        return k
    return k.zfill(5) + "0"


def make_session() -> requests.Session:
    """KIND 호출용 세션. 먼저 메인 페이지를 한 번 GET 해서 쿠키를 받아둔다."""
    s = requests.Session()
    s.headers.update({"User-Agent": USER_AGENT})
    return s


def _post(session, url, data, referer, retries=3, pause=0.4):
    """KIND AJAX POST. 응답을 UTF-8 텍스트로 반환한다."""
    headers = {"Referer": referer, "X-Requested-With": "XMLHttpRequest"}
    last = None
    for i in range(retries):
        try:
            r = session.post(url, data=data, headers=headers, timeout=15)
            r.encoding = "utf-8"
            if "errorpage" in r.text:
                raise RuntimeError("KIND가 에러페이지를 반환 (파라미터 확인 필요)")
            return r.text
        except Exception as e:          # noqa: BLE001
            last = e
            time.sleep(pause * (i + 1))
    raise last


# %% ────────────────────────────────────────────────────────────────────────
#    배당결정 공시 (날짜별)  - details.do
# ────────────────────────────────────────────────────────────────────────────
def fetch_dividend_disclosures(
    from_date,
    to_date,
    keyword="배당",
    market="전체",
    page_size=100,
    max_pages=1000,
    verbose=True,
):
    """
    KIND 상세 공시검색에서 보고서명에 `keyword`(기본 '배당')가 포함된 공시를
    날짜 구간으로 수집해 DataFrame 으로 반환.

    반환 컬럼: 번호 / 공시일시 / 회사명 / 공시제목 / 공시주체 / 시장 /
               KIND코드 / acptno / 원문URL

    Parameters
    ----------
    from_date, to_date : str | date   'YYYY-MM-DD'
    keyword : str                      보고서명 검색어 ('배당' → 현금·현물배당결정 등)
    market : str                       '전체' | '유가' | '코스닥' | '코넥스'
    """
    from_date = _norm_date(from_date)
    to_date = _norm_date(to_date)

    session = make_session()
    referer = DETAILS_URL + "?method=searchDetailsMain"
    session.get(referer, timeout=15)

    rows = []
    for page in range(1, max_pages + 1):
        data = {
            "method": "searchDetailsSub",
            "forward": "details_sub",
            "currentPageSize": str(page_size),
            "pageIndex": str(page),
            "orderMode": "1",      # 1=일자
            "orderStat": "D",      # D=내림차순(최신순)
            "searchCodeType": "",
            "searchCorpName": "",
            "repIsuSrtCd": "",
            "allRepIsuSrtCd": "",
            "fromDate": from_date,
            "toDate": to_date,
            "reportNm": keyword,
            "reportCd": "",
            "marketType": MARKET_CODE.get(market, ""),
            "enterprise": "",
        }
        # 공시유형 체크박스(전체 해제 상태)
        for n in ["01", "02", "03", "04", "05", "06", "07", "08", "09",
                  "10", "11", "13", "14", "20", "21"]:
            data["disclosureType" + n] = ""

        html = _post(session, DETAILS_URL, data, referer)
        page_rows = _parse_disclosure_rows(html)
        if not page_rows:
            break
        rows.extend(page_rows)
        if verbose:
            print(f"[배당공시] page {page:>3} : {len(page_rows):>3} rows (누적 {len(rows)})")
        if len(page_rows) < page_size:
            break
        time.sleep(0.3)

    cols = ["번호", "공시일시", "회사명", "공시제목", "공시주체",
            "시장", "KIND코드", "acptno", "원문URL"]
    return pd.DataFrame(rows, columns=cols)


# %% ────────────────────────────────────────────────────────────────────────
#    파서
# ────────────────────────────────────────────────────────────────────────────
def _parse_disclosure_rows(html):
    """상세 공시검색 응답에서 행별로 회사/제목/뷰어링크/시장/코드 추출."""
    soup = BeautifulSoup(html, "lxml")
    out = []
    for tr in soup.select("table tbody tr"):
        tds = tr.find_all("td")
        if len(tds) < 5:
            continue

        no = tds[0].get_text(strip=True)
        when = tds[1].get_text(strip=True)

        # 회사명 + KIND 코드 + 시장(범례 이미지 alt)
        corp_a = tds[2].find("a")
        corp = corp_a.get_text(strip=True) if corp_a else tds[2].get_text(strip=True)
        kind_code = ""
        if corp_a and corp_a.get("onclick"):
            # 코드에 영문이 섞인 종목도 있음(예: 매드업 '0039P' → A003950 계열).
            # 숫자만(\d+) 매칭하면 그런 종목의 코드가 통째로 버려진다.
            m = re.search(r"\('([0-9A-Za-z]+)'", corp_a["onclick"])
            if m:
                kind_code = m.group(1)
        legend = tds[2].find("img")
        market = legend.get("alt", "") if legend else ""

        # 공시제목 + acptno
        title_a = tds[3].find("a")
        title = title_a.get_text(strip=True) if title_a else tds[3].get_text(strip=True)
        acptno = ""
        if title_a and title_a.get("onclick"):
            m = re.search(r"openDisclsViewer\('(\d+)'", title_a["onclick"])
            if m:
                acptno = m.group(1)
        viewer = (f"{VIEWER_URL}?method=search&acptno={acptno}&docno=&viewerhost=&viewerport="
                  if acptno else "")

        submitter = tds[4].get_text(strip=True)

        out.append({
            "번호": no, "공시일시": when, "회사명": corp, "공시제목": title,
            "공시주체": submitter, "시장": market, "KIND코드": kind_code,
            "acptno": acptno, "원문URL": viewer,
        })
    return out


def _norm_date(d):
    if isinstance(d, (dt.date, dt.datetime)):
        return d.strftime("%Y-%m-%d")
    return str(d)


# %% ────────────────────────────────────────────────────────────────────────
#    공시 원문(주요경영사항) 상세 파싱 — 배당금 / 주식배당 / 배당기준일
# ────────────────────────────────────────────────────────────────────────────
def _smart_decode(resp):
    """KIND 본문 .htm 파일은 utf-8 또는 euc-kr 혼재. 한글이 멀쩡한 쪽으로 디코딩."""
    raw = resp.content
    for enc in ("utf-8", "euc-kr", "cp949"):
        try:
            txt = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        if "�" not in txt:
            return txt
    return raw.decode("utf-8", "replace")


def resolve_doc_url(session, acptno):
    """acptno → 실제 본문 HTML(.htm) URL. 못 찾으면 None."""
    viewer = f"{VIEWER_URL}?method=search&acptno={acptno}"
    html = session.get(viewer, timeout=15).text
    sel = BeautifulSoup(html, "lxml").find(id="mainDoc")
    if not sel:
        return None
    docnos = [o.get("value") for o in sel.find_all("option") if o.get("value")]
    if not docnos:
        return None
    doc_no = docnos[0].split("|")[0]
    r = session.post(
        VIEWER_URL,
        data={"method": "searchContents", "docNo": doc_no, "acptNo": acptno},
        headers={"Referer": viewer}, timeout=15,
    )
    r.encoding = "utf-8"
    m = re.search(r"setPath\('[^']*','([^']*\.htm[l]?)'", r.text)
    return m.group(1) if m else None


def _detail_field_map(doc_html):
    """본문 표를 '번호.라벨' 기준으로 평탄화해 {라벨: 값} 딕셔너리로 만든다."""
    soup = BeautifulSoup(doc_html, "lxml")
    tables = soup.find_all("table")
    if not tables:
        return {}
    # 우선주(종류주식) 상세표가 있으면 표가 2개 이상이 되는데, 그 표엔 '번호.' 라벨이
    # 없다. 마지막 표를 무조건 집으면(구버전) 전 필드가 빈다 → '번호.' 행이 가장 많은
    # 양식표를 고른다(동점이면 앞쪽).
    def _n_numbered(tb):
        n = 0
        for tr in tb.find_all("tr"):
            c0 = tr.find(["td", "th"])
            if c0 and re.match(r"^\d+\.\s*", c0.get_text(strip=True)):
                n += 1
        return n
    tb = max(tables, key=_n_numbered)
    fields, cur = {}, None
    for tr in tb.find_all("tr"):
        cells = [re.sub(r"\s+", " ", c.get_text(strip=True))
                 for c in tr.find_all(["td", "th"])]
        cells = [c for c in cells if c]
        if not cells:
            continue
        m = re.match(r"^\d+\.\s*(.+)$", cells[0])
        if m:                            # "3. 1주당 배당금(원)" 형태의 주 라벨
            label = m.group(1).strip()
            cur = label
            if len(cells) >= 3:          # 보통주식/종류주식 같은 하위행이 같은 줄에
                fields[f"{label}::{cells[1]}"] = cells[2]
            elif len(cells) == 2:
                fields[label] = cells[1]
        else:                            # 주 라벨에 딸린 하위행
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


def parse_dividend_detail(session, acptno):
    """
    배당 결정 공시 1건의 본문에서 핵심 값을 추출해 dict 로 반환.

    keys: 배당구분 / 배당종류 / 주당배당금_보통 / 주당배당금_종류 /
          주식배당_보통주 / 시가배당율_보통 / 배당금총액 / 배당기준일 / 이사회결의일
    """
    url = resolve_doc_url(session, acptno)
    if not url:
        return {"원문URL": "", "_parsed": False}
    resp = session.get(url, timeout=15)
    f = _detail_field_map(_smart_decode(resp))
    # 주식배당결정 공시는 '1주당 배당금'이 없고 '1주당 배당주식수(주)'로 나온다.
    stock_alloc = (_find(f, "배당주식수", "보통") or _find(f, "신주배정", "보통")
                   or _find(f, "주식배당", "보통"))
    bd_type = _find(f, "배당종류")
    if not bd_type and stock_alloc:            # 현금 라벨이 없고 배당주식수만 있으면 주식배당
        bd_type = "주식배당"
    out = {
        "배당구분": _find(f, "배당구분"),
        "배당종류": bd_type,
        "주당배당금_보통": _find(f, "1주당 배당금", "보통"),
        "주당배당금_종류": _find(f, "1주당 배당금", "종류"),
        "주식배당_보통주": stock_alloc,
        "시가배당율_보통": _find(f, "시가배당", "보통"),
        "배당금총액": _find(f, "배당금총액"),
        "배당기준일": _find(f, "배당기준일") or _find(f, "기준일"),
        "이사회결의일": _find(f, "이사회결의일"),
        "원문URL": url,
        "_parsed": True,
    }
    return out


# %% ────────────────────────────────────────────────────────────────────────
#    저장 헬퍼
# ────────────────────────────────────────────────────────────────────────────
def save_csv(df, path):
    """엑셀에서 한글이 깨지지 않도록 utf-8-sig 로 저장."""
    df.to_csv(path, index=False, encoding="utf-8-sig")
    print(f"saved: {path}  ({len(df)} rows)")


# %% ────────────────────────────────────────────────────────────────────────
#    CLI
# ────────────────────────────────────────────────────────────────────────────
def main(argv=None):
    # Spyder에서 'Run file(F5)'로 인자 없이 실행하면 안내만 출력하고 종료한다.
    argv = sys.argv[1:] if argv is None else argv
    if not argv:
        print(__doc__)
        print("\n[사용법] KIND 크롤러. CLI 또는 Spyder 셀에서 함수로 쓰세요.\n")
        print("  CLI 예시:")
        print("    python _kind_dividend.py disc --from 2025-11-01 --to 2025-11-28\n")
        print("  Spyder/콘솔 예시:")
        print("    import _kind_dividend as kdk")
        print("    df = kdk.fetch_dividend_disclosures('2025-11-01', '2025-11-28')")
        print("  ※ CSV 누적 수집은 _kind_collect.py 를 실행하세요(dividend_export.csv).")
        return

    p = argparse.ArgumentParser(description="KIND 배당결정 공시 크롤러")
    sub = p.add_subparsers(dest="cmd", required=True)

    pd_ = sub.add_parser("disc", help="날짜별 배당결정 공시")
    pd_.add_argument("--from", dest="from_date", required=True, help="YYYY-MM-DD")
    pd_.add_argument("--to", dest="to_date", required=True, help="YYYY-MM-DD")
    pd_.add_argument("--keyword", default="배당")
    pd_.add_argument("--market", default="전체", choices=list(MARKET_CODE))
    pd_.add_argument("--out", default=None)

    args = p.parse_args(argv)

    if args.cmd == "disc":
        df = fetch_dividend_disclosures(args.from_date, args.to_date,
                                        keyword=args.keyword, market=args.market)
        out = args.out or f"_kind_disc_{args.from_date}_{args.to_date}.csv"
        save_csv(df, out)


if __name__ == "__main__":
    main()
