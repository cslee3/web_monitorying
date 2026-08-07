# -*- coding: utf-8 -*-
"""
연도별 시장조성(MM) 의무대상 / 일반 차익거래(ARB) 대상 종목 매핑.

연도마다 대상 종목이 달라지므로 연도별로 관리한다.
  - MM_BY_YEAR  : 연도 → {종목코드: 종목명}   (시장조성 의무대상, 엑셀 노란색)
  - ARB_BY_YEAR : 연도 → {종목코드: 종목명}   (일반 차익거래 대상, 엑셀 초록색)

조회는 함수로:
  from mm_obligation_stocks import codes_for
  mm_codes, arb_codes = codes_for("2026")

정의되지 않은 '미래' 연도는 가장 최근 정의연도의 목록을 승계한다(과거 미정의 연도는 빈 목록).

기준 스냅샷(2026): web_monitor/archive/ssf_mm_20260701.html
※ web_monitor 쪽 mm_obligation_stocks.py 와는 별개(배당 크롤링 전용).

[배당 크롤링에서 활용 예]
  import dividend_store as ds
  from mm_obligation_stocks import codes_for
  df = ds.to_dataframe()
  mm25, arb25 = codes_for("2025")
  d25_mm = df[(df["disclosed_at"].str[:4]=="2025") & df["stock_code"].str[1:].isin(mm25)]
"""

# ── 2026 시장조성 의무대상 (29종목) ─────────────────────────────────────
# 대시보드 MM 종목 전체 − SK하이닉스·삼성전자·TIGER(ETF선물)
_MM_2026 = {
    "000150": "두산",
    "326030": "SK바이오팜",
    "010950": "S-Oil",
    "298040": "효성중공업",
    "086280": "현대글로비스",
    "017800": "현대엘리베이터",
    "003230": "삼양식품",
    "011780": "금호석유화학",
    "010060": "OCI홀딩스",
    "008770": "호텔신라",
    "084370": "유진테크",
    "010130": "고려아연",
    "183300": "코미코",
    "073240": "금호타이어",
    "001800": "오리온홀딩스",
    "166090": "하나머티리얼즈",
    "025900": "동화기업",
    "111770": "영원무역",
    "298020": "효성티앤씨",
    "222080": "SFA넥셀",          # 구 씨아이에스 (사명 변경)
    "009970": "영원무역홀딩스",
    "108490": "로보티즈",
    "065350": "신성델타테크",
    "002030": "아세아",
    "017670": "SK텔레콤",
    "033780": "KT&G",
    "011200": "HMM",
    "022100": "포스코DX",
    "000810": "삼성화재",
}

# ── 차익거래 대상 (SK하이닉스·삼성전자) ─────────────────────────────────
_ARB_HYNIX_SEC = {
    "000660": "SK하이닉스",
    "005930": "삼성전자",
}

# ── 연도별 매핑 ─────────────────────────────────────────────────────────
MM_BY_YEAR = {
    "2025": {},              # 2025: 의무대상 없음
    "2026": _MM_2026,        # 2026: 29종목
}

ARB_BY_YEAR = {
    "2025": _ARB_HYNIX_SEC,  # 2025: SK하이닉스·삼성전자
    "2026": _ARB_HYNIX_SEC,  # 2026: SK하이닉스·삼성전자
}

assert len(_MM_2026) == 29, "2026 의무대상 종목 수가 29가 아님"


# ── 조회 함수 ───────────────────────────────────────────────────────────
def _latest_year(mapping):
    yrs = [y for y in mapping if str(y).isdigit()]
    return max(yrs) if yrs else None


def _resolve(mapping, year):
    """정의된 연도면 그대로, 미래 미정의 연도는 최근 정의연도 승계, 과거 미정의는 빈 목록."""
    y = str(year)
    if y in mapping:
        return mapping[y]
    ly = _latest_year(mapping)
    if ly and y.isdigit() and y > ly:
        return mapping[ly]
    return {}


def mm_codes_for(year):
    """해당 연도의 시장조성 의무대상 종목코드 집합."""
    return set(_resolve(MM_BY_YEAR, year))


def arb_codes_for(year):
    """해당 연도의 일반 차익거래 대상 종목코드 집합."""
    return set(_resolve(ARB_BY_YEAR, year))


def codes_for(year):
    """(mm_codes, arb_codes) 반환. 겹치면 ARB 우선(MM에서 제외)."""
    mm  = mm_codes_for(year)
    arb = arb_codes_for(year)
    return mm - arb, arb


# ── 하위호환 별칭 (연도 구분 없는 기존 코드용, 최신 연도 기준) ───────────
MM_OBLIGATION_STOCKS = _MM_2026
MM_OBLIGATION_CODES  = set(_MM_2026)
ARBITRAGE_STOCKS     = _ARB_HYNIX_SEC
ARBITRAGE_CODES      = set(_ARB_HYNIX_SEC)
