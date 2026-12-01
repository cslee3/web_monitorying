# 배당공시 수집 (dividend / dividend_kind)

배당결정 공시를 수집해 **CSV(원천)** 와 **MySQL `market_making.dividend`** 에 저장한다.
저장 컬럼명은 **영문**이며, 화면·문서 표기는 한글이다. 아래 매핑표가 그 대응이다.

---

## 컬럼 매핑표

저장 순서 그대로. 정의 위치: `dividend/dividend_record.py` 의 `FIELD_MAP`.

| # | 영문 컬럼 (CSV·DB) | 한글 의미 | 설명 |
|--:|---|---|---|
| 1 | `acptno` | 접수번호 | DART `rcpNo` 기준. **중복 판정 키**(UNIQUE) |
| 2 | `disclosed_at` | 공시일시 | `YYYY-MM-DD` 또는 `YYYY-MM-DD HH:MM` (아래 *시각 기준* 참고) |
| 3 | `corp_name` | 회사명 | |
| 4 | `stock_code` | 종목코드 | 숫자로만 된 코드만 `'A'+6자리`(선행 0 유지). 영문이 섞인 값은 그대로(예: `K2G01P`, `HKG210`) |
| 5 | `market` | 시장 | 유가증권 / 코스닥 / 코넥스 |
| 6 | `dividend_type` | 배당종류 | 현금배당 / 주식배당 |
| 7 | `dps_common` | 주당배당금(보통주) | 1주당 배당금 |
| 8 | `record_date` | 배당기준일 | `YYYY-MM-DD` |
| 9 | `dividend_class` | 배당구분 | 결산배당 / 중간배당 / 분기배당 |
| 10 | `title` | 공시제목 | |
| 11 | `filer` | 공시주체 | 제출인 |
| 12 | `dps_preferred` | 주당배당금(종류주) | 우선주 배당금 |
| 13 | `stock_div_ratio` | 주식배당 배정비율 | 보통주 기준(예: `0.02`) |
| 14 | `dividend_yield` | 시가배당률(%) | 보통주 기준 |
| 15 | `total_amount` | 배당금총액 | |
| 16 | `board_date` | 이사회결의일 | `YYYY-MM-DD` |
| 17 | `source_url` | 원문URL | DART `dsaf001/main.do?rcpNo=…` 로 통일 |
| 18 | `collected_at` | 수집시각 | `YYYY-MM-DD HH:MM:SS` |
| 19 | `category` | 구분 | `MM`(의무대상) / `ARB`(차익거래) / 빈값 |
| 20 | `is_subsidiary` | 자회사공시 | `Y` / 빈값 |
| 21 | `manual` | 수동 | `Y` = 손으로 넣은 행 / `N` = 수집. 원문URL이 비어 있으면 자동으로 `Y` |

> 워처는 DB의 가장 최신 공시일시부터 오늘까지만 DART를 조회한다. 이 시작점을 셀 때
> `manual='Y'` 행과 오늘 이후 날짜는 뺀다. 수동 행에 미래 날짜를 넣어도 수집이 멈추지 않는다.

> 크롤러(`dart_web.py`, `_kind_dividend.py`)는 **한글 키**로 값을 돌려준다.
> `dividend_record.build_record()` 가 번역 경계 역할을 하며, 저장은 항상 영문 컬럼이다.

---

## 폴더 구조

```
dividend/                     DART 스택 — 실시간 워처(운영·폐쇄망). 번들에 포함
  dividend_record.py          ★ 공통 저장형태: 컬럼·스키마·정규화·MM/ARB 분류
  dart_web.py                 DART 크롤러(목록·본문 파싱)
  dividend_store.py           수집→DB 누적, CSV 내보내기
  dividend_watcher.py         상시 실행(장중 5분 / 장외 30분). CSV·DB 모두 갱신
  csv_to_db.py                CSV → DB 통째 교체(연도 지정 가능)
  mm_obligation_stocks.py     ★ MM/ARB 종목 목록(연도별) — KIND 스택도 이걸 참조
  dividend_export.csv         원천 CSV

dividend_kind/                KIND 스택 — 대량 백필용(외부망 전용). 번들 제외
  _kind_dividend.py           KIND 크롤러
  _kind_store.py              수집→CSV(+dividend 폴더에 미러), 연도탭 xlsx
  _kind_backfill.py           연·월 단위 대량 수집
  _kind_unify_refs.py         기존분 접수번호·원문URL 을 DART 기준으로 소급 통일
```

---

## 데이터 흐름

```
[상시]  DART ──워처(5분)──▶ DB ──export_csv──▶ dividend/dividend_export.csv
[대량]  KIND ──백필──▶ dividend_kind/dividend_export.csv ──미러──▶ dividend/…csv
                                              │
                                     csv_to_db.py (CSV → DB 통째 교체)
```

- **CSV 가 원천데이터**(사람이 고칠 수 있음), DB 는 그 사본.
- `csv_to_db.py` 는 **CSV 에 없는 DB 행을 지운다**.
  KIND 백필 CSV 로 돌린 뒤에는 **워처를 1주기 실행**해 최신분을 복구할 것.

---

## 수집 규칙

**시각 기준** (출처마다 주는 정보가 달라서)
- KIND: 목록이 **공시 시각**을 주므로 그대로 사용 (`2026-07-29 14:04`)
- DART: 목록·본문 모두 날짜만 → **수집 시각**을 시분으로 채움.
  단 *수집일 == 공시일* 일 때만. 과거 백필은 날짜만 저장.

**접수번호·원문URL** — 두 시스템의 값이 다르므로 **DART 기준으로 통일**.
KIND 수집 시 DART 목록을 기간당 1회 조회해(`_dart_ref_index`) 매핑하며,
**중복 판정 전에** 교체해야 워처 수집분과 겹치지 않는다.

**수집 제외** (`EXCLUDE_KEYWORDS`, 제목 부분일치·공백 무시)
- 부동산투자회사(REIT) — 관심 종목군 아님
- 자회사의 주요경영사항 — 지주사가 자회사 배당을 대신 공시한 건
- 추가상장 / 투자유의안내 / 시장조치안내 — `주식배당` 문구만 걸린 비(非)배당결정 공시

**MM/ARB 분류** — `mm_obligation_stocks.codes_for(연도)` 기준.
`stock_code` 앞의 `A` 를 떼고 6자리로 매칭한다. 자회사 대신공시는 분류 예외(빈값).

---

## 자주 쓰는 명령

```bash
# 워처 상시 실행 (DART, 장중 5분 주기)
python dividend/dividend_watcher.py

# CSV → DB 반영
python dividend/csv_to_db.py              # 전체 교체
python dividend/csv_to_db.py 2026         # 2026년만 교체(다른 연도 보존)
python dividend/csv_to_db.py --no-backup  # 백업 테이블 생략

# KIND 대량 백필 (외부망)
python dividend_kind/_kind_backfill.py 2026
python dividend_kind/_kind_unify_refs.py --dry-run   # 접수번호·URL 통일 매칭률 확인
```

- `csv_to_db.py` 는 실행 전 `dividend_bak_<날짜시각>` 테이블로 자동 백업한다.
- 기존 테이블이 **한글 컬럼**이면 실행 시 자동으로 영문으로 `ALTER` 한다(1회성).
- MySQL 이 꺼져 있으면 안내 후 종료하며, CSV 는 건드리지 않는다.

---

## 웹 화면 (Dividend 탭)

`templates/dividend.html` + `serve.py` 의 `/api/dividend`, `/api/dividend.csv`.

- 필터: 연도(기본=현재연도) · **MM 의무대상만**(누르면 '전부 표시'로 전환) · 회사명/종목코드 검색
- 보기 개수: 50(기본) / 100 / 200 / 300 / 500 / 전부 표시, 표 아래 **쪽 넘김** 버튼
- 오늘 공시는 **회사명 옆 `NEW` 배지** + 파란 테두리 (날짜가 바뀌면 자동으로 사라짐)
- 권한: `DASH_ONLY_IPS` 사용자는 이 탭이 **보이지 않음**(`_FULL_ONLY_PAGES`)
