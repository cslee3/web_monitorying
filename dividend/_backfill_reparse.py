import sys, os, importlib, time
os.chdir(os.path.dirname(os.path.abspath(__file__)))   # 어디서 실행하든 이 폴더 기준
sys.path.insert(0, os.getcwd())
import dividend_store as ds, dart_web as dw
importlib.reload(dw)
conn = ds.connect(); cur = conn.cursor()
cur.execute("""SELECT acptno FROM dividend
               WHERE (dps_common IS NULL OR dps_common='')
                 AND (record_date IS NULL OR record_date='')
                 AND title LIKE '%배당%'""")
acpts = [r[0] for r in cur.fetchall()]
print(f"재파싱 대상 {len(acpts)}건", flush=True)
s = dw.make_session()
import dividend_record as _dr
KOR = _dr.DETAIL_FIELDS                    # 파서가 돌려주는 키(한글)
COLS = [_dr.FIELD_MAP[k] for k in KOR]     # 저장 컬럼(영문)
fixed = 0
for i, a in enumerate(acpts, 1):
    try:
        d = dw.parse_dividend_detail(s, a)
    except Exception:
        continue
    if d.get("주당배당금_보통") or d.get("배당기준일") or d.get("배당구분"):
        cur.execute("UPDATE dividend SET " + ",".join(f"{c}=%s" for c in COLS) + " WHERE acptno=%s",
                    [d.get(k) for k in KOR] + [a])
        fixed += 1
    if i % 30 == 0:
        conn.commit(); print(f"  {i}/{len(acpts)} (갱신 {fixed})", flush=True)
    time.sleep(0.2)
conn.commit()
print(f"재파싱 완료: {fixed}건 갱신 / {len(acpts)} 시도", flush=True)
conn.close()
out = ds.export_csv()
print("CSV 재생성 완료:", out, flush=True)
