import sys, os, importlib, time
os.chdir(r"D:\OneDrive\web_monitor\dividend"); sys.path.insert(0, os.getcwd())
import dividend_store as ds, dart_web as dw
importlib.reload(dw)
conn = ds.connect(); cur = conn.cursor()
cur.execute("""SELECT acptno FROM dividend
               WHERE (`주당배당금_보통` IS NULL OR `주당배당금_보통`='')
                 AND (`배당기준일` IS NULL OR `배당기준일`='')
                 AND `공시제목` LIKE '%배당%'""")
acpts = [r[0] for r in cur.fetchall()]
print(f"재파싱 대상 {len(acpts)}건", flush=True)
s = dw.make_session()
COLS = ["배당구분","배당종류","주당배당금_보통","주당배당금_종류","주식배당_보통주","시가배당율_보통","배당금총액","배당기준일","이사회결의일"]
fixed = 0
for i, a in enumerate(acpts, 1):
    try:
        d = dw.parse_dividend_detail(s, a)
    except Exception:
        continue
    if d.get("주당배당금_보통") or d.get("배당기준일") or d.get("배당구분"):
        cur.execute("UPDATE dividend SET " + ",".join(f"`{c}`=%s" for c in COLS) + " WHERE acptno=%s",
                    [d.get(c) for c in COLS] + [a])
        fixed += 1
    if i % 30 == 0:
        conn.commit(); print(f"  {i}/{len(acpts)} (갱신 {fixed})", flush=True)
    time.sleep(0.2)
conn.commit()
print(f"재파싱 완료: {fixed}건 갱신 / {len(acpts)} 시도", flush=True)
conn.close()
out = ds.export_csv()
print("CSV 재생성 완료:", out, flush=True)
