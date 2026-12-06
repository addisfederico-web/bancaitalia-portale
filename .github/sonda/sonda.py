import re, io, zipfile, subprocess, requests
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36"
S = requests.Session(); S.headers["User-Agent"] = UA
def get(u, **k):
    try:
        r = S.get(u, timeout=120, **k); print(f"-- {r.status_code} {len(r.content)} {u[:170]}"); return r
    except Exception as e:
        print(f"-- ERR {str(e)[:150]} {u[:150]}"); return None
print("######## BDI ZIP")
for u in ["https://www.bancaditalia.it/pubblicazioni/sondaggio-abitazioni/2026-sondaggio-abitazioni/03/app_stat_III_trim_2026.zip",
          "https://www.bancaditalia.it/pubblicazioni/sondaggio-abitazioni/2012-sondaggio-abitazioni/01/index.html"]:
    r = get(u)
    if r is None or r.status_code != 200: continue
    if u.endswith(".zip"):
        z = zipfile.ZipFile(io.BytesIO(r.content))
        for n in z.namelist(): print("   ", n, z.getinfo(n).file_size)
        import openpyxl
        for n in z.namelist():
            if n.lower().endswith((".xlsx", ".xls")):
                try:
                    wb = openpyxl.load_workbook(io.BytesIO(z.read(n)), read_only=True, data_only=True)
                    for ws in wb.worksheets[:40]:
                        righe = [[c for c in row if c is not None] for row in ws.iter_rows(max_row=12, values_only=True)]
                        print("   SHEET", ws.title, "|", [r for r in righe if r][:6])
                except Exception as e:
                    print("   xls", n, e)
    else:
        for l in sorted(set(re.findall(r'href="([^"]+\.(?:zip|xls|xlsx|pdf))"', r.text))): print("   ", l)
print("######## FINANZE PROVINCE")
for u in ["https://www.finanze.gov.it/it/fiscalita-regionale-e-locale/", "https://www.finanze.gov.it/it/fiscalita-regionale-e-locale/tributi-delle-province-e-delle-citta-metropolitane/",
          "https://www1.finanze.gov.it/finanze2/dipartimentopolitichefiscali/fiscalitalocale/"]:
    r = get(u)
    if r is not None:
        for l in sorted(set(re.findall(r'href="([^"]+)"', r.text))):
            if re.search(r"provinc|tefa|ipt|rc.?auto|ambient|metropolit|fiscalitalocale", l, re.I): print("   ", l)
