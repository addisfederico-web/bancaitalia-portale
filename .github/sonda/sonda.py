import re, io, zipfile, requests, openpyxl
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0 Safari/537.36"
S = requests.Session(); S.headers.update({"User-Agent": UA, "Accept-Language": "it-IT,it;q=0.9"})
def get(u, **k):
    try:
        r = S.get(u, timeout=60, **k); print(f"-- {r.status_code} {len(r.content)} {u[:170]}"); return r
    except Exception as e:
        print(f"-- ERR {str(e)[:120]} {u[:150]}"); return None
print("######## BDI SERIE")
r = get("https://www.bancaditalia.it/pubblicazioni/sondaggio-abitazioni/2026-sondaggio-abitazioni/03/app_stat_III_trim_2026.zip")
z = zipfile.ZipFile(io.BytesIO(r.content))
wb = openpyxl.load_workbook(io.BytesIO(z.read("app_stat_serie_storiche.xlsx")), read_only=True, data_only=True)
for name in ["tav.5", "tav.6", "tav.1"]:
    ws = wb[name]; print("SHEET", name, ws.max_row, ws.max_column)
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i < 12 or i > ws.max_row - 6: print("  ", i, list(row)[:16])
print("######## FINANZE PROVINCE")
base = "https://www1.finanze.gov.it/finanze2/dipartimentopolitichefiscali/fiscalitalocale/"
for d in ["nuova_at/sceltaregione.htm", "nuova_province/", "nuova_province/sceltaregione.htm", "province/", "tributiprovinciali/", "nuova_tp/", "rcauto/", "nuova_rcauto/", "ipt/", "tefa/", "delibere_province/", "provincemetropolitane/"]:
    get(base + d)
for u in ["https://www.finanze.gov.it/it/Fiscalita-regionale-e-locale/", "https://www.finanze.gov.it/it/fiscalita-locale/", "https://www.finanze.gov.it/it/"]:
    r = get(u)
    if r is not None and r.status_code == 200:
        for l in sorted(set(re.findall(r'href="([^"]+)"', r.text))):
            if re.search(r"provinc|tefa|ipt|rc.?auto|metropolit|fiscalitalocale|fiscalita-locale|regionale", l, re.I): print("   ", l)
