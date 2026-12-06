"""Sondaggio congiunturale sul mercato delle abitazioni in Italia (Banca d'Italia, Tecnoborsa,
Agenzia delle Entrate - OMI): serie storiche trimestrali.

Ogni trimestre la Banca d'Italia pubblica un'appendice statistica (app_stat_*.zip) che contiene
anche il file app_stat_serie_storiche.xlsx con tutte le serie dal 2012. Lo script trova l'ultima
pubblicazione, scarica lo zip solo se è cambiato e converte ogni tavola in CSV.

Uscita:
  dati/serie_storiche.csv   formato lungo: tavola, titolo, unita, anno, trimestre, periodo, voce, valore
  dati/tavole/<tav.N>.csv   formato largo, una colonna per voce
  dati/ultimo_trimestre.xlsx  il file di dettaglio dell'ultimo trimestre, così com'è
  dati/stato.json           pubblicazione elaborata e impronta dello zip
"""
from __future__ import annotations

import csv
import hashlib
import io
import json
import re
import sys
import zipfile
from datetime import date
from pathlib import Path

import openpyxl
import requests

BASE = "https://www.bancaditalia.it"
INDICE = BASE + "/pubblicazioni/sondaggio-abitazioni/index.html"
DATI = Path("dati")
STATO = DATI / "stato.json"
TRIMESTRI = {"I": 1, "II": 2, "III": 3, "IV": 4}
S = requests.Session()
S.headers["User-Agent"] = "Mozilla/5.0 (X11; Linux x86_64) dati-mercato/1.0"


def get(url: str) -> requests.Response:
    r = S.get(url, timeout=120)
    r.raise_for_status()
    return r


def ultima_pubblicazione() -> tuple[str, str]:
    pagine = sorted(set(re.findall(r'href="\s*(/pubblicazioni/sondaggio-abitazioni/(\d{4})-sondaggio-abitazioni/(\d\d)/index\.html)\s*"',
                                   get(INDICE).text)), key=lambda x: (x[1], x[2]), reverse=True)
    for pagina, anno, mese in pagine:
        zipl = [z.strip() for z in re.findall(r'href="\s*([^"]*app_stat[^"]*\.zip)\s*"', get(BASE + pagina).text)]
        if zipl:
            u = zipl[0]
            return (u if u.startswith("http") else BASE + u), f"{anno}-{mese}"
    raise RuntimeError("nessuna appendice statistica trovata")


def testo(v) -> str:
    return re.sub(r"\s+", " ", str(v)).strip() if v is not None else ""


def etichette(intest: list[list], ncol: int) -> list[str]:
    """Il gruppo (prima riga d'intestazione) si propaga a destra finché non ne inizia un altro;
    le righe successive danno la sottovoce; le unità di misura si scartano."""
    unita_ok = {"%", "(mesi)", "mesi", ""}
    voci, gruppo = [], ""
    for c in range(2, ncol):
        g = testo(intest[0][c]) if intest and c < len(intest[0]) else ""
        if g:
            gruppo = re.sub(r"\s*\(\d+\)", "", g)
        sotto = [re.sub(r"\s*\(\d+\)", "", testo(r[c])) for r in intest[1:] if c < len(r) and testo(r[c]) not in unita_ok]
        voci.append(" - ".join(x for x in [gruppo] + [x for x in sotto if x and x != gruppo] if x))
    return voci


def leggi_tavola(ws) -> tuple[str, str, list[list]]:
    """Ritorna titolo, unità e righe [anno, trimestre, sezione, voce, valore].
    Alcune tavole hanno più riquadri uno sotto l'altro, ognuno con la propria intestazione:
    ogni nuova intestazione apre una sezione (col nome del suo primo gruppo di colonne)."""
    righe = [list(r) for r in ws.iter_rows(values_only=True)]
    titolo = re.sub(r"\s*\(\d+\)\s*$", "", testo(righe[1][0])) if len(righe) > 1 else ws.title
    unita = testo(righe[2][0]).strip("()") if len(righe) > 2 else ""
    i_anno = next(i for i, r in enumerate(righe) if testo(r[0]).lower() == "anno")
    ncol = max(len(r) for r in righe)
    voci = etichette(righe[5:i_anno], ncol)
    sezione, hdr, anno, out = "", [], None, []
    for r in righe[i_anno + 1:]:
        r = r + [None] * (ncol - len(r))
        if testo(r[1]) in TRIMESTRI:
            if hdr:
                voci = etichette(hdr, ncol)
                sezione = next((re.sub(r"\s*\(\d+\)", "", testo(x)) for x in hdr[0][2:] if testo(x)), sezione)
                hdr = []
            if isinstance(r[0], (int, float)):
                anno = int(r[0])
            for j, v in enumerate(voci):
                x = r[j + 2]
                if v and isinstance(x, (int, float)):
                    out.append([anno, TRIMESTRI[testo(r[1])], sezione, v, x])
            continue
        t0 = testo(r[0])
        if t0.startswith("(") or t0.lower() == "anno":
            continue
        if any(testo(x) for x in r[2:]):
            hdr.append(r)
    return titolo, unita, out


def main() -> int:
    DATI.mkdir(exist_ok=True)
    stato = json.loads(STATO.read_text(encoding="utf-8")) if STATO.exists() else {}
    url, pubblicazione = ultima_pubblicazione()
    contenuto = get(url).content
    impronta = hashlib.sha256(contenuto).hexdigest()
    if stato.get("sha256") == impronta:
        print(f"nessuna pubblicazione nuova ({pubblicazione})")
        return 0
    z = zipfile.ZipFile(io.BytesIO(contenuto))
    serie = next(n for n in z.namelist() if "serie_storiche" in n)
    dettaglio = next((n for n in z.namelist() if n.endswith(".xlsx") and n != serie), None)
    wb = openpyxl.load_workbook(io.BytesIO(z.read(serie)), read_only=True, data_only=True)
    lungo = []
    (DATI / "tavole").mkdir(exist_ok=True)
    for ws in wb.worksheets:
        if not ws.title.lower().startswith("tav"):
            continue
        titolo, unita, righe = leggi_tavola(ws)
        voci = list(dict.fromkeys((r[2], r[3]) for r in righe))
        tab = {}
        for anno, trim, sez, voce, val in righe:
            tab.setdefault((anno, trim), {})[(sez, voce)] = val
            lungo.append([ws.title, titolo, unita, sez, anno, trim, f"{anno}-T{trim}", voce, val])
        with (DATI / "tavole" / f"{ws.title}.csv").open("w", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            w.writerow(["anno", "trimestre", "periodo"] + [f"{sz} | {v}" if sz else v for sz, v in voci])
            for (anno, trim), val in sorted(tab.items()):
                w.writerow([anno, trim, f"{anno}-T{trim}"] + [val.get(k, "") for k in voci])
        sezioni = list(dict.fromkeys(r[2] for r in righe))
        print(f"{ws.title}: {titolo} | {len(voci)} colonne, {len(tab)} trimestri, sezioni {sezioni}")
    with (DATI / "serie_storiche.csv").open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(["tavola", "titolo", "unita", "sezione", "anno", "trimestre", "periodo", "voce", "valore"])
        w.writerows(lungo)
    if dettaglio:
        (DATI / "ultimo_trimestre.xlsx").write_bytes(z.read(dettaglio))
    stato.update({"pubblicazione": pubblicazione, "url": url, "sha256": impronta, "righe": len(lungo),
                  "aggiornato": str(date.today())})
    STATO.write_text(json.dumps(stato, indent=1, ensure_ascii=False), encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main())
