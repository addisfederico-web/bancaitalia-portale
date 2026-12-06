# bancaitalia-portale-immobiliare

Serie storiche trimestrali del **Sondaggio congiunturale sul mercato delle abitazioni in Italia**, condotto da Banca d'Italia, Tecnoborsa e Agenzia delle Entrate (OMI) presso le agenzie immobiliari. Dal 2012.

## File

| File | Contenuto |
|---|---|
| `dati/serie_storiche.csv` | Tutte le serie in formato lungo: `tavola, titolo, unita, sezione, anno, trimestre, periodo, voce, valore` (`sezione` distingue i riquadri delle tavole che ne hanno più di uno, es. per area) |
| `dati/tavole/tav.N.csv` | Una tavola per file, una riga per trimestre, una colonna per voce (`sezione | voce` per le tavole con più riquadri) |
| `dati/ultimo_trimestre.xlsx` | Tavole di dettaglio dell'ultimo trimestre pubblicato, come fornite dalla Banca d'Italia |
| `dati/stato.json` | Pubblicazione elaborata, link e data |

Tavole principali:

| Tavola | Contenuto |
|---|---|
| `tav.1` | Giudizi sui prezzi di vendita (quota di agenzie: in diminuzione, stabili, in aumento) |
| `tav.2` | Quota di agenzie che hanno venduto abitazioni nel trimestre |
| `tav.3` | Incarichi a vendere e potenziali acquirenti |
| `tav.4` | Cause di cessazione degli incarichi a vendere |
| `tav.5` | Prezzo ottenuto rispetto al prezzo richiesto e **sconto medio** (%) |
| `tav.6` | **Tempo medio di vendita** (mesi), quota di acquisti con mutuo, rapporto prestito/valore |
| `tav.7`, `tav.8` | Locazioni: giudizi sui canoni, incarichi a locare, sconto sui canoni |
| `tav.9`, `tav.10` | Attese degli agenti sul proprio mercato e sul mercato nazionale |

I dati sono nazionali (con il dettaglio per area nel file dell'ultimo trimestre).

## Aggiornamento

Il workflow gira ogni settimana: trova l'ultima pubblicazione trimestrale, scarica l'appendice statistica solo se è cambiata e riscrive i file. Fonte: Banca d'Italia.
