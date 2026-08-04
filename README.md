# Skäroptimering 2D

Ladda upp era mått — få tillbaka minsta möjliga materialåtgång och en färdig
skärplan. För plåt, plywood och skivmaterial.

## Vad appen gör

1. **Råmaterial in** — material, tjocklek, skivmått och pris. Fyll i eller ladda
   upp leverantörens sortimentslista (CSV eller Excel).
2. **Detaljer in** — mått, material, tjocklek och antal. Fyll i eller ladda upp
   ordern.
3. **Skärplan ut** — antal skivor, spill, materialkostnad och en måttsatt ritning
   med ritningshuvud, att ta med till sågen.

Utöver själva packningen:

- **Snittbredd** läggs på detaljernas mått före packningen, med skivan uppräknad
  lika mycket — så att den yttersta detaljen inte belastas med ett snitt som inte
  finns.
- **Material och tjocklek** grupperas hårt: en 12 mm-detalj packas aldrig ihop med
  en 19 mm-detalj, och 19 mm plywood aldrig med 19 mm MDF.
- **Restbitar** mäts som största sammanhängande tomma rektangel, med besked om
  vilka detaljer ur skärlistan som fortfarande får plats i den.
- **Offertunderlag** föreslår skivformat som ger minst spill och räknar fram vad
  ett specialmått får kosta innan det lönar sig.
- **Former** — cirklar och friformsdetaljer packas mot sin omslutande rektangel
  men redovisas med sin verkliga yta, så att spillet inne i ämnet syns.

## Köra lokalt

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

Öppnas på <http://localhost:8501>.

## Filstruktur

```
.
├── .streamlit/
│   └── config.toml      # tema — måste ligga i repots rot
├── app.py               # hela applikationen
├── requirements.txt
└── README.md
```

`.streamlit/config.toml` styr temat. Tabellerna ritas på canvas av Streamlits
datagrid och kan inte formateras med CSS — de följer bara den här filen. Saknas
den blir tabellerna ljusa medan resten är mörkt, och appen säger till om det.

## Teknik

Packningen görs med [`rectpack`](https://github.com/secnot/rectpack). Det är en
heuristik, inte en exakt lösare: den hittar snabbt en bra lösning men kan inte
bevisa att den är optimal. Appen kör flera kombinationer av packningsalgoritm,
sorteringsordning och skivval och behåller den bästa, rangordnad på antal skivor
och sedan på hur samlat spillet hamnar.

Alla mått räknas internt i tiondels millimeter som heltal, så att en snittbredd
på 3,2 mm inte ger flyttalsfel som yttrar sig som överlapp på hundradels
millimeter.
