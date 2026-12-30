# Mini-Audit Abstimmungs-Tool (Python + Excel)

Ein schlankes, vollständig lokales (100 % offline) Portfolio-Projekt für den DACH-Raum in den Bereichen **Finance, Accounting, Controlling, Audit und Corporate Tax**. Es gleicht eine Ausgangsrechnungsliste (`CSV`) automatisiert gegen einen Bank-Kontoauszug (`CSV`) ab und erstellt einen prüfbereiten, formatierten Excel-Bericht (`.xlsx`) mit dynamischen Excel-Formeln.

## Problemstellung

In Monatsabschlüssen, Debitorenabstimmungen und Wirtschaftsprüfungen kostet der manuelle Abgleich zwischen Rechnungslisten und Kontoauszügen viel Zeit und ist fehleranfällig (Zahlendreher, Rundungsdifferenzen, doppelte Belege, überfällige offene Posten, abweichende Zahlungsempfänger, fehlende Rechnungen). Dieses Tool automatisiert die Kernprüfung transparent, reproduzierbar und ohne komplexe Infrastruktur.

## Projektumfang

```text
mini_audit_tool/
├── create_demo_data.py        # Erzeugt bei jedem Lauf neue Zufallsdaten (immer exakt 2 CSVs)
├── reconcile.py               # Validierung, Abgleich, Überfälligkeits-/GP-Check, Excel-Export
├── README.md                  # Projektdokumentation
├── input/                     # Wird automatisch angelegt (immer genau 2 Dateien)
│   ├── rechnungen.csv
│   └── bank_umsaetze.csv
└── output/                    # Wird automatisch angelegt (Excel-Prüfbericht)
    └── audit_report.xlsx
```

## Kernfunktionen

- **Dynamische Excel-Formeln im Reiter `Summary`:** Sämtliche abgeleiteten KPIs (`COUNTIF`, `COUNTIFS`, `SUMIF`, `SUMIFS`, `SUM`, `IFERROR`) verweisen dynamisch auf `Gesamtuebersicht` (englische Syntax, `fullCalcOnLoad = True`).
- **Vollständige Lesbarkeit ohne Abschneiden:** `wrap_text=True` für `Bemerkung / Prüfgrund` (und lange Gegenpartei-Namen) sowie dynamisch berechnete Zeilenhöhen.
- **Fälligkeits- & Überfälligkeitsprüfung (Aging):** Auswertung von `faelligkeitsdatum` gegen das `Prüfdatum` in `Summary` mit den Spalten `Fälligkeitsdatum`, `Tage überfällig`, `Überfälligkeitsstatus` (formelbasiert) sowie Hervorhebung überfälliger Posten in `Offen_in_Bank`.
- **Strikte deutsche Betragsvalidierung:** Regex-Prüfung in `parse_betrag_de(...)` erlaubt gültige deutsche Formate (z. B. `1.234,56`, `-450,00`, `520,1`, `1250`) und lehnt z. B. englische Dezimalpunkte (`1234.56`) oder falsche Tausendertrennzeichen (`12.34,56`) mit verständlichem `ValueError` ab.
- **Gegenpartei-Abgleich:** Bei jedem Rechnungsnummern-Treffer wird zusätzlich geprüft, ob die Gegenpartei übereinstimmt (`OK` vs. `ABWEICHUNG` inkl. Warnhinweis und separatem Zähler in Terminal und `Summary`).
- **Frische Zufallsdaten pro Lauf:** `create_demo_data.py` überschreibt immer genau `input/rechnungen.csv` und `input/bank_umsaetze.csv` mit neuen synthetischen Daten (optionales `--seed <zahl>` nur zum Debuggen) und garantierter Abdeckung aller Prüffälle.

## Verwendete Technologien

- **Python 3** (Standardbibliothek: `argparse`, `collections`, `csv`, `datetime`, `decimal`, `pathlib`, `random`, `re`)
- **`openpyxl`** für den formatierten Excel-Export (`.xlsx`)
- Bewusst **kein** `pandas`, keine Datenbank und kein Webserver – jede Zeile bleibt leicht lesbar und nachvollziehbar
- Strikter Verzicht auf `float`: alle Geldbeträge laufen exakt über **`Decimal`** (`ROUND_HALF_UP`) bzw. Ganzzahl-Cent
- Deutsche CSV-Konventionen: Trennzeichen `;`, Kodierung `UTF-8 mit BOM` (`utf-8-sig`), Datumsformat `TT.MM.JJJJ`, Beträge wie `1.234,56` oder `-450,00`

## Startanleitung (macOS)

```bash
cd mini_audit_tool
pip3 install openpyxl
python3 create_demo_data.py
python3 reconcile.py
```

Danach liegt der Prüfbericht unter `output/audit_report.xlsx`. Im Terminal erscheint parallel die Python-Referenzzusammenfassung zur Gegenprüfung. *(Hinweis: `openpyxl` berechnet Formeln nicht selbst – die Auswertung erfolgt automatisch beim Öffnen in Microsoft Excel, Apple Numbers oder LibreOffice Calc.)*

## Übersicht der Prüffälle

| Status | Bedeutung | Reiter im Excel-Bericht |
| --- | --- | --- |
| `MATCH` | Normalisierte Rechnungsnummer stimmt überein, Differenz `0,00 €` | `Gesamtuebersicht` |
| `MATCH_TOLERANZ` | Rundungsdifferenz innerhalb `TOLERANZ_EUR` (Standard: `0,05 €`) | `Gesamtuebersicht`, `Abweichungen` |
| `BETRAGSABWEICHUNG` | Echte Differenz `> 0,05 €` (Teilzahlung, 2 % Skonto, Zahlendreher, Spesen) | `Gesamtuebersicht`, `Abweichungen` |
| `OFFEN_IN_BANK` | Rechnung ohne Bankeingang (inkl. Aging-Status und Überfälligkeit) | `Gesamtuebersicht`, `Offen_in_Bank` |
| `FEHLENDE_RECHNUNG` | Bankumsatz (positiv oder negativ) ohne passende Rechnung | `Gesamtuebersicht`, `Fehlende_Rechnung` |
| `DUPLIKAT` | Doppelte Rechnungsnummer oder identische Kombination `(Gegenpartei, Datum, Betrag)` | `Gesamtuebersicht`, `Duplikate` |

## Hinweis zu den Daten

Alle Firmennamen, Rechnungsnummern, Daten und Geldbeträge in `create_demo_data.py` sowie in den erzeugten CSV-Dateien sind **vollständig synthetisch** und frei erfunden. Es werden keine realen Kunden-, Bank- oder Unternehmensdaten verwendet.
