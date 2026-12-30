# Mini-Audit Abstimmungs-Tool (Python + Excel)

Dies ist ein Portfolio-Projekt für die Bereiche Finance, Accounting, Controlling, Audit und Corporate Tax.
Es läuft vollständig lokal (100 % offline).

Das Tool gleicht automatisiert eine Ausgangsrechnungsliste (CSV) gegen einen Bank-Kontoauszug (CSV) ab.
Daraus wird ein prüfbereiter, formatierter Excel-Bericht (.xlsx) mit dynamischen Excel-Formeln erstellt.

## Problemstellung

In Monatsabschlüssen, Debitorenabstimmungen und Wirtschaftsprüfungen werden Rechnungslisten oft manuell mit Kontoauszügen abgeglichen. Das kostet viel Zeit und ist fehleranfällig.

Typische Probleme sind Zahlendreher, Rundungsdifferenzen, doppelte Belege, überfällige offene Posten, abweichende Zahlungsempfänger/Zahler und fehlende Rechnungen.

Dieses Tool automatisiert die Kernprüfung. Sie ist transparent, reproduzierbar und kommt ohne komplexe Infrastruktur aus.

## Bedienung (macOS)

1. Das Projekt herunterladen und in den Ordner wechseln.
   ```bash
   git clone https://github.com/AliHsn954/Mini-Audit-Tool.git
   cd Mini-Audit-Tool
   ```
2. Das benötigte Paket installieren.
   ```bash
   pip3 install openpyxl
   ```
3. Die Beispieldaten erzeugen. Die beiden CSV-Dateien liegen danach im Ordner `input/`.
   ```bash
   python3 create_demo_data.py
   ```
4. Den Abgleich starten. Die Zusammenfassung erscheint im Terminal.
   ```bash
   python3 reconcile.py
   ```
5. Die Datei `output\audit_report.xlsx` öffnen, am besten mit Excel.

## Bedienung (Windows)

1. Das Projekt herunterladen und in den Ordner wechseln.
   ```powershell
   git clone https://github.com/AliHsn954/Mini-Audit-Tool.git
   cd Mini-Audit-Tool
   ```
2. Das benötigte Paket installieren.
   ```powershell
   python -m pip install openpyxl
   ```
3. Die Beispieldaten erzeugen. Die beiden CSV-Dateien liegen danach im Ordner `input\`.
   ```powershell
   python create_demo_data.py
   ```
4. Den Abgleich starten. Die Zusammenfassung erscheint im Terminal.
   ```powershell
   python reconcile.py
   ```
5. Die Datei `output\audit_report.xlsx` öffnen, am besten mit Excel.

Falls `python` nicht erkannt wird, `py` verwenden.

**Eigene Daten:** Die Dateien `rechnungen.csv` und `bank_umsaetze.csv` in `input/` ersetzen und Schritt 3 überspringen, da er sie sonst überschreibt. Die Spalten müssen denen der Beispieldaten entsprechen.

Der Prüfbericht liegt unter `output/audit_report.xlsx`. Im Terminal erscheint parallel die Python-Referenzzusammenfassung zur Gegenprüfung. *(Hinweis: `openpyxl` berechnet Formeln nicht selbst – die Auswertung erfolgt automatisch beim Öffnen der Excel-Datei.)*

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

## Übersicht der Prüffälle

| Status | Bedeutung | Reiter im Excel-Bericht |
| --- | --- | --- |
| `MATCH` | Normalisierte Rechnungsnummer stimmt überein, Differenz `0,00 €` | `Gesamtuebersicht` |
| `MATCH_TOLERANZ` | Rundungsdifferenz innerhalb `TOLERANZ_EUR` (Standard: `0,05 €`) | `Gesamtuebersicht`, `Abweichungen` |
| `BETRAGSABWEICHUNG` | Echte Differenz `> 0,05 €` (Teilzahlung, 2 % Skonto, Zahlendreher, Spesen) | `Gesamtuebersicht`, `Abweichungen` |
| `OFFEN_IN_BANK` | Rechnung ohne Bankeingang (inkl. Aging-Status und Überfälligkeit) | `Gesamtuebersicht`, `Offen_in_Bank` |
| `FEHLENDE_RECHNUNG` | Bankumsatz (positiv oder negativ) ohne passende Rechnung | `Gesamtuebersicht`, `Fehlende_Rechnung` |
| `DUPLIKAT` | Doppelte Rechnungsnummer oder identische Kombination `(Gegenpartei, Datum, Betrag)` | `Gesamtuebersicht`, `Duplikate` |

## Hinweise

Dies ist ein privates, unentgeltliches Lernprojekt. Alle Beispieldaten sind frei erfunden.

Das Projekt läuft lokal und überträgt keine Daten.

Wer echte Daten verarbeitet, ist für die Einhaltung des Datenschutzrechts selbst verantwortlich.

Das Tool ersetzt keine Steuer-, Rechts- oder Prüfungsleistung und ist nicht auf GoBD-Konformität geprüft worden. Ergebnisse müssen dementsprechend eigenständig kontrolliert werden.

Die Nutzung erfolgt ohne Gewähr.

Die Haftung ist auf Vorsatz und grobe Fahrlässigkeit beschränkt. Personenschäden sowie sonstige zwingende gesetzliche Haftungstatbestände sind ausgenommen.