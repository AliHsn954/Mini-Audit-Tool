"""Mini-Audit Abstimmungs-Tool (CSV-Abgleich mit dynamischem Excel-Pruefbericht).

Gleicht eine Rechnungsliste (CSV) gegen einen Bank-Kontoauszug (CSV) ab,
prueft vorab auf Duplikate, wertet Faelligkeit sowie Gegenpartei aus und
erzeugt einen formatierten Excel-Bericht (.xlsx) mit echten Excel-Formeln.
"""

from __future__ import annotations

import csv
import datetime as dt
import re
import sys
from collections import Counter
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print(
        "Fehler: Das Paket 'openpyxl' ist nicht installiert.\n"
        "Bitte installieren mit: pip3 install openpyxl",
        file=sys.stderr,
    )
    sys.exit(1)

# --- Konfigurierbare Parameter ---
TOLERANZ_EUR = Decimal("0.05")  # Rundungstoleranz fuer MATCH_TOLERANZ
CSV_TRENNZEICHEN = ";"
CSV_ENCODING = "utf-8-sig"

# Strikte Pruefung auf deutsches Betragsformat (z. B. 1.234,56 | -450,00 | 520,1 | 1250)
DE_BETRAG_REGEX = re.compile(r"^[+-]?(?:\d{1,3}(?:\.\d{3})*|\d+)(?:,\d{1,2})?$")

# --- Dateipfade (werden bei Bedarf automatisch angelegt) ---
BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "input"
OUTPUT_DIR = BASE_DIR / "output"
RECHNUNGEN_PFAD = INPUT_DIR / "rechnungen.csv"
BANK_PFAD = INPUT_DIR / "bank_umsaetze.csv"
REPORT_PFAD = OUTPUT_DIR / "audit_report.xlsx"

# --- Erwartete Spaltennamen (identisch zu create_demo_data.py) ---
RECHNUNG_SPALTEN = [
    "rechnungsnummer",
    "rechnungsdatum",
    "faelligkeitsdatum",
    "gegenpartei",
    "betrag_eur",
    "beschreibung",
]

BANK_SPALTEN = [
    "bank_id",
    "buchungsdatum",
    "gegenpartei",
    "rechnungsnummer",
    "betrag_eur",
    "verwendungszweck",
]

# --- Feste Status-Konstanten und Anzeigereihenfolge ---
STATUS_MATCH = "MATCH"
STATUS_MATCH_TOLERANZ = "MATCH_TOLERANZ"
STATUS_BETRAGSABWEICHUNG = "BETRAGSABWEICHUNG"
STATUS_OFFEN_IN_BANK = "OFFEN_IN_BANK"
STATUS_FEHLENDE_RECHNUNG = "FEHLENDE_RECHNUNG"
STATUS_DUPLIKAT = "DUPLIKAT"

STATUS_REIHENFOLGE = [
    STATUS_MATCH,
    STATUS_MATCH_TOLERANZ,
    STATUS_BETRAGSABWEICHUNG,
    STATUS_OFFEN_IN_BANK,
    STATUS_FEHLENDE_RECHNUNG,
    STATUS_DUPLIKAT,
]

# --- Gegenpartei-Check Konstanten ---
GP_OK = "OK"
GP_ABWEICHUNG = "ABWEICHUNG"

# --- Corporate-Design fuer Excel ---
FARBE_HEADER_BG = "1F4E78"
FARBE_SUBHEADER_BG = "D9E2F3"
FARBE_ZEBRA = "F7F9FC"
FARBE_GESAMT_BG = "EDF2F8"
FARBE_RAHMEN = "BFBFBF"
FARBE_WARN_BG = "FCE4D6"
FARBE_WARN_FG = "833C0C"
FARBE_OVERDUE_BG = "FDE9E9"
FARBE_OVERDUE_FG = "9C0006"
FARBE_OK_FG = "274E13"

STATUS_STYLES: Dict[str, Tuple[str, str]] = {
    STATUS_MATCH: ("E2EFDA", "274E13"),
    STATUS_MATCH_TOLERANZ: ("DDEBF7", "1F4E78"),
    STATUS_BETRAGSABWEICHUNG: ("FCE4D6", "833C0C"),
    STATUS_OFFEN_IN_BANK: ("FFF2CC", "7F6000"),
    STATUS_FEHLENDE_RECHNUNG: ("F4CCCC", "7A1C1C"),
    STATUS_DUPLIKAT: ("E4DFEC", "4A235A"),
}

FORMAT_EUR = '#,##0.00 "€"'
FORMAT_DATUM = "DD.MM.YYYY"
FORMAT_PROZENT = "0.00%"
FORMAT_GANZZAHL = "#,##0"

# Zeilen-Konstante fuer Pruefdatum in Summary (einheitlicher Zellbezug fuer alle Formeln)
SUMMARY_PRUEFDATUM_ROW = 5
SUMMARY_PRUEFDATUM_COL = 2
SUMMARY_PRUEFDATUM_REF = f"Summary!${get_column_letter(SUMMARY_PRUEFDATUM_COL)}${SUMMARY_PRUEFDATUM_ROW}"


# --- Normalisierung & Parsing ---
def normalisiere_text(wert: str) -> str:
    """Vereinheitlicht Freitext fuer robuste Schluesselvergleiche."""
    return " ".join(wert.strip().lower().split())


def normalisiere_rechnungsnummer(wert: str) -> str:
    """Entfernt Randleerzeichen und vereinheitlicht auf Grossbuchstaben."""
    return " ".join(wert.strip().upper().split())


def parse_datum_de(wert: str, quelle: str, zeile_nr: int) -> dt.date:
    """Parst ein deutsches Datum (TT.MM.JJJJ) mit verstaendlicher Fehlermeldung."""
    text = wert.strip()
    try:
        return dt.datetime.strptime(text, "%d.%m.%Y").date()
    except ValueError as exc:
        raise ValueError(
            f"{quelle}, Zeile {zeile_nr}: Ungueltiges Datum '{wert}' (erwartet: TT.MM.JJJJ)."
        ) from exc


def parse_betrag_de(wert: str, quelle: str = "Eingabe", zeile_nr: int = 0) -> Decimal:
    """Validiert und wandelt deutsche Betraege (z. B. 1.234,56) exakt in Decimal um.

    Die strikte Regex-Pruefung verhindert stille Fehldeutungen (z. B. englischer
    Dezimalpunkt wie '1234.56' oder fehlplatzierte Tausenderpunkte wie '12.34,56').
    Werte wie '100.000' werden bewusst als deutsche Tausender-Ganzzahl
    (= 100.000,00 EUR) interpretiert. Float wird vermieden, um binaere
    Rundungsfehler auszuschliessen.
    """
    bereinigt = re.sub(r"[\s\u00a0\u202f]+", "", wert.replace("€", ""))
    kontext = f"{quelle}, Zeile {zeile_nr}" if zeile_nr else quelle
    if not bereinigt:
        raise ValueError(f"{kontext}: Leerer Betrag.")
    if not DE_BETRAG_REGEX.fullmatch(bereinigt):
        raise ValueError(
            f"{kontext}: Ungueltiger Betrag '{wert}' "
            "(erwartet deutsches Format wie 1.234,56, -450,00, 520,1 oder 1250; "
            "kein englischer Dezimalpunkt wie 1234.56)."
        )
    normalisiert = bereinigt.replace(".", "").replace(",", ".")
    try:
        betrag = Decimal(normalisiert)
    except InvalidOperation as exc:
        raise ValueError(
            f"{kontext}: Betrag '{wert}' konnte nicht als Decimal gelesen werden."
        ) from exc
    return betrag.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def formatiere_eur_text(betrag: Decimal) -> str:
    """Formatiert Decimal fuer die Terminal-Ausgabe im deutschen Euro-Format."""
    gerundet = betrag.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    vorzeichen = "-" if gerundet < 0 else ""
    us_text = f"{abs(gerundet):,.2f}"
    de_text = us_text.replace(",", "_").replace(".", ",").replace("_", ".")
    return f"{vorzeichen}{de_text} €"


# --- CSV-Einlesen & Validierung ---
def lese_csv_mit_validierung(pfad: Path, erwartete_spalten: Sequence[str]) -> List[Dict[str, str]]:
    """Liest eine deutsche CSV ein und prueft vorab alle Pflichtspalten."""
    if not pfad.exists():
        raise FileNotFoundError(
            f"Datei nicht gefunden: {pfad}\n"
            "Hinweis: Erzeuge zuerst Demo-Daten mit 'python3 create_demo_data.py'."
        )

    with pfad.open("r", encoding=CSV_ENCODING, newline="") as datei:
        reader = csv.DictReader(datei, delimiter=CSV_TRENNZEICHEN)
        if not reader.fieldnames:
            raise ValueError(f"CSV-Datei ist leer oder hat keine Kopfzeile: {pfad.name}")

        vorhandene = [spalte.strip() for spalte in reader.fieldnames]
        fehlende = [spalte for spalte in erwartete_spalten if spalte not in vorhandene]
        if fehlende:
            raise ValueError(
                f"Ungueltige Kopfzeile in '{pfad.name}'.\n"
                f"  Fehlende Spalten : {', '.join(fehlende)}\n"
                f"  Gefundene Spalten: {', '.join(vorhandene)}"
            )

        zeilen: List[Dict[str, str]] = []
        for rohzeile in reader:
            # Komplette Leerzeilen am Dateiende ignorieren
            if all((wert or "").strip() == "" for wert in rohzeile.values()):
                continue
            zeilen.append({k.strip(): (v or "").strip() for k, v in rohzeile.items() if k is not None})
        return zeilen


def lade_rechnungen(pfad: Path) -> List[Dict[str, Any]]:
    """Liest und typisiert alle Datensaetze der Rechnungsliste."""
    rohdaten = lese_csv_mit_validierung(pfad, RECHNUNG_SPALTEN)
    ergebnis: List[Dict[str, Any]] = []

    for index, zeile in enumerate(rohdaten, start=2):
        re_nr_roh = zeile["rechnungsnummer"]
        re_nr_norm = normalisiere_rechnungsnummer(re_nr_roh)
        if not re_nr_norm:
            raise ValueError(f"{pfad.name}, Zeile {index}: Rechnungsnummer darf nicht leer sein.")

        ergebnis.append(
            {
                "rechnungsnummer": re_nr_roh,
                "rechnungsnummer_norm": re_nr_norm,
                "rechnungsdatum": parse_datum_de(zeile["rechnungsdatum"], pfad.name, index),
                "faelligkeitsdatum": parse_datum_de(zeile["faelligkeitsdatum"], pfad.name, index),
                "gegenpartei": zeile["gegenpartei"],
                "gegenpartei_norm": normalisiere_text(zeile["gegenpartei"]),
                "betrag_eur": parse_betrag_de(zeile["betrag_eur"], pfad.name, index),
                "beschreibung": zeile["beschreibung"],
            }
        )
    return ergebnis


def lade_bank_umsaetze(pfad: Path) -> List[Dict[str, Any]]:
    """Liest und typisiert alle Datensaetze des Bank-Kontoauszugs."""
    rohdaten = lese_csv_mit_validierung(pfad, BANK_SPALTEN)
    ergebnis: List[Dict[str, Any]] = []

    for index, zeile in enumerate(rohdaten, start=2):
        ergebnis.append(
            {
                "bank_id": zeile["bank_id"],
                "buchungsdatum": parse_datum_de(zeile["buchungsdatum"], pfad.name, index),
                "gegenpartei": zeile["gegenpartei"],
                "gegenpartei_norm": normalisiere_text(zeile["gegenpartei"]),
                "rechnungsnummer": zeile["rechnungsnummer"],
                "rechnungsnummer_norm": normalisiere_rechnungsnummer(zeile["rechnungsnummer"]),
                "betrag_eur": parse_betrag_de(zeile["betrag_eur"], pfad.name, index),
                "verwendungszweck": zeile["verwendungszweck"],
            }
        )
    return ergebnis


# --- Duplikat- und Abgleichlogik ---
def finde_rechnungs_duplikate(rechnungen: Sequence[Dict[str, Any]]) -> Dict[int, str]:
    """Ermittelt doppelte Rechnungen anhand Rechnungsnr. oder (Firma, Datum, Betrag).

    Jeder betroffene Datensatz wird markiert, damit nicht willkuerlich ein Beleg
    als 'richtig' und der andere als 'falsch' gilt.
    """
    nr_zaehler = Counter(r["rechnungsnummer_norm"] for r in rechnungen)
    kombi_zaehler = Counter(
        (r["gegenpartei_norm"], r["rechnungsdatum"], r["betrag_eur"]) for r in rechnungen
    )

    duplikate: Dict[int, str] = {}
    for idx, r in enumerate(rechnungen):
        gruende: List[str] = []
        nr_anzahl = nr_zaehler[r["rechnungsnummer_norm"]]
        kombi_key = (r["gegenpartei_norm"], r["rechnungsdatum"], r["betrag_eur"])
        kombi_anzahl = kombi_zaehler[kombi_key]

        if nr_anzahl > 1:
            gruende.append(f"Doppelte Rechnungsnummer in Rechnungsliste ({nr_anzahl}x)")
        if kombi_anzahl > 1:
            gruende.append(f"Identische Firma/Datum/Betrag in Rechnungsliste ({kombi_anzahl}x)")

        if gruende:
            duplikate[idx] = " | ".join(gruende)
    return duplikate


def finde_bank_duplikate(
    bank_umsaetze: Sequence[Dict[str, Any]],
    doppelte_rechnungsnummern: Set[str],
) -> Dict[int, str]:
    """Ermittelt doppelte Bankumsaetze sowie Verweise auf doppelte Rechnungen."""
    nr_zaehler = Counter(
        b["rechnungsnummer_norm"] for b in bank_umsaetze if b["rechnungsnummer_norm"]
    )
    kombi_zaehler = Counter(
        (b["gegenpartei_norm"], b["buchungsdatum"], b["betrag_eur"]) for b in bank_umsaetze
    )

    duplikate: Dict[int, str] = {}
    for idx, b in enumerate(bank_umsaetze):
        gruende: List[str] = []
        nr_norm = b["rechnungsnummer_norm"]
        kombi_key = (b["gegenpartei_norm"], b["buchungsdatum"], b["betrag_eur"])

        if nr_norm and nr_zaehler[nr_norm] > 1:
            gruende.append(f"Doppelte Rechnungsnummer in Bankumsaetzen ({nr_zaehler[nr_norm]}x)")
        if kombi_zaehler[kombi_key] > 1:
            gruende.append(
                f"Identische Firma/Datum/Betrag in Bankumsaetzen ({kombi_zaehler[kombi_key]}x)"
            )
        # Bankzahlung nicht still als FEHLENDE_RECHNUNG einstufen, wenn die Rechnung selbst doppelt ist
        if nr_norm and nr_norm in doppelte_rechnungsnummern:
            gruende.append("Referenzierte Rechnungsnummer ist doppelt in Rechnungsliste")

        if gruende:
            duplikate[idx] = " | ".join(gruende)
    return duplikate


def baue_ergebniszeile(
    status: str,
    quelle: str,
    rechnung: Optional[Dict[str, Any]] = None,
    bank: Optional[Dict[str, Any]] = None,
    differenz: Optional[Decimal] = None,
    gegenpartei_check: str = "",
    bemerkung: str = "",
) -> Dict[str, Any]:
    """Erstellt ein einheitliches Ergebnis-Dictionary fuer Konsole und Excel."""
    re_nr = ""
    if rechnung is not None:
        re_nr = rechnung["rechnungsnummer_norm"]
    elif bank is not None:
        re_nr = bank["rechnungsnummer_norm"]

    gegenpartei = ""
    if rechnung is not None:
        gegenpartei = rechnung["gegenpartei"]
    elif bank is not None:
        gegenpartei = bank["gegenpartei"]

    return {
        "status": status,
        "quelle": quelle,
        "rechnungsnummer": re_nr,
        "rechnungsdatum": rechnung["rechnungsdatum"] if rechnung else None,
        "faelligkeitsdatum": rechnung["faelligkeitsdatum"] if rechnung else None,
        "buchungsdatum": bank["buchungsdatum"] if bank else None,
        "gegenpartei": gegenpartei,
        "gegenpartei_check": gegenpartei_check,
        "bank_id": bank["bank_id"] if bank else "",
        "betrag_rechnung": rechnung["betrag_eur"] if rechnung else None,
        "betrag_bank": bank["betrag_eur"] if bank else None,
        "differenz": differenz,
        "bemerkung": bemerkung,
    }


def gleiche_ab(
    rechnungen: Sequence[Dict[str, Any]],
    bank_umsaetze: Sequence[Dict[str, Any]],
    toleranz: Decimal = TOLERANZ_EUR,
) -> List[Dict[str, Any]]:
    """Fuehrt den Abgleich durch: Duplikate, Nummern-Match, Betrag- & Gegenpartei-Check."""
    ergebnisse: List[Dict[str, Any]] = []

    # Schritt 1: Duplikate in beiden Quellen vorab isolieren
    rechnungs_duplikate = finde_rechnungs_duplikate(rechnungen)
    doppelte_re_nrs = {
        rechnungen[idx]["rechnungsnummer_norm"] for idx in rechnungs_duplikate
    }
    bank_duplikate = finde_bank_duplikate(bank_umsaetze, doppelte_re_nrs)

    # Auch eindeutige Rechnungen zurueckstellen, falls ihre Nummer doppelt in der Bank steht
    bank_nr_zaehler = Counter(
        b["rechnungsnummer_norm"] for b in bank_umsaetze if b["rechnungsnummer_norm"]
    )
    for idx, r in enumerate(rechnungen):
        if idx not in rechnungs_duplikate and bank_nr_zaehler[r["rechnungsnummer_norm"]] > 1:
            rechnungs_duplikate[idx] = (
                "Referenzierte Rechnungsnummer ist mehrfach in Bankumsaetzen vorhanden"
            )

    for idx, grund in sorted(rechnungs_duplikate.items()):
        ergebnisse.append(
            baue_ergebniszeile(
                status=STATUS_DUPLIKAT,
                quelle="Rechnung",
                rechnung=rechnungen[idx],
                bemerkung=grund,
            )
        )

    for idx, grund in sorted(bank_duplikate.items()):
        ergebnisse.append(
            baue_ergebniszeile(
                status=STATUS_DUPLIKAT,
                quelle="Bank",
                bank=bank_umsaetze[idx],
                bemerkung=grund,
            )
        )

    # Schritt 2: Bereinigte Bankumsaetze fuer O(1)-Zugriff nach normalisierter Rechnungsnr. indexieren
    bank_nach_nr: Dict[str, int] = {}
    for idx, b in enumerate(bank_umsaetze):
        if idx in bank_duplikate:
            continue
        if b["rechnungsnummer_norm"]:
            bank_nach_nr[b["rechnungsnummer_norm"]] = idx

    zugeordnete_bank_indizes: Set[int] = set()

    # Schritt 3: Rechnungsnummern-Match inkl. Decimal-Betragspruefung & Gegenpartei-Check
    for idx, r in enumerate(rechnungen):
        if idx in rechnungs_duplikate:
            continue

        bank_idx = bank_nach_nr.get(r["rechnungsnummer_norm"])
        if bank_idx is None:
            ergebnisse.append(
                baue_ergebniszeile(
                    status=STATUS_OFFEN_IN_BANK,
                    quelle="Rechnung",
                    rechnung=r,
                    bemerkung="Kein passender Bankeingang zur Rechnungsnummer gefunden",
                )
            )
            continue

        bank = bank_umsaetze[bank_idx]
        zugeordnete_bank_indizes.add(bank_idx)
        differenz = (bank["betrag_eur"] - r["betrag_eur"]).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP
        )

        if differenz == Decimal("0.00"):
            status = STATUS_MATCH
            bemerkung = "Exakte Übereinstimmung"
        elif abs(differenz) <= toleranz:
            status = STATUS_MATCH_TOLERANZ
            bemerkung = f"Rundungsdifferenz innerhalb Toleranz (<= {formatiere_eur_text(toleranz)})"
        else:
            status = STATUS_BETRAGSABWEICHUNG
            hinweis = "Unterzahlung" if differenz < 0 else "Überzahlung"
            bemerkung = f"{hinweis}: {bank['verwendungszweck']}"

        # Zahlungsstatus bleibt erhalten, Abweichung wird jedoch klar als Warnung markiert
        if r["gegenpartei_norm"] == bank["gegenpartei_norm"]:
            gp_check = GP_OK
        else:
            gp_check = GP_ABWEICHUNG
            bemerkung += (
                f" | WARNUNG: Abweichende Gegenpartei "
                f"(Rechnung: '{r['gegenpartei']}' vs. Bank: '{bank['gegenpartei']}')"
            )

        ergebnisse.append(
            baue_ergebniszeile(
                status=status,
                quelle="Beide",
                rechnung=r,
                bank=bank,
                differenz=differenz,
                gegenpartei_check=gp_check,
                bemerkung=bemerkung,
            )
        )

    # Schritt 4: Verbleibende Bankumsaetze ohne zugeordnete Rechnung
    for idx, b in enumerate(bank_umsaetze):
        if idx in bank_duplikate or idx in zugeordnete_bank_indizes:
            continue
        grund = (
            f"Rechnungsnummer '{b['rechnungsnummer_norm']}' nicht in Rechnungsliste vorhanden"
            if b["rechnungsnummer_norm"]
            else f"Keine Rechnungsnummer angegeben ({b['verwendungszweck']})"
        )
        ergebnisse.append(
            baue_ergebniszeile(
                status=STATUS_FEHLENDE_RECHNUNG,
                quelle="Bank",
                bank=b,
                bemerkung=grund,
            )
        )

    # Einheitliche Sortierung nach Pruefstatus und Rechnungsnummer
    status_rang = {status: rang for rang, status in enumerate(STATUS_REIHENFOLGE)}
    ergebnisse.sort(
        key=lambda e: (status_rang[e["status"]], e["rechnungsnummer"], e["bank_id"])
    )
    return ergebnisse


# --- KPI-Berechnung (Python-Referenz fuer Terminal & Gegenpruefung der Excel-Formeln) ---
def berechne_summary(
    ergebnisse: Sequence[Dict[str, Any]],
    anz_rechnungen: int,
    anz_bank: int,
    toleranz: Decimal,
    pruefdatum: dt.date,
) -> Dict[str, Any]:
    """Aggregiert alle Pruefkennzahlen exakt mit Decimal als Referenz zu Excel."""
    status_stats: Dict[str, Dict[str, Any]] = {}
    for status in STATUS_REIHENFOLGE:
        teil = [e for e in ergebnisse if e["status"] == status]
        summe_re = sum(
            (e["betrag_rechnung"] for e in teil if e["betrag_rechnung"] is not None),
            Decimal("0.00"),
        )
        summe_bk = sum(
            (e["betrag_bank"] for e in teil if e["betrag_bank"] is not None),
            Decimal("0.00"),
        )
        netto_diff = sum(
            (e["differenz"] for e in teil if e["differenz"] is not None),
            Decimal("0.00"),
        )
        abs_diff = sum(
            (abs(e["differenz"]) for e in teil if e["differenz"] is not None),
            Decimal("0.00"),
        )
        status_stats[status] = {
            "anzahl": len(teil),
            "summe_rechnung": summe_re.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
            "summe_bank": summe_bk.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
            "netto_diff": netto_diff.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
            "abs_diff": abs_diff.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP),
        }

    anz_exakt = status_stats[STATUS_MATCH]["anzahl"]
    anz_toleranz = status_stats[STATUS_MATCH_TOLERANZ]["anzahl"]
    if anz_rechnungen > 0:
        trefferquote_exakt = (Decimal(anz_exakt) / Decimal(anz_rechnungen)).quantize(
            Decimal("0.0001"), rounding=ROUND_HALF_UP
        )
        trefferquote_inkl_tol = (
            Decimal(anz_exakt + anz_toleranz) / Decimal(anz_rechnungen)
        ).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
    else:
        trefferquote_exakt = Decimal("0.0000")
        trefferquote_inkl_tol = Decimal("0.0000")

    gesamt_abs_diff = (
        status_stats[STATUS_BETRAGSABWEICHUNG]["abs_diff"]
        + status_stats[STATUS_MATCH_TOLERANZ]["abs_diff"]
    ).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    gesamt_re_summe = sum(
        (s["summe_rechnung"] for s in status_stats.values()), Decimal("0.00")
    ).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    gesamt_bk_summe = sum(
        (s["summe_bank"] for s in status_stats.values()), Decimal("0.00")
    ).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    gesamt_netto_diff = sum(
        (s["netto_diff"] for s in status_stats.values()), Decimal("0.00")
    ).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    # Ueberfaelligkeits-KPIs fuer offene Rechnungen (streng gegen pruefdatum)
    offene = [e for e in ergebnisse if e["status"] == STATUS_OFFEN_IN_BANK]
    ueberfaellige = [
        e for e in offene
        if e["faelligkeitsdatum"] is not None and e["faelligkeitsdatum"] < pruefdatum
    ]
    nicht_faellige = [
        e for e in offene
        if e["faelligkeitsdatum"] is not None and e["faelligkeitsdatum"] >= pruefdatum
    ]
    ueberfaellig_volumen = sum(
        (e["betrag_rechnung"] for e in ueberfaellige if e["betrag_rechnung"] is not None),
        Decimal("0.00"),
    ).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    nicht_faellig_volumen = sum(
        (e["betrag_rechnung"] for e in nicht_faellige if e["betrag_rechnung"] is not None),
        Decimal("0.00"),
    ).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

    anz_gp_abweichung = sum(
        1 for e in ergebnisse if e["gegenpartei_check"] == GP_ABWEICHUNG
    )

    return {
        "pruefdatum": pruefdatum,
        "toleranz_eur": toleranz,
        "anz_rechnungen": anz_rechnungen,
        "anz_bank": anz_bank,
        "anz_pruefpositionen": len(ergebnisse),
        "trefferquote_exakt": trefferquote_exakt,
        "trefferquote_inkl_tol": trefferquote_inkl_tol,
        "status_stats": status_stats,
        "abweichungsvolumen_abs": status_stats[STATUS_BETRAGSABWEICHUNG]["abs_diff"],
        "toleranzvolumen_abs": status_stats[STATUS_MATCH_TOLERANZ]["abs_diff"],
        "gesamt_differenzvolumen": gesamt_abs_diff,
        "gesamt_re_summe": gesamt_re_summe,
        "gesamt_bk_summe": gesamt_bk_summe,
        "gesamt_netto_diff": gesamt_netto_diff,
        "anz_ueberfaellig": len(ueberfaellige),
        "ueberfaellig_volumen": ueberfaellig_volumen,
        "anz_nicht_faellig": len(nicht_faellige),
        "nicht_faellig_volumen": nicht_faellig_volumen,
        "anz_gp_abweichung": anz_gp_abweichung,
    }


def gib_konsolen_zusammenfassung_aus(summary: Dict[str, Any]) -> None:
    """Gibt die Python-Referenzzusammenfassung kompakt im Terminal aus."""
    linie = "=" * 96
    print(linie)
    print("MINI-AUDIT ABSTIMMUNGS-TOOL – ZUSAMMENFASSUNG")
    print(linie)
    print(f"Prüfdatum                         : {summary['pruefdatum'].strftime('%d.%m.%Y')}")
    print(f"Toleranzschwelle                  : {formatiere_eur_text(summary['toleranz_eur'])}")
    print(f"Geprüfte Rechnungen (CSV)         : {summary['anz_rechnungen']}")
    print(f"Geprüfte Bankumsätze (CSV)        : {summary['anz_bank']}")
    print(f"Prüfpositionen gesamt             : {summary['anz_pruefpositionen']}")
    exakt_pct = f"{(summary['trefferquote_exakt'] * 100):.2f}".replace(".", ",")
    tol_pct = f"{(summary['trefferquote_inkl_tol'] * 100):.2f}".replace(".", ",")
    print(f"Trefferquote exakt (Rechn.)       : {exakt_pct} %")
    print(f"Trefferquote inkl. Toleranz       : {tol_pct} %")
    print("-" * 96)
    print(
        f"{'Status':<20} {'Anz.':>5} {'Summe Rechn.':>16} {'Summe Bank':>16} "
        f"{'Netto-Diff.':>16} {'Abs. Diff.':>16}"
    )
    print("-" * 96)
    for status in STATUS_REIHENFOLGE:
        s = summary["status_stats"][status]
        print(
            f"{status:<20} {s['anzahl']:>5} "
            f"{formatiere_eur_text(s['summe_rechnung']):>16} "
            f"{formatiere_eur_text(s['summe_bank']):>16} "
            f"{formatiere_eur_text(s['netto_diff']):>16} "
            f"{formatiere_eur_text(s['abs_diff']):>16}"
        )
    print("-" * 96)
    print(
        f"{'GESAMT':<20} {summary['anz_pruefpositionen']:>5} "
        f"{formatiere_eur_text(summary['gesamt_re_summe']):>16} "
        f"{formatiere_eur_text(summary['gesamt_bk_summe']):>16} "
        f"{formatiere_eur_text(summary['gesamt_netto_diff']):>16} "
        f"{formatiere_eur_text(summary['gesamt_differenzvolumen']):>16}"
    )
    print("-" * 96)
    print(
        f"Abweichungsvolumen (abs., BETRAGSABWEICHUNG) : "
        f"{formatiere_eur_text(summary['abweichungsvolumen_abs'])}"
    )
    print(
        f"Toleranzvolumen (abs., MATCH_TOLERANZ)       : "
        f"{formatiere_eur_text(summary['toleranzvolumen_abs'])}"
    )
    print(
        f"Gesamt-Differenzvolumen (abgeglichene Pos.)  : "
        f"{formatiere_eur_text(summary['gesamt_differenzvolumen'])}"
    )
    print("-" * 96)
    print(
        f"Offen & überfällig (Fälligkeit < Prüfdatum)  : "
        f"{summary['anz_ueberfaellig']} Stk. / {formatiere_eur_text(summary['ueberfaellig_volumen'])}"
    )
    print(
        f"Offen & noch nicht fällig                    : "
        f"{summary['anz_nicht_faellig']} Stk. / {formatiere_eur_text(summary['nicht_faellig_volumen'])}"
    )
    print(
        f"Matches mit abweichender Gegenpartei         : {summary['anz_gp_abweichung']} Stk."
    )
    print(linie)


# --- Tabellen-Schema (Single Source of Truth fuer Excel-Export & Formeln) ---
def ermittle_tabellen_spalten(mit_klassifizierung: bool = False) -> List[Tuple[str, str]]:
    """Liefert (Ueberschrift, Feldname) in fester Anzeigereihenfolge."""
    spalten: List[Tuple[str, str]] = [("Status", "status")]
    if mit_klassifizierung:
        spalten.append(("Klassifizierung", "klassifizierung"))
    spalten.extend(
        [
            ("Quelle", "quelle"),
            ("Rechnungsnummer", "rechnungsnummer"),
            ("Rechnungsdatum", "rechnungsdatum"),
            ("Fälligkeitsdatum", "faelligkeitsdatum"),
            ("Tage überfällig", "tage_ueberfaellig"),
            ("Überfälligkeitsstatus", "ueberfaelligkeitsstatus"),
            ("Buchungsdatum", "buchungsdatum"),
            ("Gegenpartei", "gegenpartei"),
            ("Gegenpartei-Check", "gegenpartei_check"),
            ("Bank-ID", "bank_id"),
            ("Betrag Rechnung (EUR)", "betrag_rechnung"),
            ("Betrag Bank (EUR)", "betrag_bank"),
            ("Differenz (EUR)", "differenz"),
            ("Bemerkung / Prüfgrund", "bemerkung"),
        ]
    )
    return spalten


def spalten_buchstaben_map(spalten: Sequence[Tuple[str, str]]) -> Dict[str, str]:
    """Ordnet jedem internen Feldnamen seinen dynamischen Excel-Spaltenbuchstaben zu."""
    return {feld: get_column_letter(idx) for idx, (_, feld) in enumerate(spalten, start=1)}


# --- Excel-Formatierung & Hilfsfunktionen ---
def erstelle_rahmen() -> Border:
    """Erstellt einen dezenten Tabellenrahmen."""
    seite = Side(style="thin", color=FARBE_RAHMEN)
    return Border(left=seite, right=seite, top=seite, bottom=seite)


def zaehle_umbruchzeilen(text: str, spaltenbreite: int) -> int:
    """Schaetzt benoetigte Anzeigezeilen fuer umgebrochenen Zelltext (strikt ohne float)."""
    effektive_breite = max(1, spaltenbreite - 3)
    if not text:
        return 1
    gesamt_zeilen = 0
    for absatz in text.split("\n"):
        if not absatz:
            gesamt_zeilen += 1
            continue
        aktuelle_laenge = 0
        absatz_zeilen = 1
        for wort in absatz.split(" "):
            if not wort:
                continue
            if aktuelle_laenge > 0 and aktuelle_laenge + 1 + len(wort) <= effektive_breite:
                aktuelle_laenge += 1 + len(wort)
                continue
            if aktuelle_laenge > 0:
                absatz_zeilen += 1
            if len(wort) > effektive_breite:
                absatz_zeilen += (len(wort) - 1) // effektive_breite
                aktuelle_laenge = len(wort) % effektive_breite or effektive_breite
            else:
                aktuelle_laenge = len(wort)
        gesamt_zeilen += absatz_zeilen
    return max(1, gesamt_zeilen)


def passe_spaltenbreiten_an(ws: Any, spalten: Sequence[Tuple[str, str]]) -> Dict[str, int]:
    """Setzt Spaltenbreiten passend zum Inhalt und ignoriert lange Formelstrings."""
    gesetzte_breiten: Dict[str, int] = {}
    for col_idx, (_, feld) in enumerate(spalten, start=1):
        if feld == "bemerkung":
            min_b, max_b = 34, 60
        elif feld == "gegenpartei":
            min_b, max_b = 20, 36
        elif feld == "ueberfaelligkeitsstatus":
            min_b, max_b = 21, 24
        elif feld == "tage_ueberfaellig":
            min_b, max_b = 15, 18
        elif feld == "gegenpartei_check":
            min_b, max_b = 17, 20
        else:
            min_b, max_b = 12, 34

        max_laenge = 0
        for row_idx in range(1, ws.max_row + 1):
            wert = ws.cell(row=row_idx, column=col_idx).value
            if wert is None:
                continue
            if isinstance(wert, str) and wert.startswith("="):
                # Formelstrings sind laenger als ihre spaeter angezeigten Ergebnisse
                continue
            if isinstance(wert, dt.date):
                laenge = 12
            elif isinstance(wert, Decimal):
                laenge = len(formatiere_eur_text(wert)) + 2
            else:
                laenge = max((len(teil) for teil in str(wert).split("\n")), default=0)
            if laenge > max_laenge:
                max_laenge = laenge

        breite = max(min_b, min(max_b, max_laenge + 3))
        ws.column_dimensions[get_column_letter(col_idx)].width = breite
        gesetzte_breiten[feld] = breite
    return gesetzte_breiten


def konfiguriere_drucklayout(ws: Any) -> None:
    """Richtet Querformat und Anpassung auf eine Seitenbreite ein."""
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


# --- Excel-Reiter befuellen ---
def befuelle_summary_sheet(
    ws: Any,
    summary: Dict[str, Any],
    anz_ergebnisse: int,
) -> None:
    """Erstellt das KPI-Dashboard 'Summary' mit dynamischen Excel-Formeln.

    Konstante Metadaten (weil keine Roh-CSV-Blaetter eingebettet sind):
    Pruefdatum, Toleranzschwelle, Anzahl Rechnungen (CSV), Anzahl Bankumsaetze (CSV).
    Alle uebrigen Kennzahlen werden dynamisch per englischer Excel-Formel berechnet.
    """
    ws.views.sheetView[0].showGridLines = False
    rahmen = erstelle_rahmen()
    header_fill = PatternFill("solid", fgColor=FARBE_HEADER_BG)
    sub_fill = PatternFill("solid", fgColor=FARBE_SUBHEADER_BG)
    gesamt_fill = PatternFill("solid", fgColor=FARBE_GESAMT_BG)
    warn_fill = PatternFill("solid", fgColor=FARBE_WARN_BG)

    # Dynamische Spaltenbezuege auf 'Gesamtuebersicht' (nie fest verdrahtet)
    gesamt_spalten = ermittle_tabellen_spalten(mit_klassifizierung=False)
    col = spalten_buchstaben_map(gesamt_spalten)
    letzte_zeile = max(2, anz_ergebnisse + 1)

    rng_status = f"Gesamtuebersicht!${col['status']}$2:${col['status']}${letzte_zeile}"
    rng_re = f"Gesamtuebersicht!${col['betrag_rechnung']}$2:${col['betrag_rechnung']}${letzte_zeile}"
    rng_bk = f"Gesamtuebersicht!${col['betrag_bank']}$2:${col['betrag_bank']}${letzte_zeile}"
    rng_diff = f"Gesamtuebersicht!${col['differenz']}$2:${col['differenz']}${letzte_zeile}"
    rng_faellig = f"Gesamtuebersicht!${col['faelligkeitsdatum']}$2:${col['faelligkeitsdatum']}${letzte_zeile}"
    rng_gp_check = f"Gesamtuebersicht!${col['gegenpartei_check']}$2:${col['gegenpartei_check']}${letzte_zeile}"

    # Zeilenpositionen fuer die Status-Tabelle vorab planen
    tab_header_row = 13
    status_start_row = tab_header_row + 1
    status_end_row = tab_header_row + len(STATUS_REIHENFOLGE)
    sum_row = status_end_row + 1
    status_row_map = {
        status: status_start_row + offset for offset, status in enumerate(STATUS_REIHENFOLGE)
    }

    row_match = status_row_map[STATUS_MATCH]
    row_tol = status_row_map[STATUS_MATCH_TOLERANZ]
    row_abw = status_row_map[STATUS_BETRAGSABWEICHUNG]

    # Titelbanner
    ws.merge_cells("A1:F1")
    titel = ws["A1"]
    titel.value = "Mini-Audit Abstimmungs-Tool – Rechnungsabgleich vs. Bank-Kontoauszug"
    titel.font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    titel.fill = header_fill
    titel.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:F2")
    untertitel = ws["A2"]
    untertitel.value = (
        "Synthetische Demo-Daten | Währung: EUR | Rundung: kaufmännisch (Decimal) | "
        "Dynamische Excel-Formeln"
    )
    untertitel.font = Font(name="Calibri", size=10, italic=True, color="1F4E78")
    untertitel.fill = sub_fill
    untertitel.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    # Abschnitt 1: Allgemeine Kennzahlen (oben Eingabeparameter, darunter Formeln)
    ws.merge_cells("A4:B4")
    ws["A4"].value = "Allgemeine Kennzahlen"
    ws["A4"].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    ws["A4"].fill = header_fill
    ws["B4"].fill = header_fill
    ws["A4"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[4].height = 22

    kpi_zeilen = [
        ("Prüfdatum", summary["pruefdatum"], FORMAT_DATUM),
        ("Toleranzschwelle (MATCH_TOLERANZ)", summary["toleranz_eur"], FORMAT_EUR),
        ("Geprüfte Rechnungen (CSV)", summary["anz_rechnungen"], FORMAT_GANZZAHL),
        ("Geprüfte Bankumsätze (CSV)", summary["anz_bank"], FORMAT_GANZZAHL),
        (
            "Prüfpositionen gesamt (Bericht)",
            f"=SUM(B{status_start_row}:B{status_end_row})",
            FORMAT_GANZZAHL,
        ),
        (
            "Trefferquote exakt (bezogen auf Rechnungen)",
            f"=IFERROR(B{row_match}/B7,0)",
            FORMAT_PROZENT,
        ),
        (
            "Trefferquote inkl. Toleranz (bezogen auf Rechnungen)",
            f"=IFERROR((B{row_match}+B{row_tol})/B7,0)",
            FORMAT_PROZENT,
        ),
    ]

    for offset, (label, wert, num_fmt) in enumerate(kpi_zeilen, start=SUMMARY_PRUEFDATUM_ROW):
        c_label = ws.cell(row=offset, column=1, value=label)
        c_wert = ws.cell(row=offset, column=2, value=wert)
        c_label.font = Font(name="Calibri", size=10, color="1F1F1F")
        c_wert.font = Font(name="Calibri", size=10, bold=True, color="1F4E78")
        c_wert.number_format = num_fmt
        c_label.alignment = Alignment(horizontal="left", vertical="center")
        c_wert.alignment = Alignment(horizontal="right", vertical="center")
        c_label.border = rahmen
        c_wert.border = rahmen
        ws.row_dimensions[offset].height = 19

    # Abschnitt 2: Status-Übersicht (komplett formelbasiert)
    tab_headers = [
        "Status",
        "Anzahl",
        "Summe Rechnung (EUR)",
        "Summe Bank (EUR)",
        "Netto-Differenz (EUR)",
        "Abs. Differenz (EUR)",
    ]
    for col_idx, text in enumerate(tab_headers, start=1):
        cell = ws.cell(row=tab_header_row, column=col_idx, value=text)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(
            horizontal="center" if col_idx == 2 else "left", vertical="center"
        )
        cell.border = rahmen
    ws.row_dimensions[tab_header_row].height = 24

    for status in STATUS_REIHENFOLGE:
        r_idx = status_row_map[status]
        bg, fg = STATUS_STYLES[status]
        status_zelle = f"A{r_idx}"
        # Kompatible Absolutsumme ohne Array-Formeln/ABS in SUMPRODUCT
        abs_diff_formel = (
            f'=SUMIFS({rng_diff},{rng_status},{status_zelle},{rng_diff},">0")'
            f'-SUMIFS({rng_diff},{rng_status},{status_zelle},{rng_diff},"<0")'
        )
        werte = [
            status,
            f"=COUNTIF({rng_status},{status_zelle})",
            f"=SUMIF({rng_status},{status_zelle},{rng_re})",
            f"=SUMIF({rng_status},{status_zelle},{rng_bk})",
            f"=SUMIF({rng_status},{status_zelle},{rng_diff})",
            abs_diff_formel,
        ]
        for col_idx, wert in enumerate(werte, start=1):
            cell = ws.cell(row=r_idx, column=col_idx, value=wert)
            cell.border = rahmen
            if col_idx == 1:
                cell.fill = PatternFill("solid", fgColor=bg)
                cell.font = Font(name="Calibri", size=10, bold=True, color=fg)
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif col_idx == 2:
                cell.font = Font(name="Calibri", size=10)
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = FORMAT_GANZZAHL
            else:
                cell.font = Font(name="Calibri", size=10)
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = FORMAT_EUR
        ws.row_dimensions[r_idx].height = 20

    # Summenzeile per SUM-Formeln
    ws.cell(row=sum_row, column=1, value="GESAMT (alle Positionen)")
    for col_idx in range(1, 7):
        cell = ws.cell(row=sum_row, column=col_idx)
        if col_idx >= 2:
            col_ltr = get_column_letter(col_idx)
            cell.value = f"=SUM({col_ltr}{status_start_row}:{col_ltr}{status_end_row})"
        cell.fill = gesamt_fill
        cell.border = rahmen
        cell.font = Font(name="Calibri", size=10, bold=True, color="1F4E78")
        if col_idx == 1:
            cell.alignment = Alignment(horizontal="left", vertical="center")
        elif col_idx == 2:
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.number_format = FORMAT_GANZZAHL
        else:
            cell.alignment = Alignment(horizontal="right", vertical="center")
            cell.number_format = FORMAT_EUR
    ws.row_dimensions[sum_row].height = 22

    # Abschnitt 3: Differenzvolumen (abgeglichene Positionen)
    diff_start = sum_row + 2
    ws.merge_cells(start_row=diff_start, start_column=1, end_row=diff_start, end_column=2)
    diff_head = ws.cell(row=diff_start, column=1, value="Differenzvolumen (abgeglichene Positionen)")
    diff_head.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    diff_head.fill = header_fill
    ws.cell(row=diff_start, column=2).fill = header_fill
    diff_head.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[diff_start].height = 22

    diff_zeilen = [
        ("Abweichungsvolumen (abs., BETRAGSABWEICHUNG)", f"=F{row_abw}"),
        ("Toleranzvolumen (abs., MATCH_TOLERANZ)", f"=F{row_tol}"),
        ("Gesamt-Differenzvolumen", f"=SUM(B{diff_start + 1}:B{diff_start + 2})"),
    ]
    for offset, (label, formel) in enumerate(diff_zeilen, start=diff_start + 1):
        c1 = ws.cell(row=offset, column=1, value=label)
        c2 = ws.cell(row=offset, column=2, value=formel)
        ist_gesamt = label == "Gesamt-Differenzvolumen"
        c1.font = Font(name="Calibri", size=10, bold=ist_gesamt, color="1F4E78" if ist_gesamt else "1F1F1F")
        c2.font = Font(name="Calibri", size=10, bold=True, color=FARBE_WARN_FG if ist_gesamt else "1F1F1F")
        if ist_gesamt:
            c1.fill = gesamt_fill
            c2.fill = gesamt_fill
        c2.number_format = FORMAT_EUR
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="right", vertical="center")
        c1.border = rahmen
        c2.border = rahmen
        ws.row_dimensions[offset].height = 20

    # Abschnitt 4: Überfälligkeit (Aging) & Gegenpartei-Check
    extra_start = diff_start + len(diff_zeilen) + 2
    ws.merge_cells(start_row=extra_start, start_column=1, end_row=extra_start, end_column=2)
    extra_head = ws.cell(row=extra_start, column=1, value="Überfälligkeit & Gegenpartei-Check")
    extra_head.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    extra_head.fill = header_fill
    ws.cell(row=extra_start, column=2).fill = header_fill
    extra_head.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[extra_start].height = 22

    pruef_ref = f"${get_column_letter(SUMMARY_PRUEFDATUM_COL)}${SUMMARY_PRUEFDATUM_ROW}"
    extra_zeilen = [
        (
            "Offene Rechnungen überfällig (Anzahl)",
            f'=COUNTIFS({rng_status},"{STATUS_OFFEN_IN_BANK}",{rng_faellig},">0",{rng_faellig},"<"&{pruef_ref})',
            FORMAT_GANZZAHL,
            True,
        ),
        (
            "Überfälliges Volumen (EUR)",
            f'=SUMIFS({rng_re},{rng_status},"{STATUS_OFFEN_IN_BANK}",{rng_faellig},">0",{rng_faellig},"<"&{pruef_ref})',
            FORMAT_EUR,
            True,
        ),
        (
            "Offene Rechnungen noch nicht fällig (Anzahl)",
            f'=COUNTIFS({rng_status},"{STATUS_OFFEN_IN_BANK}",{rng_faellig},">="&{pruef_ref})',
            FORMAT_GANZZAHL,
            False,
        ),
        (
            "Noch nicht fälliges Volumen (EUR)",
            f'=SUMIFS({rng_re},{rng_status},"{STATUS_OFFEN_IN_BANK}",{rng_faellig},">="&{pruef_ref})',
            FORMAT_EUR,
            False,
        ),
        (
            "Matches mit abweichender Gegenpartei (Anzahl)",
            f'=COUNTIF({rng_gp_check},"{GP_ABWEICHUNG}")',
            FORMAT_GANZZAHL,
            True,
        ),
    ]
    for offset, (label, formel, num_fmt, hervorheben) in enumerate(extra_zeilen, start=extra_start + 1):
        c1 = ws.cell(row=offset, column=1, value=label)
        c2 = ws.cell(row=offset, column=2, value=formel)
        c1.font = Font(name="Calibri", size=10, color="1F1F1F")
        c2.font = Font(
            name="Calibri",
            size=10,
            bold=True,
            color=FARBE_WARN_FG if hervorheben else "1F4E78",
        )
        if hervorheben:
            c2.fill = warn_fill
        c2.number_format = num_fmt
        c1.alignment = Alignment(horizontal="left", vertical="center")
        c2.alignment = Alignment(horizontal="right", vertical="center")
        c1.border = rahmen
        c2.border = rahmen
        ws.row_dimensions[offset].height = 20

    # Transparenter Prüfhinweis
    hinweis_row = extra_start + len(extra_zeilen) + 2
    ws.merge_cells(start_row=hinweis_row, start_column=1, end_row=hinweis_row, end_column=6)
    hinweis = ws.cell(
        row=hinweis_row,
        column=1,
        value=(
            "Hinweis: Netto- und Abs.-Differenz werden für abgeglichene Paare "
            "(MATCH, MATCH_TOLERANZ, BETRAGSABWEICHUNG) berechnet. Einzelpositionen "
            "(OFFEN_IN_BANK, FEHLENDE_RECHNUNG, DUPLIKAT) stehen vollständig in "
            "Summe Rechnung bzw. Summe Bank. Alle KPIs unterhalb der Eingabeparameter "
            "sind dynamische Excel-Formeln (Neuberechnung beim Öffnen in Excel/Numbers)."
        ),
    )
    hinweis.font = Font(name="Calibri", size=9, italic=True, color="595959")
    hinweis.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[hinweis_row].height = 36

    breiten = {1: 56, 2: 20, 3: 22, 4: 22, 5: 22, 6: 22}
    for col_idx, width in breiten.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.freeze_panes = "A4"
    konfiguriere_drucklayout(ws)


def befuelle_tabellen_sheet(
    ws: Any,
    daten: Sequence[Dict[str, Any]],
    pruefdatum: dt.date,
    mit_klassifizierung: bool = False,
    markiere_ueberfaellig: bool = False,
) -> None:
    """Erstellt ein formatiertes Detail-Tabellenblatt mit Formeln, Umbruch und Autofilter."""
    rahmen = erstelle_rahmen()
    header_fill = PatternFill("solid", fgColor=FARBE_HEADER_BG)
    zebra_fill = PatternFill("solid", fgColor=FARBE_ZEBRA)
    warn_fill = PatternFill("solid", fgColor=FARBE_WARN_BG)
    overdue_fill = PatternFill("solid", fgColor=FARBE_OVERDUE_BG)

    spalten = ermittle_tabellen_spalten(mit_klassifizierung=mit_klassifizierung)
    col_map = spalten_buchstaben_map(spalten)

    # Kopfzeile
    for col_idx, (titel, _) in enumerate(spalten, start=1):
        cell = ws.cell(row=1, column=col_idx, value=titel)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
        cell.border = rahmen
    ws.row_dimensions[1].height = 24

    # Datenzeilen
    for row_idx, eintrag in enumerate(daten, start=2):
        bg_status, fg_status = STATUS_STYLES[eintrag["status"]]
        ist_zebra = row_idx % 2 == 1
        ist_ueberfaellig = (
            eintrag["status"] == STATUS_OFFEN_IN_BANK
            and eintrag["faelligkeitsdatum"] is not None
            and eintrag["faelligkeitsdatum"] < pruefdatum
        )

        s_ref = f"{col_map['status']}{row_idx}"
        f_ref = f"{col_map['faelligkeitsdatum']}{row_idx}"
        t_ref = f"{col_map['tage_ueberfaellig']}{row_idx}"

        for col_idx, (_, feld) in enumerate(spalten, start=1):
            if feld == "klassifizierung":
                wert: Any = (
                    "Wesentliche Abweichung"
                    if eintrag["status"] == STATUS_BETRAGSABWEICHUNG
                    else "Rundungstoleranz (≤ 0,05 €)"
                )
            elif feld == "tage_ueberfaellig":
                wert = (
                    f'=IF(AND({s_ref}="{STATUS_OFFEN_IN_BANK}",{f_ref}<>""),'
                    f'MAX(0,{SUMMARY_PRUEFDATUM_REF}-{f_ref}),"")'
                )
            elif feld == "ueberfaelligkeitsstatus":
                wert = (
                    f'=IF({t_ref}="","",IF({t_ref}=0,"Nicht fällig",'
                    f'IF({t_ref}<=14,"1–14 Tage überfällig",'
                    f'IF({t_ref}<=30,"15–30 Tage überfällig","> 30 Tage überfällig"))))'
                )
            else:
                wert = eintrag[feld]

            cell = ws.cell(row=row_idx, column=col_idx, value=wert)
            cell.border = rahmen
            cell.alignment = Alignment(vertical="center", horizontal="left")

            if feld == "status":
                cell.fill = PatternFill("solid", fgColor=bg_status)
                cell.font = Font(name="Calibri", size=10, bold=True, color=fg_status)
            elif feld == "klassifizierung":
                cell.font = Font(
                    name="Calibri",
                    size=10,
                    bold=eintrag["status"] == STATUS_BETRAGSABWEICHUNG,
                    color=fg_status,
                )
                if ist_zebra:
                    cell.fill = zebra_fill
            elif feld in ("rechnungsdatum", "faelligkeitsdatum", "buchungsdatum"):
                cell.font = Font(name="Calibri", size=10)
                cell.alignment = Alignment(vertical="center", horizontal="center")
                if wert is not None:
                    cell.number_format = FORMAT_DATUM
                if ist_zebra:
                    cell.fill = zebra_fill
            elif feld in ("tage_ueberfaellig", "ueberfaelligkeitsstatus"):
                if feld == "tage_ueberfaellig":
                    cell.alignment = Alignment(vertical="center", horizontal="right")
                    cell.number_format = FORMAT_GANZZAHL
                if markiere_ueberfaellig and ist_ueberfaellig:
                    cell.font = Font(name="Calibri", size=10, bold=True, color=FARBE_OVERDUE_FG)
                    cell.fill = overdue_fill
                else:
                    cell.font = Font(name="Calibri", size=10)
                    if ist_zebra:
                        cell.fill = zebra_fill
            elif feld == "gegenpartei_check":
                cell.alignment = Alignment(vertical="center", horizontal="center")
                if wert == GP_ABWEICHUNG:
                    cell.fill = warn_fill
                    cell.font = Font(name="Calibri", size=10, bold=True, color=FARBE_WARN_FG)
                elif wert == GP_OK:
                    cell.font = Font(name="Calibri", size=10, color=FARBE_OK_FG)
                    if ist_zebra:
                        cell.fill = zebra_fill
                else:
                    cell.font = Font(name="Calibri", size=10)
                    if ist_zebra:
                        cell.fill = zebra_fill
            elif feld in ("betrag_rechnung", "betrag_bank", "differenz"):
                cell.font = Font(name="Calibri", size=10)
                cell.alignment = Alignment(vertical="center", horizontal="right")
                if wert is not None:
                    cell.number_format = FORMAT_EUR
                if ist_zebra:
                    cell.fill = zebra_fill
            elif feld in ("bemerkung", "gegenpartei"):
                cell.font = Font(name="Calibri", size=10)
                cell.alignment = Alignment(vertical="center", horizontal="left", wrap_text=True)
                if ist_zebra:
                    cell.fill = zebra_fill
            else:
                cell.font = Font(name="Calibri", size=10)
                if ist_zebra:
                    cell.fill = zebra_fill

    # Autofilter und fixierte Kopfzeile
    ws.freeze_panes = "A2"
    letzte_spalte = get_column_letter(len(spalten))
    letzte_zeile = max(1, len(daten) + 1)
    ws.auto_filter.ref = f"A1:{letzte_spalte}{letzte_zeile}"

    # Spaltenbreiten bestimmen und Zeilenhoehen exakt anhand der Umbruchzeilen setzen
    breiten = passe_spaltenbreiten_an(ws, spalten)
    for row_idx, eintrag in enumerate(daten, start=2):
        zeilen_bemerkung = zaehle_umbruchzeilen(
            str(eintrag.get("bemerkung") or ""), breiten["bemerkung"]
        )
        zeilen_firma = zaehle_umbruchzeilen(
            str(eintrag.get("gegenpartei") or ""), breiten["gegenpartei"]
        )
        max_zeilen = max(1, zeilen_bemerkung, zeilen_firma)
        # Integer-Berechnung (~15 pt pro Zeile + 6 pt Puffer, mind. 19 pt) ohne float
        ws.row_dimensions[row_idx].height = max(19, max_zeilen * 15 + 6)

    konfiguriere_drucklayout(ws)


def schreibe_excel_report(
    pfad: Path,
    ergebnisse: Sequence[Dict[str, Any]],
    summary: Dict[str, Any],
) -> None:
    """Erstellt die formatierte Excel-Arbeitsmappe mit allen 6 Reitern."""
    pfad.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    # Excel/Numbers berechnen beim Oeffnen alle dynamischen Formeln neu
    wb.calculation.fullCalcOnLoad = True

    pruefdatum = summary["pruefdatum"]

    ws_summary = wb.active
    ws_summary.title = "Summary"
    befuelle_summary_sheet(ws_summary, summary, anz_ergebnisse=len(ergebnisse))

    ws_gesamt = wb.create_sheet("Gesamtuebersicht")
    befuelle_tabellen_sheet(ws_gesamt, ergebnisse, pruefdatum=pruefdatum)

    # Wesentliche Abweichungen zuerst, Rundungstoleranzen separat gekennzeichnet darunter
    abweichungen = [
        e for e in ergebnisse if e["status"] == STATUS_BETRAGSABWEICHUNG
    ] + [
        e for e in ergebnisse if e["status"] == STATUS_MATCH_TOLERANZ
    ]
    ws_abweichungen = wb.create_sheet("Abweichungen")
    befuelle_tabellen_sheet(
        ws_abweichungen, abweichungen, pruefdatum=pruefdatum, mit_klassifizierung=True
    )

    ws_offen = wb.create_sheet("Offen_in_Bank")
    befuelle_tabellen_sheet(
        ws_offen,
        [e for e in ergebnisse if e["status"] == STATUS_OFFEN_IN_BANK],
        pruefdatum=pruefdatum,
        markiere_ueberfaellig=True,
    )

    ws_fehlend = wb.create_sheet("Fehlende_Rechnung")
    befuelle_tabellen_sheet(
        ws_fehlend,
        [e for e in ergebnisse if e["status"] == STATUS_FEHLENDE_RECHNUNG],
        pruefdatum=pruefdatum,
    )

    ws_duplikate = wb.create_sheet("Duplikate")
    befuelle_tabellen_sheet(
        ws_duplikate,
        [e for e in ergebnisse if e["status"] == STATUS_DUPLIKAT],
        pruefdatum=pruefdatum,
    )

    wb.save(pfad)


def main() -> None:
    """Koordiniert Laden, Validieren, Abgleichen, Konsolenausgabe und Excel-Export."""
    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    try:
        rechnungen = lade_rechnungen(RECHNUNGEN_PFAD)
        bank_umsaetze = lade_bank_umsaetze(BANK_PFAD)
    except (FileNotFoundError, ValueError) as exc:
        print(f"Abbruch bei CSV-Prüfung:\n{exc}", file=sys.stderr)
        sys.exit(1)

    ergebnisse = gleiche_ab(rechnungen, bank_umsaetze, toleranz=TOLERANZ_EUR)
    summary = berechne_summary(
        ergebnisse=ergebnisse,
        anz_rechnungen=len(rechnungen),
        anz_bank=len(bank_umsaetze),
        toleranz=TOLERANZ_EUR,
        pruefdatum=dt.date.today(),
    )

    gib_konsolen_zusammenfassung_aus(summary)
    schreibe_excel_report(REPORT_PFAD, ergebnisse, summary)
    print(f"Excel-Prüfbericht gespeichert unter: {REPORT_PFAD}")


if __name__ == "__main__":
    main()
