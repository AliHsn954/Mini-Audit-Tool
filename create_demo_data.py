"""Erzeugt bei jedem Aufruf neue zufaellige Demo-CSV-Dateien fuer das Mini-Audit Abstimmungs-Tool.

Es werden immer exakt zwei Dateien in input/ ueberschrieben:
  - input/rechnungen.csv
  - input/bank_umsaetze.csv

Alle erzeugten Daten sind vollstaendig synthetisch und dienen ausschliesslich
zu Test-, Lern- und Demonstrationszwecken.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import random
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Set, Tuple

# Zentrale CSV-Einstellungen (identisch zu reconcile.py)
CSV_TRENNZEICHEN = ";"
CSV_ENCODING = "utf-8-sig"  # UTF-8 mit BOM verhindert Umlautfehler in Excel

# Exakte Spaltennamen (Vertrag zwischen Generator und Abgleich-Skript)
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

BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "input"
RECHNUNGEN_PFAD = INPUT_DIR / "rechnungen.csv"
BANK_PFAD = INPUT_DIR / "bank_umsaetze.csv"

# Pool fiktiver DACH-Firmennamen (ohne Sonderzeichen-Probleme)
FIRMEN_POOL = [
    "Alpenbau GmbH",
    "Nordstern Logistik AG",
    "Helvetia Digital AG",
    "Isarwerk Technik GmbH",
    "Rheinland Energie GmbH",
    "Donau Handel KG",
    "Suedlicht Media GmbH",
    "Bergmann Maschinenbau GmbH",
    "Alster Consulting GmbH",
    "Mainstadt Pharma AG",
    "Voralpen Food GmbH",
    "Elbe Packaging GmbH",
    "Tiroler Holzwerke GmbH",
    "Weser Metalltechnik AG",
    "Neckar Solar GmbH",
    "Spree Cloud Services GmbH",
    "Bodensee Tourismus AG",
    "Wien Office Solutions GmbH",
    "Koenig Textil GmbH",
    "Hanseat Baustoffe AG",
    "Zuerich Analytics AG",
    "Pfalz Agrar GmbH",
    "Schwarzwald Elektronik GmbH",
    "Franken Stahlbau AG",
    "Taunus Beratung GmbH",
    "Salzburg Handel GmbH",
    "Bremen Reederei AG",
    "Mittelrhein Wein KG",
    "Graz Automotive GmbH",
    "Leipzig Druckerei GmbH",
    "Ruhrgebiet Service GmbH",
    "Linz Systemhaus GmbH",
    "Basel Biotec AG",
    "Bern Immobilien AG",
    "Dresden Optik GmbH",
    "Koeln Mobility GmbH",
    "Muenchen Finanzen AG",
    "Stuttgart Sensorik GmbH",
    "Hannover Industrie AG",
    "Innsbruck Bergbahnen GmbH",
]

BESCHREIBUNGEN_POOL = [
    "Beratungsleistung Q4",
    "Prozessanalyse Lager",
    "Reporting-Workshop",
    "Wartungspauschale Monat",
    "Compliance-Review",
    "Monatslizenz Buchhaltung",
    "Kampagnenauswertung",
    "Abschlusspruefung Vorarbeit",
    "Budgetplanung Folgejahr",
    "Steuer-Dokumentation",
    "Datenmigration Export",
    "Kostenstellen-Schulung",
    "Inventur-Unterstuetzung",
    "KPI-Dashboard Setup",
    "Forecast-Modell",
    "Audit-Log-Einrichtung",
    "Jahresplanung Finanzen",
    "Belegpruefung Monat",
    "Sonderprojekt Einkauf",
    "Liquiditaetsplanung",
    "Transfer-Pricing-Review",
    "USt-Check Quartal",
    "Projektphase 1",
    "Systemeinfuehrung",
    "Kurzanalyse Controlling",
    "Monatsreporting",
    "Jahresabschluss-Support",
    "E-Rechnungs-Check",
    "Konzernreporting",
    "Nachkalkulation Quartal",
]

NEGATIV_BUCHUNGEN = [
    ("Musterbank AG", "Kontofuehrungsgebuehr"),
    ("Kunde Erstattung GmbH", "Ruecklastschrift"),
    ("Zahlungsdienst DACH GmbH", "Storno Rueckerstattung"),
    ("Alpenbank AG", "Transaktionsgebuehren"),
]

HOSTING_DUPLIKAT_FIRMEN = [
    ("Cloud Hosting DE GmbH", "Lastschrift Hosting Paket"),
    ("Rechenzentrum Sued GmbH", "Doppelabbuchung Servermiete"),
    ("Office Software Cloud AG", "Doppelte Monatsgebuehr"),
]


def formatiere_betrag_de(betrag: Decimal) -> str:
    """Formatiert ein Decimal exakt als deutschen Betrag (z. B. 1.234,56)."""
    gerundet = betrag.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    vorzeichen = "-" if gerundet < 0 else ""
    betrag_text = f"{abs(gerundet):,.2f}"
    de_text = betrag_text.replace(",", "_").replace(".", ",").replace("_", ".")
    return f"{vorzeichen}{de_text}"


def formatiere_datum_de(datum: dt.date) -> str:
    """Formatiert ein Datum im deutschen Format TT.MM.JJJJ."""
    return datum.strftime("%d.%m.%Y")


def zufalls_betrag_eur(rng: random.Random, min_cent: int, max_cent: int) -> Decimal:
    """Erzeugt einen exakten Euro-Betrag aus Ganzzahl-Cent (strikt ohne float)."""
    cents = rng.randint(min_cent, max_cent)
    return (Decimal(cents) / Decimal("100")).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP
    )


def unsaubere_rechnungsnummer(rng: random.Random, re_nr: str) -> str:
    """Verfremdet Gross-/Kleinschreibung und Randleerzeichen fuer Normalisierungstests."""
    variante = rng.choice(["lower", "spaces", "title_spaces", "upper_spaces"])
    if variante == "lower":
        return re_nr.lower()
    if variante == "spaces":
        return f"  {re_nr} "
    if variante == "title_spaces":
        return f"{re_nr.capitalize()}  "
    return f" {re_nr}  "


def ziehe_eindeutige_kombi(
    rng: random.Random,
    verwendet: Set[Tuple[str, dt.date, Decimal]],
    datum_basis: dt.date,
    min_offset: int,
    max_offset: int,
    min_cent: int,
    max_cent: int,
) -> Tuple[str, dt.date, Decimal]:
    """Liefert eine noch unbenutzte (Firma, Datum, Betrag)-Kombination.

    So wird verhindert, dass zufaellige Normalfaelle unbeabsichtigt als Duplikat gelten.
    """
    for _ in range(200):
        firma = rng.choice(FIRMEN_POOL)
        datum = datum_basis + dt.timedelta(days=rng.randint(min_offset, max_offset))
        betrag = zufalls_betrag_eur(rng, min_cent, max_cent)
        key = (firma.lower(), datum, betrag)
        if key not in verwendet:
            verwendet.add(key)
            return firma, datum, betrag
    raise RuntimeError("Konnte keine eindeutige Demo-Datenkombination erzeugen.")


def baue_zahlendreher(betrag: Decimal, rng: random.Random) -> Decimal:
    """Erzeugt eine plausible Zahlendreher-/Abweichungszahlung ungleich Betrag."""
    vorkomma = int(betrag)
    ziffern = list(str(vorkomma))
    if len(ziffern) >= 2 and ziffern[-1] != ziffern[-2]:
        ziffern[-1], ziffern[-2] = ziffern[-2], ziffern[-1]
        gedreht = Decimal("".join(ziffern)) + (betrag - Decimal(vorkomma))
        if abs(gedreht - betrag) > Decimal("1.00"):
            return gedreht.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    delta = zufalls_betrag_eur(rng, 2500, 15000)
    return (betrag + delta).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def schreibe_csv(pfad: Path, spalten: Sequence[str], zeilen: Iterable[Dict[str, str]]) -> int:
    """Ueberschreibt eine deutsche CSV-Datei vollstaendig im Modus 'w'."""
    pfad.parent.mkdir(parents=True, exist_ok=True)
    anzahl = 0
    # newline="" verhindert doppelte Leerzeilen durch das csv-Modul
    with pfad.open("w", encoding=CSV_ENCODING, newline="") as datei:
        writer = csv.DictWriter(
            datei,
            fieldnames=spalten,
            delimiter=CSV_TRENNZEICHEN,
            extrasaction="raise",
        )
        writer.writeheader()
        for zeile in zeilen:
            writer.writerow(zeile)
            anzahl += 1
    return anzahl


def generiere_demo_daten(
    seed: Optional[int] = None,
) -> Tuple[List[Dict[str, str]], List[Dict[str, str]], Dict[str, int]]:
    """Erzeugt zufaellige Rechnungs- und Bankdaten mit garantierter Testfall-Abdeckung."""
    # Ohne Seed nutzt Random() echte System-Entropie -> jeder Lauf liefert neue Daten
    rng = random.Random(seed)
    heute = dt.date.today()
    jahr = heute.year

    anz_match = rng.randint(14, 22)
    anz_toleranz = rng.randint(2, 5)
    anz_abweichung = rng.randint(3, 6)
    anz_offen = rng.randint(3, 6)
    anz_fehlend = rng.randint(2, 5)

    rechnungen: List[Dict[str, str]] = []
    bank_eintraege: List[Dict[str, object]] = []
    verwendete_re_kombis: Set[Tuple[str, dt.date, Decimal]] = set()
    verwendete_bk_kombis: Set[Tuple[str, dt.date, Decimal]] = set()

    naechste_re_nr = 1
    gepaarte_bank_indizes: List[int] = []

    def hole_re_nr() -> str:
        nonlocal naechste_re_nr
        nr = f"RE-{jahr}-{naechste_re_nr:03d}"
        naechste_re_nr += 1
        return nr

    def fuege_rechnung_hinzu(
        re_nr: str,
        re_datum: dt.date,
        faellig: dt.date,
        firma: str,
        betrag: Decimal,
        beschreibung: str,
    ) -> None:
        rechnungen.append(
            {
                "rechnungsnummer": re_nr,
                "rechnungsdatum": formatiere_datum_de(re_datum),
                "faelligkeitsdatum": formatiere_datum_de(faellig),
                "gegenpartei": firma,
                "betrag_eur": formatiere_betrag_de(betrag),
                "beschreibung": beschreibung,
            }
        )

    def fuege_bank_hinzu(
        buchungsdatum: dt.date,
        firma: str,
        re_nr: str,
        betrag: Decimal,
        zweck: str,
    ) -> int:
        bank_eintraege.append(
            {
                "buchungsdatum": buchungsdatum,
                "gegenpartei": firma,
                "rechnungsnummer": re_nr,
                "betrag_eur": betrag,
                "verwendungszweck": zweck,
            }
        )
        return len(bank_eintraege) - 1

    # --- 1. Exakte Matches (einige mit absichtlich unsauberer Rechnungsnr. in der Bank) ---
    unsaubere_indizes = set(rng.sample(range(anz_match), k=min(4, max(2, anz_match // 5))))
    for i in range(anz_match):
        re_nr = hole_re_nr()
        firma, re_datum, betrag = ziehe_eindeutige_kombi(
            rng, verwendete_re_kombis, heute, -45, -10, 45000, 750000
        )
        faellig = re_datum + dt.timedelta(days=14)
        beschreibung = rng.choice(BESCHREIBUNGEN_POOL)
        fuege_rechnung_hinzu(re_nr, re_datum, faellig, firma, betrag, beschreibung)

        buchungsdatum = min(heute, re_datum + dt.timedelta(days=rng.randint(3, 12)))
        bk_key = (firma.lower(), buchungsdatum, betrag)
        verwendete_bk_kombis.add(bk_key)
        bank_re_nr = unsaubere_rechnungsnummer(rng, re_nr) if i in unsaubere_indizes else re_nr
        zweck = f"Zahlung {bank_re_nr.strip()}"
        b_idx = fuege_bank_hinzu(buchungsdatum, firma, bank_re_nr, betrag, zweck)
        gepaarte_bank_indizes.append(b_idx)

    # --- 2. Rundungsdifferenzen innerhalb Toleranz ([-0,05 .. +0,05], ungleich 0,00) ---
    tol_cents_optionen = [-5, -4, -3, -2, -1, 1, 2, 3, 4, 5]
    for _ in range(anz_toleranz):
        re_nr = hole_re_nr()
        firma, re_datum, betrag = ziehe_eindeutige_kombi(
            rng, verwendete_re_kombis, heute, -40, -10, 50000, 500000
        )
        faellig = re_datum + dt.timedelta(days=14)
        fuege_rechnung_hinzu(re_nr, re_datum, faellig, firma, betrag, rng.choice(BESCHREIBUNGEN_POOL))

        diff_cent = rng.choice(tol_cents_optionen)
        bank_betrag = (betrag + Decimal(diff_cent) / Decimal("100")).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP
        )
        buchungsdatum = min(heute, re_datum + dt.timedelta(days=rng.randint(4, 14)))
        verwendete_bk_kombis.add((firma.lower(), buchungsdatum, bank_betrag))
        b_idx = fuege_bank_hinzu(buchungsdatum, firma, re_nr, bank_betrag, f"Zahlung {re_nr} Rundung")
        gepaarte_bank_indizes.append(b_idx)

    # --- 3. Echte Betragsabweichungen (Mix: Teilzahlung, 2 % Skonto, Zahlendreher, Bankspesen) ---
    abweichungs_arten = ["teilzahlung", "skonto", "zahlendreher", "spesen"]
    rng.shuffle(abweichungs_arten)
    for i in range(anz_abweichung):
        art = abweichungs_arten[i % len(abweichungs_arten)]
        re_nr = hole_re_nr()
        firma, re_datum, betrag = ziehe_eindeutige_kombi(
            rng, verwendete_re_kombis, heute, -40, -10, 90000, 650000
        )
        faellig = re_datum + dt.timedelta(days=14)
        fuege_rechnung_hinzu(re_nr, re_datum, faellig, firma, betrag, rng.choice(BESCHREIBUNGEN_POOL))

        if art == "teilzahlung":
            abzug = zufalls_betrag_eur(rng, 20000, int(betrag * Decimal("50")))
            bank_betrag = (betrag - abzug).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            zweck = f"Teilzahlung {re_nr}"
        elif art == "skonto":
            skonto = (betrag * Decimal("2") / Decimal("100")).quantize(
                Decimal("0.01"), rounding=ROUND_HALF_UP
            )
            bank_betrag = (betrag - skonto).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            zweck = f"{re_nr} abzgl. 2% Skonto"
        elif art == "zahlendreher":
            bank_betrag = baue_zahlendreher(betrag, rng)
            zweck = f"{re_nr} Zahlendreher"
        else:
            spesen = zufalls_betrag_eur(rng, 800, 2900)
            bank_betrag = (betrag - spesen).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            zweck = f"{re_nr} abzgl. Bankspesen"

        buchungsdatum = min(heute, re_datum + dt.timedelta(days=rng.randint(4, 15)))
        verwendete_bk_kombis.add((firma.lower(), buchungsdatum, bank_betrag))
        b_idx = fuege_bank_hinzu(buchungsdatum, firma, re_nr, bank_betrag, zweck)
        gepaarte_bank_indizes.append(b_idx)

    # --- 4b-Testfall: Mindestens 1 Gegenpartei-Abweichung unter den Matches garantieren ---
    anz_gp_abweichungen = rng.randint(1, min(3, len(gepaarte_bank_indizes)))
    for b_idx in rng.sample(gepaarte_bank_indizes, k=anz_gp_abweichungen):
        aktuelle_firma = str(bank_eintraege[b_idx]["gegenpartei"])
        buchungsdatum = bank_eintraege[b_idx]["buchungsdatum"]
        bank_betrag = bank_eintraege[b_idx]["betrag_eur"]
        assert isinstance(buchungsdatum, dt.date) and isinstance(bank_betrag, Decimal)

        # Alten Schluessel freigeben, damit bei erneuter Belegung keine falsche Sperre entsteht
        verwendete_bk_kombis.discard((aktuelle_firma.lower(), buchungsdatum, bank_betrag))
        kandidaten = [
            f
            for f in FIRMEN_POOL
            if f.lower() != aktuelle_firma.lower()
            and (f.lower(), buchungsdatum, bank_betrag) not in verwendete_bk_kombis
        ]
        if not kandidaten:
            raise RuntimeError(
                "Keine kollisionsfreie Gegenpartei fuer den Gegenpartei-Check-Testfall verfuegbar."
            )

        neue_firma = rng.choice(kandidaten)
        bank_eintraege[b_idx]["gegenpartei"] = neue_firma
        verwendete_bk_kombis.add((neue_firma.lower(), buchungsdatum, bank_betrag))

    # --- 4. Offene Rechnungen (garantiert ueberfaellige UND noch nicht faellige) ---
    anz_ueberfaellig = rng.randint(max(1, anz_offen // 2), anz_offen - 1)
    # Aging-Buckets abdecken, wenn genuegend ueberfaellige Rechnungen erzeugt werden
    for i in range(anz_offen):
        re_nr = hole_re_nr()
        firma = rng.choice(FIRMEN_POOL)
        betrag = zufalls_betrag_eur(rng, 55000, 480000)
        if i < anz_ueberfaellig:
            if i == 0:
                tage_ueber = rng.randint(5, 14)
            elif i == 1:
                tage_ueber = rng.randint(15, 30)
            else:
                tage_ueber = rng.randint(31, 45)
            faellig = heute - dt.timedelta(days=tage_ueber)
            re_datum = faellig - dt.timedelta(days=14)
        else:
            faellig = heute + dt.timedelta(days=rng.randint(3, 21))
            re_datum = faellig - dt.timedelta(days=14)

        while (firma.lower(), re_datum, betrag) in verwendete_re_kombis:
            betrag += Decimal("1.00")
        verwendete_re_kombis.add((firma.lower(), re_datum, betrag))
        fuege_rechnung_hinzu(re_nr, re_datum, faellig, firma, betrag, rng.choice(BESCHREIBUNGEN_POOL))

    # --- 5. Bankumsaetze ohne Rechnung (mind. 1 negativer Betrag garantiert) ---
    neg_firma, neg_zweck = rng.choice(NEGATIV_BUCHUNGEN)
    neg_betrag = -zufalls_betrag_eur(rng, 1990, 58000)
    neg_datum = heute - dt.timedelta(days=rng.randint(1, 20))
    verwendete_bk_kombis.add((neg_firma.lower(), neg_datum, neg_betrag))
    fuege_bank_hinzu(neg_datum, neg_firma, "", neg_betrag, f"{neg_zweck} {heute.month:02d}/{jahr}")

    unbekannt_zaehler = 991
    for _ in range(anz_fehlend - 1):
        typ = rng.choice(["ohne_nr", "unbekannte_nr", "negativ"])
        if typ == "negativ":
            f_name, f_zweck = rng.choice(NEGATIV_BUCHUNGEN)
            b_betrag = -zufalls_betrag_eur(rng, 1500, 35000)
            b_re_nr = ""
            b_zweck = f"{f_zweck} Sonstiges"
        elif typ == "unbekannte_nr":
            f_name = rng.choice(FIRMEN_POOL)
            b_betrag = zufalls_betrag_eur(rng, 35000, 290000)
            b_re_nr = f"RE-{jahr}-{unbekannt_zaehler}"
            unbekannt_zaehler += 1
            b_zweck = f"Zahlung {b_re_nr}"
        else:
            f_name = "Unbekannter Auftraggeber"
            b_betrag = zufalls_betrag_eur(rng, 40000, 220000)
            b_re_nr = ""
            b_zweck = "Abschlagszahlung ohne Angabe"

        b_datum = heute - dt.timedelta(days=rng.randint(1, 25))
        while (f_name.lower(), b_datum, b_betrag) in verwendete_bk_kombis:
            b_betrag += Decimal("1.00")
        verwendete_bk_kombis.add((f_name.lower(), b_datum, b_betrag))
        fuege_bank_hinzu(b_datum, f_name, b_re_nr, b_betrag, b_zweck)

    # --- 6a. Duplikat-Testfall: identische Rechnungsnummer (2x gebucht) + 1 Bankzahlung ---
    dup_re_nr = hole_re_nr()
    dup_firma, dup_datum, dup_betrag = ziehe_eindeutige_kombi(
        rng, verwendete_re_kombis, heute, -20, -4, 90000, 320000
    )
    dup_faellig = dup_datum + dt.timedelta(days=14)
    dup_beschr = rng.choice(BESCHREIBUNGEN_POOL)
    fuege_rechnung_hinzu(dup_re_nr, dup_datum, dup_faellig, dup_firma, dup_betrag, dup_beschr)
    fuege_rechnung_hinzu(
        unsaubere_rechnungsnummer(rng, dup_re_nr),
        dup_datum,
        dup_faellig,
        dup_firma,
        dup_betrag,
        f"{dup_beschr} (Doppelbuchung)",
    )
    dup_bk_datum = min(heute, dup_datum + dt.timedelta(days=rng.randint(2, 6)))
    verwendete_bk_kombis.add((dup_firma.lower(), dup_bk_datum, dup_betrag))
    fuege_bank_hinzu(dup_bk_datum, dup_firma, dup_re_nr, dup_betrag, f"Zahlung {dup_re_nr}")

    # --- 6b. Duplikat-Testfall: unterschiedliche Rechnungsnr., identische (Firma, Datum, Betrag) ---
    dup2_nr_a = hole_re_nr()
    dup2_nr_b = hole_re_nr()
    dup2_firma, dup2_datum, dup2_betrag = ziehe_eindeutige_kombi(
        rng, verwendete_re_kombis, heute, -25, -5, 80000, 290000
    )
    dup2_faellig = dup2_datum + dt.timedelta(days=14)
    dup2_beschr = rng.choice(BESCHREIBUNGEN_POOL)
    fuege_rechnung_hinzu(dup2_nr_a, dup2_datum, dup2_faellig, dup2_firma, dup2_betrag, dup2_beschr)
    fuege_rechnung_hinzu(
        dup2_nr_b, dup2_datum, dup2_faellig, dup2_firma, dup2_betrag, f"{dup2_beschr} (zweite Belegnr.)"
    )

    # --- 6c. Duplikat-Testfall: doppelte identische Bankbuchung ---
    host_firma, host_zweck = rng.choice(HOSTING_DUPLIKAT_FIRMEN)
    host_betrag = -zufalls_betrag_eur(rng, 4900, 39900)
    host_datum = heute - dt.timedelta(days=rng.randint(1, 12))
    while (host_firma.lower(), host_datum, host_betrag) in verwendete_bk_kombis:
        host_betrag -= Decimal("1.00")
    verwendete_bk_kombis.add((host_firma.lower(), host_datum, host_betrag))
    fuege_bank_hinzu(host_datum, host_firma, "", host_betrag, host_zweck)
    fuege_bank_hinzu(host_datum, host_firma, "", host_betrag, host_zweck)

    # Bank-IDs sauber chronologisch vergeben
    bank_eintraege.sort(key=lambda b: (b["buchungsdatum"], str(b["gegenpartei"]), str(b["rechnungsnummer"])))
    bank_zeilen: List[Dict[str, str]] = []
    for idx, b in enumerate(bank_eintraege, start=1):
        b_datum = b["buchungsdatum"]
        b_betrag = b["betrag_eur"]
        assert isinstance(b_datum, dt.date) and isinstance(b_betrag, Decimal)
        bank_zeilen.append(
            {
                "bank_id": f"BK-{jahr}-{idx:03d}",
                "buchungsdatum": formatiere_datum_de(b_datum),
                "gegenpartei": str(b["gegenpartei"]),
                "rechnungsnummer": str(b["rechnungsnummer"]),
                "betrag_eur": formatiere_betrag_de(b_betrag),
                "verwendungszweck": str(b["verwendungszweck"]),
            }
        )

    statistik = {
        "MATCH": anz_match,
        "MATCH_TOLERANZ": anz_toleranz,
        "BETRAGSABWEICHUNG": anz_abweichung,
        "OFFEN_IN_BANK": anz_offen,
        "OFFEN_UEBERFAELLIG": anz_ueberfaellig,
        "OFFEN_NICHT_FAELLIG": anz_offen - anz_ueberfaellig,
        "FEHLENDE_RECHNUNG": anz_fehlend,
        "DUPLIKAT_ZEILEN": 7,  # 2x Rechnungsnr. + 1x Bank + 2x Kombi Rechnung + 2x Kombi Bank
        "GEGENPARTEI_ABWEICHUNG": anz_gp_abweichungen,
    }
    return rechnungen, bank_zeilen, statistik


def parse_args() -> argparse.Namespace:
    """Liest das optionale Debug-Argument --seed ein."""
    parser = argparse.ArgumentParser(
        description="Erzeugt neue zufaellige Demo-CSVs fuer das Mini-Audit Abstimmungs-Tool."
    )
    parser.add_argument(
        "--seed",
        type=int,
        default=None,
        help="Optionaler Seed nur zum reproduzierbaren Debuggen (Standard: immer neu zufaellig).",
    )
    return parser.parse_args()


def main() -> None:
    """Erzeugt frische Demo-CSVs und ueberschreibt immer exakt die zwei Dateien in input/."""
    args = parse_args()
    rechnungen, bank_umsaetze, stats = generiere_demo_daten(seed=args.seed)

    anz_rechnungen = schreibe_csv(RECHNUNGEN_PFAD, RECHNUNG_SPALTEN, rechnungen)
    anz_bank = schreibe_csv(BANK_PFAD, BANK_SPALTEN, bank_umsaetze)

    print("Mini-Audit Abstimmungs-Tool – Neue synthetische Demo-Daten erzeugt:")
    print(f"  - {RECHNUNGEN_PFAD.name}: {anz_rechnungen} Rechnungen ({RECHNUNGEN_PFAD})")
    print(f"  - {BANK_PFAD.name}: {anz_bank} Bankumsaetze ({BANK_PFAD})")
    print("Erzeugte Fallverteilung (Vorschau zur Gegenpruefung):")
    print(f"  - MATCH                  : {stats['MATCH']}")
    print(f"  - MATCH_TOLERANZ         : {stats['MATCH_TOLERANZ']}")
    print(f"  - BETRAGSABWEICHUNG      : {stats['BETRAGSABWEICHUNG']}")
    print(
        f"  - OFFEN_IN_BANK          : {stats['OFFEN_IN_BANK']} "
        f"(davon {stats['OFFEN_UEBERFAELLIG']} ueberfaellig, {stats['OFFEN_NICHT_FAELLIG']} nicht faellig)"
    )
    print(f"  - FEHLENDE_RECHNUNG      : {stats['FEHLENDE_RECHNUNG']}")
    print(f"  - DUPLIKAT (Zeilen)      : {stats['DUPLIKAT_ZEILEN']}")
    print(f"  - Gegenpartei-Abweichung : {stats['GEGENPARTEI_ABWEICHUNG']}")
    if args.seed is not None:
        print(f"  (Debug-Seed verwendet: {args.seed})")


if __name__ == "__main__":
    main()
