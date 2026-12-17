"""
Datensatz-Vergleich: Produktivserver (_01) gegen Testserver (_02)

Sucht im Datenordner (Standard: <Projektordner>/datasets) alle Dateipaare
    <Name>_01.xlsx  /  01_<Name>.xlsx  /  _01<Name>.xlsx   (Produktiv)
    <Name>_02.xlsx  /  02_<Name>.xlsx  /  _02<Name>.xlsx   (Test)
und vergleicht sie Zelle für Zelle. Zeilen werden über die Bezeichnung in
Spalte A zugeordnet, Spalten über die Überschrift in Zeile 1. Dadurch dürfen
die Dateien unterschiedlich viele Zeilen haben oder anders sortiert sein.

Ergebnis:
  * Zusammenfassung in der Konsole
  * Excel-Bericht pro Paar im Ausgabeordner (Standard: <Projektordner>/ergebnisse)

Aufruf:
    .venv\\Scripts\\python.exe vergleich.py
    .venv\\Scripts\\python.exe vergleich.py --toleranz 0 --leer-gleich-null
"""

from __future__ import annotations

import argparse
import math
import re
import sys
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

# --------------------------------------------------------------------------
# Einstellungen
# --------------------------------------------------------------------------
PROJEKT_ORDNER = Path(__file__).resolve().parent
STANDARD_DATEN_ORDNER = "datasets"
STANDARD_AUSGABE_ORDNER = "ergebnisse"
UNTERORDNER_IDENTISCH = "identisch"        # ergebnisse/identisch
UNTERORDNER_UNTERSCHIEDE = "unterschiede"  # ergebnisse/unterschiede

# Kennung im Dateinamen, als Suffix (<Name>_01) oder Präfix (01_<Name>, _01<Name>)
KENNUNG_PROD = "01"
KENNUNG_TEST = "02"
DATEI_ENDUNGEN = (".xlsx", ".xlsm")

KOPFZEILE = 1          # Zeile mit den Spaltenüberschriften
SCHLUESSEL_SPALTE = 1  # Spalte mit der Zeilenbezeichnung (A)

# Zahlen gelten als gleich, wenn |Test - Prod| <= Toleranz.
# 1e-9 fängt jede fachlich relevante Nachkomma-Abweichung, ignoriert aber
# reines Gleitkomma-Rauschen (z. B. 0.30000000000000004 statt 0.3).
STANDARD_TOLERANZ = 1e-9

MAX_KOMMENTARE = 10_000  # Kommentare in den markierten Blättern begrenzen

# Farben für den Bericht
FARBE_KOPF = PatternFill("solid", fgColor="1F3864")
FARBE_KOPF_HELL = PatternFill("solid", fgColor="D9E1F2")
FARBE_KOPF_PROD = PatternFill("solid", fgColor="2F5597")
FARBE_KOPF_TEST = PatternFill("solid", fgColor="548235")
FARBE_DIFF = PatternFill("solid", fgColor="F8CBAD")
FARBE_FEHLT = PatternFill("solid", fgColor="FFE699")
FARBE_OK = PatternFill("solid", fgColor="C6EFCE")
SCHRIFT_KOPF = Font(bold=True, color="FFFFFF")
SCHRIFT_FETT = Font(bold=True)
SCHRIFT_TITEL = Font(bold=True, size=14)
SCHRIFT_LINK = Font(color="0563C1", underline="single")


# --------------------------------------------------------------------------
# Datenmodell
# --------------------------------------------------------------------------
@dataclass
class Blatt:
    """Ein eingelesenes Tabellenblatt mit Original-Zellpositionen."""

    name: str
    werte: dict[tuple[int, int], object]
    formate: dict[tuple[int, int], str]
    max_zeile: int
    max_spalte: int
    spalten: dict[str, int] = field(default_factory=dict)  # Name -> Spaltennr.
    zeilen: dict[str, int] = field(default_factory=dict)   # Schlüssel -> Zeilennr.

    def wert(self, zeile: str, spalte: str):
        return self.werte.get((self.zeilen[zeile], self.spalten[spalte]))

    def adresse(self, zeile: str, spalte: str) -> str:
        return f"{get_column_letter(self.spalten[spalte])}{self.zeilen[zeile]}"


@dataclass
class Differenz:
    zeile: str
    spalte: str
    zelle_prod: str
    zelle_test: str
    wert_prod: object
    wert_test: object
    art: str
    delta: float | None = None
    delta_rel: float | None = None
    groessenordnung: str = ""
    # Position in der jeweiligen Originaldatei (kann abweichen, wenn Zeilen/Spalten fehlen)
    zeile_prod: int = 0
    spalte_prod: str = ""
    zeile_test: int = 0
    spalte_test: str = ""

    @property
    def verschoben(self) -> bool:
        return (self.zeile_prod, self.spalte_prod) != (self.zeile_test, self.spalte_test)


@dataclass
class BlattErgebnis:
    prod: Blatt
    test: Blatt
    gemeinsame_zeilen: list[str]
    gemeinsame_spalten: list[str]
    nur_prod_zeilen: list[str]
    nur_test_zeilen: list[str]
    nur_prod_spalten: list[str]
    nur_test_spalten: list[str]
    differenzen: list[Differenz]
    verglichene_zellen: int

    @property
    def identisch(self) -> bool:
        return not (
            self.differenzen
            or self.nur_prod_zeilen
            or self.nur_test_zeilen
            or self.nur_prod_spalten
            or self.nur_test_spalten
        )


@dataclass
class PaarErgebnis:
    name: str
    datei_prod: Path
    datei_test: Path
    blaetter: list[BlattErgebnis]
    hinweise: list[str]

    @property
    def identisch(self) -> bool:
        return all(b.identisch for b in self.blaetter) and not self.hinweise


# --------------------------------------------------------------------------
# Einlesen
# --------------------------------------------------------------------------
def ist_leer(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def normalisiere_schluessel(v) -> str:
    """'+ 001 mHmK / ganz' -> '001 mHmK / ganz', '-  Grand Total' -> 'Grand Total'.

    Das +/- vorne ist nur das Auf-/Zuklappen-Symbol aus dem Export.
    """
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    text = str(v).strip()
    text = re.sub(r"^[+\-]\s+", "", text)
    return re.sub(r"\s+", " ", text).strip()


def eindeutig(name: str, vorhandene: dict) -> str:
    if name not in vorhandene:
        return name
    n = 2
    while f"{name} ({n})" in vorhandene:
        n += 1
    return f"{name} ({n})"


def lese_blatt(ws) -> Blatt:
    werte: dict[tuple[int, int], object] = {}
    formate: dict[tuple[int, int], str] = {}
    max_z = max_s = 0
    for z, reihe in enumerate(ws.iter_rows(min_row=1, min_col=1), start=1):
        for s, zelle in enumerate(reihe, start=1):
            v = zelle.value
            if ist_leer(v):
                continue
            werte[(z, s)] = v
            formate[(z, s)] = getattr(zelle, "number_format", "General")
            max_z, max_s = max(max_z, z), max(max_s, s)

    blatt = Blatt(ws.title, werte, formate, max_z, max_s)

    # Spalten: Überschrift aus der Kopfzeile, sonst Spaltenbuchstabe.
    # Komplett leere Spalten (nur Formatierung) werden ignoriert.
    belegte_spalten = {s for (_, s) in werte}
    for s in range(1, max_s + 1):
        if s == SCHLUESSEL_SPALTE or s not in belegte_spalten:
            continue
        kopf = werte.get((KOPFZEILE, s))
        name = str(kopf).strip() if kopf is not None else f"[ohne Überschrift, Spalte {get_column_letter(s)}]"
        blatt.spalten[eindeutig(name, blatt.spalten)] = s

    # Zeilen: Bezeichnung aus Spalte A, komplett leere Zeilen überspringen
    for z in range(KOPFZEILE + 1, max_z + 1):
        if not any((z, s) in werte for s in range(1, max_s + 1)):
            continue
        roh = werte.get((z, SCHLUESSEL_SPALTE))
        name = normalisiere_schluessel(roh) if roh is not None else f"[ohne Bezeichnung, Zeile {z}]"
        blatt.zeilen[eindeutig(name, blatt.zeilen)] = z
    return blatt


def lese_arbeitsmappe(pfad: Path) -> dict[str, Blatt]:
    # data_only=True: bei Formeln wird der zuletzt berechnete Wert verglichen
    wb = load_workbook(pfad, read_only=True, data_only=True)
    try:
        return {ws.title: lese_blatt(ws) for ws in wb.worksheets}
    finally:
        wb.close()


# --------------------------------------------------------------------------
# Vergleich
# --------------------------------------------------------------------------
def als_zahl(v) -> float | None:
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, str):
        try:
            return float(v.strip())
        except ValueError:
            return None
    return None


def exakte_differenz(a: float, b: float) -> float:
    """b - a dezimal gerechnet: 46504.233 - 46504.232 = 0.001 (nicht 0.000999999996...)."""
    if not (math.isfinite(a) and math.isfinite(b)):
        return b - a
    return float(Decimal(repr(b)) - Decimal(repr(a)))


def groessenordnung(delta: float) -> str:
    """In welcher Stelle liegt die Abweichung? z. B. '3. Nachkommastelle'."""
    d = abs(delta)
    if d == 0:
        return ""
    if d >= 1:
        return "Vorkommastelle"
    stelle = math.ceil(-math.log10(d) - 1e-12)
    return f"{stelle}. Nachkommastelle"


def vergleiche_zelle(a, b, toleranz: float, leer_gleich_null: bool) -> Differenz | None:
    """Gibt None zurück, wenn gleich, sonst eine (noch unvollständige) Differenz."""
    if leer_gleich_null:
        a = 0 if a is None else a
        b = 0 if b is None else b
    if a is None and b is None:
        return None
    if a is None:
        return Differenz("", "", "", "", a, b, "nur in Test befüllt")
    if b is None:
        return Differenz("", "", "", "", a, b, "nur in Prod befüllt")

    za, zb = als_zahl(a), als_zahl(b)
    if za is not None and zb is not None:
        delta = exakte_differenz(za, zb)
        if abs(delta) <= toleranz or (math.isnan(za) and math.isnan(zb)):
            return None
        rel = delta / abs(za) if za != 0 else None
        return Differenz("", "", "", "", a, b, "Zahlenwert", delta, rel, groessenordnung(delta))

    if isinstance(a, str) or isinstance(b, str):
        if str(a).strip() == str(b).strip():
            return None
        return Differenz("", "", "", "", a, b, "Text")

    if a == b:
        return None
    return Differenz("", "", "", "", a, b, "Wert/Typ")


def vergleiche_blaetter(prod: Blatt, test: Blatt, toleranz: float, leer_gleich_null: bool) -> BlattErgebnis:
    gem_spalten = [s for s in prod.spalten if s in test.spalten]
    gem_zeilen = [z for z in prod.zeilen if z in test.zeilen]

    differenzen: list[Differenz] = []
    for z in gem_zeilen:
        for s in gem_spalten:
            d = vergleiche_zelle(prod.wert(z, s), test.wert(z, s), toleranz, leer_gleich_null)
            if d:
                d.zeile, d.spalte = z, s
                d.zelle_prod, d.zelle_test = prod.adresse(z, s), test.adresse(z, s)
                d.zeile_prod, d.spalte_prod = prod.zeilen[z], get_column_letter(prod.spalten[s])
                d.zeile_test, d.spalte_test = test.zeilen[z], get_column_letter(test.spalten[s])
                differenzen.append(d)

    return BlattErgebnis(
        prod=prod,
        test=test,
        gemeinsame_zeilen=gem_zeilen,
        gemeinsame_spalten=gem_spalten,
        nur_prod_zeilen=[z for z in prod.zeilen if z not in test.zeilen],
        nur_test_zeilen=[z for z in test.zeilen if z not in prod.zeilen],
        nur_prod_spalten=[s for s in prod.spalten if s not in test.spalten],
        nur_test_spalten=[s for s in test.spalten if s not in prod.spalten],
        differenzen=differenzen,
        verglichene_zellen=len(gem_zeilen) * len(gem_spalten),
    )


def vergleiche_paar(name: str, datei_prod: Path, datei_test: Path, toleranz: float, leer_gleich_null: bool) -> PaarErgebnis:
    mappe_prod = lese_arbeitsmappe(datei_prod)
    mappe_test = lese_arbeitsmappe(datei_test)
    hinweise: list[str] = []

    gemeinsam = [b for b in mappe_prod if b in mappe_test]
    if gemeinsam:
        paare = [(mappe_prod[b], mappe_test[b]) for b in gemeinsam]
        for b in mappe_prod:
            if b not in mappe_test:
                hinweise.append(f"Blatt '{b}' gibt es nur in Prod.")
        for b in mappe_test:
            if b not in mappe_prod:
                hinweise.append(f"Blatt '{b}' gibt es nur in Test.")
    else:
        # Blattnamen unterschiedlich -> jeweils das erste Blatt vergleichen
        erstes_p, erstes_t = next(iter(mappe_prod.values())), next(iter(mappe_test.values()))
        paare = [(erstes_p, erstes_t)]
        hinweise.append(
            f"Keine gleichnamigen Blätter: verglichen wurde '{erstes_p.name}' (Prod) mit '{erstes_t.name}' (Test)."
        )

    blaetter = [vergleiche_blaetter(p, t, toleranz, leer_gleich_null) for p, t in paare]
    return PaarErgebnis(name, datei_prod, datei_test, blaetter, hinweise)


# --------------------------------------------------------------------------
# Excel-Bericht
# --------------------------------------------------------------------------
def kopfzeile_schreiben(ws, zeile: int, titel: list[str]) -> None:
    for s, t in enumerate(titel, start=1):
        c = ws.cell(zeile, s, t)
        c.fill, c.font = FARBE_KOPF, SCHRIFT_KOPF
        c.alignment = Alignment(wrap_text=True, vertical="center")


def breiten(ws, werte: dict[int, float]) -> None:
    for s, b in werte.items():
        ws.column_dimensions[get_column_letter(s)].width = b


def interner_link(zelle, blatt: str, adresse: str) -> None:
    zelle.hyperlink = Hyperlink(ref=zelle.coordinate, location=f"'{blatt}'!{adresse}")
    zelle.font = SCHRIFT_LINK


def blattname(basis: str, suffix: str) -> str:
    return (basis + suffix)[:31]


def anzeige(v) -> str:
    return "(leer)" if v is None else str(v)


def schreibe_uebersicht(ws, paar: PaarErgebnis, toleranz: float, leer_gleich_null: bool, namen: list[dict]) -> None:
    ws["A1"] = f"Datensatz-Vergleich: {paar.name}"
    ws["A1"].font = SCHRIFT_TITEL
    meta = [
        ("Erstellt am", datetime.now().strftime("%d.%m.%Y %H:%M")),
        ("Produktiv (_01)", relativ(paar.datei_prod)),
        ("Test (_02)", relativ(paar.datei_test)),
        ("Toleranz Zahlen", f"{toleranz:g}"),
        ("Leer = 0", "ja" if leer_gleich_null else "nein"),
    ]
    z = 3
    for k, v in meta:
        ws.cell(z, 1, k).font = SCHRIFT_FETT
        ws.cell(z, 2, v)
        z += 1
    for h in paar.hinweise:
        ws.cell(z, 1, "Hinweis").font = SCHRIFT_FETT
        ws.cell(z, 2, h).fill = FARBE_FEHLT
        z += 1

    for erg, n in zip(paar.blaetter, namen):
        z += 1
        kopfzeile_schreiben(ws, z, [f"Blatt: {erg.prod.name}", "Prod", "Test"])
        z += 1
        zeilen = [
            ("Datenzeilen", len(erg.prod.zeilen), len(erg.test.zeilen)),
            ("Spalten", len(erg.prod.spalten), len(erg.test.spalten)),
            ("Zeilen nur in dieser Datei", len(erg.nur_prod_zeilen), len(erg.nur_test_zeilen)),
            ("Spalten nur in dieser Datei", len(erg.nur_prod_spalten), len(erg.nur_test_spalten)),
        ]
        for k, a, b in zeilen:
            ws.cell(z, 1, k)
            ca, cb = ws.cell(z, 2, a), ws.cell(z, 3, b)
            if a != b:
                ca.fill = cb.fill = FARBE_FEHLT
            z += 1
        ws.cell(z, 1, "Verglichene Zellen")
        ws.cell(z, 2, erg.verglichene_zellen)
        z += 1
        ws.cell(z, 1, "Zellen mit Differenz").font = SCHRIFT_FETT
        c = ws.cell(z, 2, len(erg.differenzen))
        c.font, c.fill = SCHRIFT_FETT, (FARBE_DIFF if erg.differenzen else FARBE_OK)
        z += 1
        ws.cell(z, 1, "Ergebnis").font = SCHRIFT_FETT
        c = ws.cell(z, 2, "IDENTISCH" if erg.identisch else "ABWEICHUNGEN")
        c.font, c.fill = SCHRIFT_FETT, (FARBE_OK if erg.identisch else FARBE_DIFF)
        z += 1
        if erg.differenzen:
            ws.cell(z, 1, "Details")
            link = ws.cell(z, 2, f"-> Blatt '{n['diff']}'")
            interner_link(link, n["diff"], "A1")
            z += 1
    breiten(ws, {1: 32, 2: 60, 3: 14})


def schreibe_differenzen(ws, erg: BlattErgebnis, n: dict) -> None:
    titel = [
        "Nr.", "Bezeichnung (Spalte A)", "Spaltenüberschrift",
        "Zeile Prod", "Spalte Prod", "Zelle Prod",
        "Zeile Test", "Spalte Test", "Zelle Test",
        "Position Prod/Test",
        "Wert Prod (_01)", "Wert Test (_02)", "Differenz (Test - Prod)", "Abweichung %",
        "Abweichung in", "Art",
    ]
    kopfzeile_schreiben(ws, 1, titel)
    for s in (4, 5, 6, 11):
        ws.cell(1, s).fill = FARBE_KOPF_PROD
    for s in (7, 8, 9, 12):
        ws.cell(1, s).fill = FARBE_KOPF_TEST
    zentriert = Alignment(horizontal="center")
    for i, d in enumerate(erg.differenzen, start=1):
        z = i + 1
        ws.cell(z, 1, i)
        ws.cell(z, 2, d.zeile)
        ws.cell(z, 3, d.spalte)
        ws.cell(z, 4, d.zeile_prod).alignment = zentriert
        ws.cell(z, 5, d.spalte_prod).alignment = zentriert
        interner_link(ws.cell(z, 6, d.zelle_prod), n["prod"], d.zelle_prod)
        ws.cell(z, 7, d.zeile_test).alignment = zentriert
        ws.cell(z, 8, d.spalte_test).alignment = zentriert
        interner_link(ws.cell(z, 9, d.zelle_test), n["test"], d.zelle_test)
        pos = ws.cell(z, 10, "verschoben" if d.verschoben else "gleich")
        if d.verschoben:
            for s in (4, 5, 7, 8, 10):
                ws.cell(z, s).fill = FARBE_FEHLT
        pos.alignment = zentriert
        ws.cell(z, 11, d.wert_prod)
        ws.cell(z, 12, d.wert_test)
        ws.cell(z, 13, d.delta)
        if d.delta_rel is not None:
            ws.cell(z, 14, d.delta_rel).number_format = "0.0000%"
        ws.cell(z, 15, d.groessenordnung)
        ws.cell(z, 16, d.art)
    if not erg.differenzen:
        ws.cell(2, 2, "Keine Differenzen in den gemeinsamen Zeilen/Spalten.").fill = FARBE_OK
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:P{max(2, len(erg.differenzen) + 1)}"
    ws.row_dimensions[1].height = 30
    breiten(ws, {1: 6, 2: 34, 3: 30, 4: 8, 5: 8, 6: 10, 7: 8, 8: 8, 9: 10, 10: 12,
                 11: 18, 12: 18, 13: 20, 14: 13, 15: 20, 16: 18})


def schreibe_markiert(ws, blatt: Blatt, erg: BlattErgebnis, ist_prod: bool) -> None:
    """Originallayout der Datei (gleiche Zelladressen) mit markierten Abweichungen."""
    for (z, s), v in blatt.werte.items():
        c = ws.cell(z, s, v)
        c.number_format = blatt.formate.get((z, s), "General")
        if z == KOPFZEILE:
            c.fill, c.font = FARBE_KOPF_HELL, SCHRIFT_FETT
            c.alignment = Alignment(wrap_text=True, vertical="top")

    andere = "Test" if ist_prod else "Prod"
    kommentare = 0
    for d in erg.differenzen:
        adr = d.zelle_prod if ist_prod else d.zelle_test
        c = ws[adr]
        c.fill = FARBE_DIFF
        if kommentare < MAX_KOMMENTARE:
            gegenwert = d.wert_test if ist_prod else d.wert_prod
            text = f"{andere}: {anzeige(gegenwert)}"
            if d.delta is not None:
                text += f"\nDiff (Test-Prod): {d.delta:+.10g}"
            c.comment = Comment(text, "Vergleich")
            kommentare += 1

    nur_zeilen = erg.nur_prod_zeilen if ist_prod else erg.nur_test_zeilen
    for name in nur_zeilen:
        z = blatt.zeilen[name]
        for s in range(1, blatt.max_spalte + 1):
            ws.cell(z, s).fill = FARBE_FEHLT
        ws.cell(z, SCHLUESSEL_SPALTE).comment = Comment(f"Zeile fehlt in {andere}", "Vergleich")

    nur_spalten = erg.nur_prod_spalten if ist_prod else erg.nur_test_spalten
    for name in nur_spalten:
        s = blatt.spalten[name]
        for z in range(1, blatt.max_zeile + 1):
            ws.cell(z, s).fill = FARBE_FEHLT
        ws.cell(KOPFZEILE, s).comment = Comment(f"Spalte fehlt in {andere}", "Vergleich")

    ws.freeze_panes = ws.cell(KOPFZEILE + 1, SCHLUESSEL_SPALTE + 1)
    ws.row_dimensions[KOPFZEILE].height = 45
    breiten(ws, {s: 15 for s in range(1, blatt.max_spalte + 1)})
    ws.column_dimensions[get_column_letter(SCHLUESSEL_SPALTE)].width = 36


def schreibe_delta(ws, erg: BlattErgebnis) -> None:
    """Matrix gemeinsame Zeilen x gemeinsame Spalten: nur Abweichungen sind befüllt."""
    ws.cell(1, 1, "Zeile \\ Spalte  (Wert = Test - Prod)").font = SCHRIFT_FETT
    for j, s in enumerate(erg.gemeinsame_spalten, start=2):
        c = ws.cell(1, j, s)
        c.fill, c.font = FARBE_KOPF_HELL, SCHRIFT_FETT
        c.alignment = Alignment(wrap_text=True, vertical="top")
    zeilen_idx = {z: i for i, z in enumerate(erg.gemeinsame_zeilen, start=2)}
    spalten_idx = {s: j for j, s in enumerate(erg.gemeinsame_spalten, start=2)}
    for z, i in zeilen_idx.items():
        ws.cell(i, 1, z)
    for d in erg.differenzen:
        c = ws.cell(zeilen_idx[d.zeile], spalten_idx[d.spalte], d.delta if d.delta is not None else "≠")
        c.fill = FARBE_DIFF
        c.comment = None
    ws.freeze_panes = "B2"
    ws.row_dimensions[1].height = 45
    breiten(ws, {j: 15 for j in range(2, len(erg.gemeinsame_spalten) + 2)})
    ws.column_dimensions["A"].width = 36


def schreibe_haeufung(ws, erg: BlattErgebnis) -> None:
    """Wo häufen sich die Differenzen? Je Spalte und je Zeile."""
    def tabelle(start_spalte: int, titel: str, schluessel, gesamt: int):
        gruppen: dict[str, list[Differenz]] = {}
        for d in erg.differenzen:
            gruppen.setdefault(schluessel(d), []).append(d)
        kopf = [titel, "Anzahl Diff.", "Anteil", "Max |Diff|", "Summe Diff"]
        for k, t in enumerate(kopf):
            c = ws.cell(1, start_spalte + k, t)
            c.fill, c.font = FARBE_KOPF, SCHRIFT_KOPF
        for i, (name, ds) in enumerate(sorted(gruppen.items(), key=lambda x: -len(x[1])), start=2):
            deltas = [d.delta for d in ds if d.delta is not None]
            ws.cell(i, start_spalte, name)
            ws.cell(i, start_spalte + 1, len(ds))
            ws.cell(i, start_spalte + 2, len(ds) / gesamt if gesamt else None).number_format = "0.0%"
            ws.cell(i, start_spalte + 3, max((abs(x) for x in deltas), default=None))
            ws.cell(i, start_spalte + 4, sum(deltas) if deltas else None)

    tabelle(1, "Spalte", lambda d: d.spalte, len(erg.gemeinsame_zeilen))
    tabelle(7, "Zeile", lambda d: d.zeile, len(erg.gemeinsame_spalten))
    ws.freeze_panes = "A2"
    breiten(ws, {1: 32, 2: 12, 3: 9, 4: 14, 5: 14, 6: 3, 7: 34, 8: 12, 9: 9, 10: 14, 11: 14})


def schreibe_fehlende(ws, erg: BlattErgebnis) -> None:
    kopfzeile_schreiben(ws, 1, ["Typ", "Bezeichnung", "Nur vorhanden in", "Position"])
    eintraege = (
        [("Zeile", n, "Prod (_01)", f"Zeile {erg.prod.zeilen[n]}") for n in erg.nur_prod_zeilen]
        + [("Zeile", n, "Test (_02)", f"Zeile {erg.test.zeilen[n]}") for n in erg.nur_test_zeilen]
        + [("Spalte", n, "Prod (_01)", f"Spalte {get_column_letter(erg.prod.spalten[n])}") for n in erg.nur_prod_spalten]
        + [("Spalte", n, "Test (_02)", f"Spalte {get_column_letter(erg.test.spalten[n])}") for n in erg.nur_test_spalten]
    )
    for i, e in enumerate(eintraege, start=2):
        for k, v in enumerate(e, start=1):
            ws.cell(i, k, v)
    if not eintraege:
        ws.cell(2, 2, "Alle Zeilen und Spalten sind in beiden Dateien vorhanden.").fill = FARBE_OK
    breiten(ws, {1: 10, 2: 40, 3: 18, 4: 14})


def schreibe_bericht(paar: PaarErgebnis, ausgabe_ordner: Path, toleranz: float, leer_gleich_null: bool) -> Path:
    wb = Workbook()
    ws_ueb = wb.active
    ws_ueb.title = "Übersicht"

    mehrere = len(paar.blaetter) > 1
    alle_namen = []
    for i, erg in enumerate(paar.blaetter, start=1):
        suffix = f" {i}" if mehrere else ""
        n = {
            "diff": blattname("Differenzen", suffix),
            "haeufung": blattname("Häufung", suffix),
            "fehlend": blattname("Fehlende Zeilen+Spalten", suffix),
            "delta": blattname("Delta Test-Prod", suffix),
            "prod": blattname("Prod markiert", suffix),
            "test": blattname("Test markiert", suffix),
        }
        alle_namen.append(n)
        schreibe_differenzen(wb.create_sheet(n["diff"]), erg, n)
        schreibe_haeufung(wb.create_sheet(n["haeufung"]), erg)
        schreibe_fehlende(wb.create_sheet(n["fehlend"]), erg)
        schreibe_delta(wb.create_sheet(n["delta"]), erg)
        schreibe_markiert(wb.create_sheet(n["prod"]), erg.prod, erg, ist_prod=True)
        schreibe_markiert(wb.create_sheet(n["test"]), erg.test, erg, ist_prod=False)

    schreibe_uebersicht(ws_ueb, paar, toleranz, leer_gleich_null, alle_namen)

    ziel_ordner = ausgabe_ordner / (UNTERORDNER_IDENTISCH if paar.identisch else UNTERORDNER_UNTERSCHIEDE)
    ziel_ordner.mkdir(parents=True, exist_ok=True)
    ziel = ziel_ordner / f"Vergleich_{paar.name}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    wb.save(ziel)
    return ziel


# --------------------------------------------------------------------------
# Dateisuche & Konsole
# --------------------------------------------------------------------------
def relativ(p: Path) -> str:
    try:
        return str(p.resolve().relative_to(PROJEKT_ORDNER))
    except ValueError:
        return str(p.resolve())


@dataclass
class DateiSuche:
    paare: list[tuple[str, Path, Path]] = field(default_factory=list)
    ohne_partner: list[Path] = field(default_factory=list)
    mehrdeutig: list[list[Path]] = field(default_factory=list)
    ohne_kennung: list[Path] = field(default_factory=list)


def zerlege_dateiname(stem: str) -> tuple[str, str] | None:
    """'ds_01' / '01_ds' / '_01ds' -> ('prod', 'ds');  ohne Kennung -> None.

    Beim Präfix ist ein Trennzeichen Pflicht ('01_' oder '_01'), damit z. B.
    '0123_Report' nicht fälschlich als Produktiv-Datei erkannt wird.
    """
    kennungen = (("prod", KENNUNG_PROD), ("test", KENNUNG_TEST))
    for seite, k in kennungen:  # Suffix hat Vorrang
        m = re.fullmatch(rf"(?P<name>.+?)_{k}", stem)
        if m:
            return seite, m["name"]
    for seite, k in kennungen:
        m = re.fullmatch(rf"(?:_{k}_?|{k}_)(?P<name>.+)", stem)
        if m:
            return seite, m["name"]
    return None


def finde_paare(ordner: Path) -> DateiSuche:
    """Ordnet Prod-/Test-Dateien über den Namen zu (Groß-/Kleinschreibung egal)."""
    ergebnis = DateiSuche()
    gruppen: dict[str, dict[str, list[Path]]] = {}
    anzeigename: dict[str, str] = {}
    for p in sorted(ordner.iterdir()):
        if p.suffix.lower() not in DATEI_ENDUNGEN or p.name.startswith("~$"):
            continue
        teile = zerlege_dateiname(p.stem)
        name = teile[1].strip(" _-") if teile else ""
        if not name:
            ergebnis.ohne_kennung.append(p)
            continue
        schluessel = name.casefold()
        anzeigename.setdefault(schluessel, name)
        gruppen.setdefault(schluessel, {"prod": [], "test": []})[teile[0]].append(p)

    for schluessel in sorted(gruppen):
        g = gruppen[schluessel]
        if len(g["prod"]) > 1 or len(g["test"]) > 1:
            ergebnis.mehrdeutig.append(g["prod"] + g["test"])
        elif g["prod"] and g["test"]:
            ergebnis.paare.append((anzeigename[schluessel], g["prod"][0], g["test"][0]))
        else:
            ergebnis.ohne_partner.extend(g["prod"] + g["test"])
    return ergebnis


def wert_kurz(v) -> str:
    if v is None:
        return "(leer)"
    if isinstance(v, float):
        return f"{v:.10g}"
    text = str(v)
    return text if len(text) <= 18 else text[:17] + "…"


def drucke_ergebnis(paar: PaarErgebnis, max_zeilen: int) -> None:
    print()
    print("=" * 78)
    print(f" {paar.name}:  {paar.datei_prod.name}  <->  {paar.datei_test.name}")
    print("=" * 78)
    for h in paar.hinweise:
        print(f"  HINWEIS: {h}")
    for erg in paar.blaetter:
        print(f"  Blatt '{erg.prod.name}':  {erg.verglichene_zellen} Zellen verglichen "
              f"({len(erg.gemeinsame_zeilen)} Zeilen x {len(erg.gemeinsame_spalten)} Spalten)")
        print(f"    Datenzeilen Prod/Test: {len(erg.prod.zeilen)} / {len(erg.test.zeilen)}   "
              f"Spalten Prod/Test: {len(erg.prod.spalten)} / {len(erg.test.spalten)}")
        for titel, liste in (
            ("Zeilen nur in Prod", erg.nur_prod_zeilen),
            ("Zeilen nur in Test", erg.nur_test_zeilen),
            ("Spalten nur in Prod", erg.nur_prod_spalten),
            ("Spalten nur in Test", erg.nur_test_spalten),
        ):
            if liste:
                print(f"    {titel}: {', '.join(liste[:8])}{' …' if len(liste) > 8 else ''}")
        if erg.identisch:
            print("    ERGEBNIS: [OK] identisch")
            continue
        print(f"    ERGEBNIS: [ABWEICHUNG] {len(erg.differenzen)} Zelle(n) mit Differenz")
        if erg.differenzen:
            verschoben = sum(d.verschoben for d in erg.differenzen)
            if verschoben:
                print(f"    davon {verschoben} an unterschiedlicher Position in Prod und Test (mit * markiert)")
            print()
            print(f"    {'---- Prod ----':^14}  {'---- Test ----':^14}")
            print(f"    {'Zeile':>6} {'Spalte':>7}  {'Zeile':>6} {'Spalte':>7}   {'Bezeichnung':<22} "
                  f"{'Spaltenüberschrift':<22} {'Wert Prod':>14} {'Wert Test':>14} {'Diff':>12}")
            for d in erg.differenzen[:max_zeilen]:
                diff = f"{d.delta:+.6g}" if d.delta is not None else d.art
                stern = "*" if d.verschoben else " "
                print(f"    {d.zeile_prod:>6} {d.spalte_prod:>7}  {d.zeile_test:>6} {d.spalte_test:>7} {stern} "
                      f"{d.zeile[:22]:<22} {d.spalte[:22]:<22} "
                      f"{wert_kurz(d.wert_prod):>14} {wert_kurz(d.wert_test):>14} {diff:>12}")
            if len(erg.differenzen) > max_zeilen:
                print(f"    … und {len(erg.differenzen) - max_zeilen} weitere (siehe Excel-Bericht)")


def main() -> int:
    parser = argparse.ArgumentParser(description="Vergleicht Datensätze _01 (Prod) mit _02 (Test).")
    parser.add_argument("--ordner", default=STANDARD_DATEN_ORDNER,
                        help=f"Datenordner, relativ zum Projektordner (Standard: {STANDARD_DATEN_ORDNER})")
    parser.add_argument("--ausgabe", default=STANDARD_AUSGABE_ORDNER,
                        help=f"Ordner für die Excel-Berichte (Standard: {STANDARD_AUSGABE_ORDNER})")
    parser.add_argument("--toleranz", type=float, default=STANDARD_TOLERANZ,
                        help=f"Erlaubte absolute Abweichung bei Zahlen (Standard: {STANDARD_TOLERANZ:g}, 0 = exakt)")
    parser.add_argument("--leer-gleich-null", action="store_true",
                        help="Leere Zelle und 0 als gleich behandeln")
    parser.add_argument("--konsole", type=int, default=20,
                        help="Max. Anzahl Differenzen pro Blatt in der Konsole (Standard: 20)")
    parser.add_argument("--kein-bericht", action="store_true", help="Keinen Excel-Bericht schreiben")
    args = parser.parse_args()

    daten_ordner = PROJEKT_ORDNER / args.ordner
    ausgabe_ordner = PROJEKT_ORDNER / args.ausgabe
    if not daten_ordner.is_dir():
        print(f"FEHLER: Datenordner '{relativ(daten_ordner)}' existiert nicht.")
        return 2

    suche = finde_paare(daten_ordner)
    paare = suche.paare
    print(f"Datenordner: {relativ(daten_ordner)}   |   gefundene Paare: {len(paare)}")
    for name, datei_prod, datei_test in paare:
        print(f"  Paar '{name}':  {datei_prod.name}  <->  {datei_test.name}")
    for p in suche.ohne_partner:
        print(f"  WARNUNG: Kein Partner für '{p.name}'")
    for gruppe in suche.mehrdeutig:
        print(f"  WARNUNG: Nicht eindeutig, übersprungen: {', '.join(p.name for p in gruppe)}")
    for p in suche.ohne_kennung:
        print(f"  HINWEIS: '{p.name}' ignoriert (keine Kennung {KENNUNG_PROD}/{KENNUNG_TEST} im Namen)")
    if not paare:
        print(f"Keine Dateipaare gefunden. Erwartet z. B. ds_{KENNUNG_PROD}.xlsx + ds_{KENNUNG_TEST}.xlsx "
              f"oder {KENNUNG_PROD}_ds.xlsx + {KENNUNG_TEST}_ds.xlsx")
        return 2

    identisch: list[str] = []
    unterschiede: list[str] = []
    fehler = False
    for name, datei_prod, datei_test in paare:
        try:
            ergebnis = vergleiche_paar(name, datei_prod, datei_test, args.toleranz, args.leer_gleich_null)
        except Exception as e:  # eine defekte Datei soll die anderen nicht blockieren
            print(f"\nFEHLER beim Vergleich von '{name}': {e}")
            fehler = True
            continue
        drucke_ergebnis(ergebnis, args.konsole)
        (identisch if ergebnis.identisch else unterschiede).append(name)
        if not args.kein_bericht:
            try:
                ziel = schreibe_bericht(ergebnis, ausgabe_ordner, args.toleranz, args.leer_gleich_null)
                print(f"\n  Bericht: {ziel.resolve()}")
            except PermissionError:
                print("\n  FEHLER: Bericht konnte nicht gespeichert werden (Datei in Excel geöffnet?)")
                fehler = True

    print()
    print("=" * 78)
    print(f" GESAMT: {len(identisch)} identisch, {len(unterschiede)} mit Unterschieden")
    if identisch:
        print(f"   identisch:    {', '.join(identisch)}")
    if unterschiede:
        print(f"   Unterschiede: {', '.join(unterschiede)}")
    if not args.kein_bericht:
        print(f"   Berichte in:  {ausgabe_ordner.resolve()}  "
              f"(Unterordner {UNTERORDNER_IDENTISCH} / {UNTERORDNER_UNTERSCHIEDE})")
    print("=" * 78)
    if fehler:
        return 2
    return 0 if not unterschiede else 1


if __name__ == "__main__":
    sys.exit(main())
