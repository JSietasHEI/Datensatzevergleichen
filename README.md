# Datensätze vergleichen – Produktiv (_01) vs. Test (_02)

Vergleicht Excel-Exporte vom Produktivserver mit denen vom Testserver Zelle für Zelle
und zeigt, **ob** und **wo** sich Werte unterscheiden – auch in den Nachkommastellen.

## Einrichtung (einmalig)

Mit [uv](https://docs.astral.sh/uv/):

```powershell
uv venv .venv
uv pip install --python .venv\Scripts\python.exe -r requirements.txt
```

Oder mit Standard-Python:

```powershell
python -m venv .venv
.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Benutzung

1. Dateipaare in den Ordner `datasets` legen. `01` = Produktivserver, `02` = Testserver,
   als Suffix **oder** Präfix:

   | Schreibweise | Produktiv | Test |
   |---|---|---|
   | Suffix | `ds_01.xlsx` | `ds_02.xlsx` |
   | Präfix | `01_ds.xlsx` | `02_ds.xlsx` |
   | Präfix mit Unterstrich | `_01ds.xlsx` / `_01_ds.xlsx` | `_02ds.xlsx` / `_02_ds.xlsx` |

   - Es können beliebig viele Paare im Ordner liegen (z. B. `ds_01`/`ds_02` und `01_fs`/`02_fs`);
     jedes Paar wird für sich verglichen und bekommt einen eigenen Bericht.
   - Zugeordnet wird über den Namen, Groß-/Kleinschreibung spielt keine Rolle.
   - Beim Präfix ist ein Trennzeichen nötig (`01_…` oder `_01…`), damit z. B. `0123_Report.xlsx`
     nicht versehentlich als Produktiv-Datei gilt.
   - Dateien ohne Partner, ohne Kennung oder mit doppelter Kennung (z. B. `ds_01` **und** `01_ds`)
     werden mit einem Hinweis übersprungen.
2. `vergleichen.bat` doppelklicken – oder im Terminal:

   ```powershell
   .venv\Scripts\python.exe vergleich.py
   ```
3. Ergebnis: Zusammenfassung in der Konsole und ein Excel-Bericht je Paar unter
   `ergebnisse\`, automatisch einsortiert:
   - `ergebnisse\identisch\` – Prod und Test stimmen vollständig überein
   - `ergebnisse\unterschiede\` – Abweichende Werte oder fehlende Zeilen/Spalten

   Dateiname: `Vergleich_<Name>_<Datum_Uhrzeit>.xlsx`. Am Ende zeigt die Konsole eine Gesamtübersicht,
   welche Paare identisch sind und welche Unterschiede haben.

Alle Pfade sind relativ zum Projektordner. Das Projekt läuft also, egal wo es liegt.

### Optionen

| Option | Bedeutung |
|---|---|
| `--toleranz 0` | Zahlen exakt vergleichen (Standard: `1e-9`, siehe unten) |
| `--toleranz 0.005` | Abweichungen bis 0,005 ignorieren |
| `--leer-gleich-null` | Leere Zelle und `0` gelten als gleich |
| `--ordner <Ordner>` | anderer Datenordner (Standard: `datasets`) |
| `--ausgabe <Ordner>` | anderer Berichtsordner (Standard: `ergebnisse`) |
| `--konsole 50` | bis zu 50 Differenzen pro Blatt in der Konsole anzeigen |
| `--kein-bericht` | nur Konsole, kein Excel-Bericht |

Exit-Code (z. B. für Automatisierung): `0` = identisch, `1` = Abweichungen, `2` = Fehler.

## So wird verglichen

- **Zeilen** werden über die Bezeichnung in **Spalte A** zugeordnet, **Spalten** über die
  **Überschrift in Zeile 1**. Unterschiedliche Zeilenanzahl oder Sortierung ist deshalb kein Problem.
- Das `+`/`-` vor den Zeilenbezeichnungen (Auf-/Zuklappen im Export) wird ignoriert:
  `+ Grand Total` und `-  Grand Total` gelten als dieselbe Zeile.
- Komplett leere, nur formatierte Spalten und Zeilen werden ignoriert.
- Spalten ohne Überschrift werden über ihren Buchstaben benannt, z. B. `[ohne Überschrift, Spalte N]`.
- Zahlen werden mit dem **gespeicherten Wert** verglichen, nicht mit dem angezeigten. Eine Abweichung
  in der 3. Nachkommastelle wird also auch dann gefunden, wenn Excel nur 2 Stellen anzeigt.
- Die Standard-Toleranz `1e-9` blendet nur internes Gleitkomma-Rauschen aus
  (z. B. `0.30000000000000004` statt `0.3`). Wer wirklich jedes Bit sehen will: `--toleranz 0`.
- Bei Formeln wird der zuletzt in Excel berechnete Wert verglichen. Hinweis: Wurde eine Datei per
  Programm erzeugt und nie in Excel geöffnet/gespeichert, kann dieser Wert fehlen.

## Der Excel-Bericht

| Blatt | Inhalt |
|---|---|
| **Übersicht** | Zeilen-/Spaltenanzahl, Anzahl Differenzen, Ergebnis IDENTISCH / ABWEICHUNGEN |
| **Differenzen** | jede abweichende Zelle: Zeile, Spalte, Zelladresse (anklickbar), Wert Prod, Wert Test, Differenz, Abweichung in %, in welcher Stelle (z. B. „3. Nachkommastelle“) |
| **Häufung** | Differenzen gezählt je Spalte und je Zeile – zeigt, wo sich Fehler häufen |
| **Fehlende Zeilen+Spalten** | was nur in einer der beiden Dateien vorkommt |
| **Delta Test-Prod** | Matrix: nur abweichende Zellen sind befüllt (Test − Prod) |
| **Prod markiert / Test markiert** | Originallayout mit gleichen Zelladressen; Abweichungen rot (Kommentar zeigt den Gegenwert), fehlende Zeilen/Spalten gelb |

## Datenschutz

Die Inhalte von `datasets/` und `ergebnisse/` (außer den leeren `.gitkeep`-Platzhaltern) sind per
`.gitignore` vom Repository ausgeschlossen. Echte Produktiv- oder Testdaten und die Berichte gehören **nicht** ins Repository.
Die Berichte enthalten die verglichenen Werte, also bitte genauso vertraulich behandeln wie die
Quelldaten.
