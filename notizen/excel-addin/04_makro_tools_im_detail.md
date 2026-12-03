# 04 – Detailanalyse aller 9 Makro-Werkzeuge (`Macros.Tools`)

> **Zweck dieser Notiz:** Vollständige fachliche, algorithmische und Excel-COM-technische Analyse sämtlicher 9 Werkzeuge in `Macros/Tools/` als Nachschlagewerk für das Implementierungskapitel im Praxisbericht.

---

## Überblicksmatrix aller 9 Werkzeuge

| # | Klasse (`Id`) | Ribbon-Bezeichnung | I/O-Strategie | Ziel-Modi | Header-Option | Externe Abhängigkeiten |
| :- | :--- | :--- | :--- | :--- | :-: | :--- |
| 1 | `FactworkDataImportTool` (`FactworkDataImport`) | Factwork Artikel-Daten eintragen | **Bulk 2D-Array (`object[,]`)** | Current / NewSheet / NewWb | Ja | FactWork COM + POET OQL |
| 2 | `FactworkHyperlinkTool` (`FactworkHyperlink`) | FactWork Artikel-Links erzeugen | Zellweise (COM `Hyperlinks.Add`) | Current / NewSheet / NewWb | Nein | FactWork COM |
| 3 | `SplitBmkStringTool` (`SplitBmk`) | BMK/Zeichenfolge aufteilen | **Bulk 2D-Array (`object[,]`)** | Current / NewSheet / NewWb | Ja | Keine |
| 4 | `SxWReferenceTool` (`SxWReference`) | SxW-Verweis | **Bulk 2D-Array (`object[,]`)** | **Nur `CurrentSheet`** | Nein | Ggf. weitere offene Excel-Mappen |
| 5 | `RemoveDoubleRowsTool` (`RemoveDoubleRows`) | Zeilen mit doppelten Spalteneinträgen löschen | Zellweise + `EntireRow.Delete` | Current / NewSheet / NewWb | `ContainsHeader`-Flag | Keine |
| 6 | `MarkDoubleRowsTool` (`MarkDoubleRows`) | Zeilen mit doppelten Spalteneinträgen markieren | Zellweise + `Cut`/`Insert` | Current / NewSheet / NewWb | `ContainsHeader`-Flag | Keine |
| 7 | `RemoveEmptyRowsTool` (`RemoveEmptyRows`) | Leere Zeilen löschen | Zeilenweise + `WorksheetFunction.CountA` | Current / NewSheet / NewWb | Nein | Keine |
| 8 | `RemoveHyperlinksTool` (`RemoveHyperlinks`) | Hyperlinks entfernen | **Bulk-Range (`ClearHyperlinks`)** | Current / NewSheet / NewWb | Nein | Keine |
| 9 | `CableGlandAssignmentTool` (`CableGlandAssignment`) | Zuweisung Kabel <-> Verschraubung | Blatt-Kopie (`Worksheet.Copy`) | Current / NewSheet / NewWb | Nein | Netzlaufwerk `Q:\TEXTA\FORMULAR\TB1\TB1_Vor01.xls` |

---

## 1. `FactworkDataImportTool` (`FactworkDataImport`)

- **Fachlicher Zweck:** Lädt zu einer Spalte mit FactWork-Artikelnummern oder Lieferanten-/Hersteller-Bestellnummern bis zu 21 frei wählbare Artikelstammdaten aus FactWork (optional inkl. Mengenmultiplikation und Mehrsprachigkeit) und schreibt sie formatiert in frei konfigurierbare Zielspalten.
- **Optionen (`FactworkDataImportOptions`):** `Range`, `Header`, `Target`, `IsInputArticleNumber`, `IsAmountChecked`, `InputAmountColumn`, `SelectedLanguage`, `ObservableCollection<ArticleMappingEntry> Mappings`.
- **Ablauf & Algorithmus:**
  1. Vorabprüfung vor Pipeline-Start: Mindestens ein Mapping muss `IsChecked == true` sein.
  2. `SelectionHelper.ResolveBounds` bestimmt Start-/Endzeile und Eingabespalte.
  3. `ApplyHeaders`: Baut Überschriftenliste (`Artikelnummer`/`Bestellnummer`, optional `Menge`, plus alle aktiven Parameter) und ruft `HeaderHelper.AddHeader` auf. Prüft zusätzlich den Randfall `!HeaderNewLine && bounds.StartRow == 1` (Zeile 1 wurde überschrieben → verschiebt `StartRow` auf `2` bzw. bricht ab, falls `EndRow < 2`).
  4. `ReadInputKeys` und `ReadAmounts`: Bulk-Auslesen via `GetColumnRange` + `sourceRange.Value2` (inkl. 1-Zeilen-Spezialbehandlung, da Excel dann einen Skalar statt `object[,]` liefert). Fehlende/ungültige Mengen fallen auf `1.0` zurück.
  5. `ProcessAndWriteFactworkData`:
     - Öffnet `FactworkArticleService` deterministisch im `using`-Block.
     - Allokiert pro aktivem Mapping einen Puffer `new object[rowCount, 1]`.
     - Iteriert über alle `inputKeys`, ruft `service.TryGetArticleValues(...)` auf (profitiert massiv vom 2-Stufen-Cache!).
     - Nicht auflösbare Schlüssel werden über `HashSet<string> reportedMissingKeys` dedupliziert und per `ctx.AddWarning(...)` gesammelt (kein Abbruch).
     - Schreibt pro Mapping den kompletten `object[rowCount, 1]`-Block in einem COM-Aufruf zurück.
  6. **Formatierungs-Reihenfolge:**
     - **Vor `Value2`:** Bei Text-Identifikatoren (`FW-Nr.`, `BestellNr`, `Herst.-/Typ-Nr.`) wird `targetRange.NumberFormat = "@"` gesetzt, damit führende Nullen (z. B. `"00123"`) nicht verloren gehen.
     - **Nach `Value2`:** Anwendung invarianter Zahlen-, Währungs-, Rabatt- und Datumsformate (`#,##0.00 [$€-de-DE]`, `#,##0.##`, `#,##0.00`, `0.##" %"`, `dd.mm.yyyy`).
  7. `FormattingHelper.AutofitColumns` auf alle Zielspalten, die Eingabespalte und ggf. Mengenspalte.
- **Besonderheiten & Beobachtungen:**
  - Sauberste COM-Speicherverwaltung im gesamten Projekt (`GetColumnRange` gibt Zwischen-`Cells` explizit frei).
  - Kleiner Artefakt-Rest: Private Methode `IsIdentifierParameter` (Zeile 371) ist ungenutzt, da `numberFormat == "@"` dieselbe Prüfung übernimmt.

---

## 2. `FactworkHyperlinkTool` (`FactworkHyperlink`)

- **Fachlicher Zweck:** Wandelt FactWork-Artikelnummern oder Bestellnummern in einer Spalte in anklickbare Deep-Links um, die den jeweiligen Artikelstamm direkt in FactWork öffnen (`factwork://OpenView?ID=139&REFID=...&BASE=...`).
- **Optionen (`FactworkHyperlinkOptions`):** `Range`, `Target`, `IsInputArticleNumber`.
- **Ablauf:**
  1. Ermittelt Bereich über `SelectionHelper.ResolveBounds`.
  2. Initialisiert `FactworkLinkService` im `using`-Block.
  3. Iteriert zeilenweise über `bounds`: Liest `currentCell.Text` (anzeigebasierter Text inkl. führender Nullen), ruft `service.TryGetArticleHyperlink(...)` auf und hinterlegt bei Erfolg den Link über `currentCell.Hyperlinks.Add(currentCell, linkUrl, Type.Missing, Type.Missing, displayText)`.
  4. Gibt jede `currentCell` via `Marshal.ReleaseComObject` frei.
- **Besonderheiten:** Im Gegensatz zu `FactworkDataImportTool` hat `FactworkLinkService` keinen eigenen Cache und erzeugt bei fehlenden Nummern keine `AddWarning`-Einträge (ungültige Zellen bleiben stillschweigend unverändert).

---

## 3. `SplitBmkStringTool` (`SplitBmk`)

- **Fachlicher Zweck:** Zerlegt strukturierte elektrotechnische **Betriebsmittelkennzeichnungen (BMK)** (nach IEC 81346, z. B. `==A1++B2=C3+D4-K5`) anhand von bis zu 5 frei definierbaren ASCII-Trennzeichen in bis zu 5 neue Spalten direkt rechts neben der Ausgangsspalte.
- **Optionen (`SplitBmkStringOptions`):** `Range`, `Header`, `Target`, `Delimiters` (Default: `"=="`, `"++"`, `"="`, `"+"`, `"-"`, `RemoveDelimiter`).
- **Ablauf & Algorithmus:**
  1. Bereinigt Trennzeichenliste (`!IsNullOrWhiteSpace`, `.Distinct()`) und sortiert **absteigend nach Zeichenlänge** (`OrderByDescending(d => d.Length)`).
     - **Warum längensortiert?** Damit mehrzeichenige Trennzeichen wie `==` oder `++` vor ihren kürzeren Präfixen `=` oder `+` gesucht und zugeordnet werden!
  2. Fügt `delims.Count` neue Spalten rechts neben der Eingabespalte ein (`InsertOutputColumns` mit `xlShiftToRight`).
  3. Schreibt optionale Kopfzeilen (`"BMK"` + die Trennzeichen) über `HeaderHelper.AddHeader`.
  4. Liest die Eingabespalte im Bulk (`ReadInputColumn` → `object[,]`, inkl. 1-Zellen-Sonderfall).
  5. **Segmentierungsalgorithmus (`AnalyseSegments`):**
     - Phase 1 (Positionsbestimmung): Für jedes Trennzeichen `delims[i]` wird das erste Auftreten (`IndexOf(..., StringComparison.Ordinal)`, Groß-/Kleinschreibung beachtend) gesucht, das nicht mit einer bereits gefundenen Position eines vorherigen (längeren) Trennzeichens `positions[j]` kollidiert. Bei Überlappung (`positions[j] == pos`) springt der Suchindex hinter das bereits erkannte Trennzeichen (`start = positions[j] + delims[j].Length`).
     - Phase 2 (Teilstring-Extraktion): Für jedes gefundene Trennzeichen wird die nächstfolgende gefundene Position `nextPos` aller übrigen Trennzeichen ermittelt (sonst `input.Length`). Der Abschnitt wird ab `positions[i]` (oder bei `RemoveDelimiter == true` ab `positions[i] + delims[i].Length`) bis `nextPos` ausgeschnitten.
  6. **Bulk-Ausgabe:** Schreibt `object[rowCount, colCount]` in einem Rutsch; setzt vorher `outRange.NumberFormat = "@"` (entscheidend, damit Strings wie `=C3`, `+D4` oder `-K5` nicht von Excel als Formeln ausgewertet werden!).
  7. `FormattingHelper.AutofitColumns` auf die neuen Ausgabespalten.
- **Konstruktive Randnotiz:** Durch `OrderByDescending(d => d.Length)` entspricht die Ausgabespalten-Reihenfolge der absteigenden Trennzeichenlänge (beim Default `==, ++, =, +, -` deckt sich das mit der Eingabereihenfolge; bei benutzerdefinierten Kombinationen weicht sie ggf. von der UI-Beschriftung „Priorität von links nach rechts“ ab).

---

## 4. `SxWReferenceTool` (`SxWReference`)

- **Fachlicher Zweck:** Generalisierter **Senkrecht × Waagrecht-Verweis** (erweitert Excels `SVERWEIS` und `WVERWEIS`). Vergleicht Schlüssel aus einer beliebigen Quellspalte **oder** Quellzeile einer beliebigen geöffneten Arbeitsmappe mit einer Zielspalte **oder** Zielzeile des aktiven Blatts und überträgt die zugehörigen Werte (inkl. beliebiger Kombinationen: Spalte→Spalte, Zeile→Zeile, Spalte→Zeile, Zeile→Spalte).
- **Optionen (`SxWReferenceOptions`):** `Source` (`WorkbookName`, `WorksheetName`, `IsColumn`, `ReferenceCoordinate`, `ValueCoordinate`), `Target` (`IsColumn`, `ReferenceCoordinate`, `ValueCoordinate`), `CopyFormat`.
- **Ablauf & Algorithmus:**
  1. Führt `MacroPipeline.Run` fest mit `ExecutionDestination.CurrentSheet` aus (daher inkl. Undo-Snapshot).
  2. Löst Quell-Workbook und Quell-Worksheet über `app.Workbooks[...]` auf und übersetzt Koordinaten über `ResolveCoordinate` (Buchstabe via `LetterColumnToIndex` bei Spalten, `int.TryParse` bei Zeilen).
  3. **`BuildLookupDictionary` (Komplexität O(N)):**
     - Ermittelt letzte belegte Position via `GetLastUsedIndex` (`End[xlUp]` für Spalten, `End[xlToLeft]` für Zeilen; Fallback auf `UsedRange`).
     - Liest Referenz- und Wertvektor im Bulk über `ReadVector` (`object[,]`, inkl. 1-Zellen-Behandlung).
     - Baut ein case-insensitives `Dictionary<string, object>` auf (First-Match-Wins: `!dict.ContainsKey(key)`).
  4. **`ProcessTargetMatching` (Komplexität O(M)):**
     - Liest Ziel-Referenzvektor im Bulk, sucht jeden Schlüssel in O(1) im Dictionary, befüllt ein 2D-Ausgabe-Array (`[maxIndex, 1]` oder `[1, maxIndex]`) und schreibt alles in einem COM-Aufruf via `WriteVector` zurück. Nicht gefundene Einträge erhalten `string.Empty`.
  5. **Optionale Formatkopie (`CopyVectorFormatting`):** Bei `CopyFormat == true` kopiert Excel die gesamte Quellspalte/-zeile und fügt per `PasteSpecial(xlPasteFormats)` nur die Formatierung auf Zielspalte/-zeile ein (`CutCopyMode = 0` räumt die Zwischenablage auf).
- **Laufzeitkomplexität:** **O(N + M)** im Arbeitsspeicher mit nur **4 Bulk-COM-Transfers** – dramatisch schneller als verschachtelte VBA-Schleifen oder hunderte Excel-Formeln.

---

## 5. `RemoveDoubleRowsTool` (`RemoveDoubleRows`)

- **Fachlicher Zweck:** Entfernt Zeilen mit doppelten Schlüsseleinträgen in einer Referenzspalte. Optional können die Anzahl der zusammengefassten Zeilen in einer Ausgabespalte dokumentiert und/oder numerische Mengenwerte aus einer Mengenspalte aufsummiert werden (typisch für Stücklisten-Konsolidierung!).
- **Optionen (`RemoveDoubleRowsOptions`):** `Range`, `Target`, `DeleteEmptyCells`, `ContainsHeader`, `OutputNumMultipleRows`, `OutputColumn`, `OutputSumMultipleRows`, `QuantityColumn`.
- **Ablauf & Algorithmus:**
  1. Bestimmt `bounds`, überspringt bei `ContainsHeader == true` die Startzeile (`StartRow + 1`).
  2. Führt ein `Dictionary<string, (int Row, int Count, double Sum)>(StringComparer.OrdinalIgnoreCase)` als Tracker.
  3. **Top-Down-Schleife (`while (currentRow <= endRow)`):**
     - Leere Schlüsselzellen: Bei `DeleteEmptyCells == true` wird die Zeile gelöscht und `endRow--` angepasst (ohne `currentRow` zu erhöhen, da die Folgezeile nachrückt!); sonst `currentRow++`.
     - Bei bekanntem Schlüssel (`tracker.TryGetValue`): Erhöht `Count` um 1, addiert `rowQuantity` (`ParseToDouble` mit `,`→`.`-Normalisierung) auf `Sum`, löscht die aktuelle Zeile (`EntireRow.Delete(xlShiftUp)`) und dekrementiert `endRow--`.
     - Bei neuem Schlüssel: Speichert `(currentRow, 1, rowQuantity)` und inkrementiert `currentRow++`.
  4. **Nachgelagerte Aggregation:** Schreibt `Count` bzw. `Sum` über `WriteColumn` an die gespeicherten `Row`-Positionen der jeweils ersten (erhalten gebliebenen) Zeile zurück.
- **Korrektheitsdetail:** Da doppelte Zeilen immer *unterhalb* der ersten Fundstelle gelöscht werden, bleiben die gespeicherten `entry.Row`-Indizes im `tracker` während des gesamten Durchlaufs gültig! (Ausnahme-Edge-Case: Falls `DeleteEmptyCells == true` und leere Zeilen *zwischen* bereits erfassten eindeutigen Zeilen liegen, verschieben sich Zeilen darunter nicht, weil leere Zeilen erst bei ihrem Erreichen gelöscht werden – alle bereits im Tracker befindlichen Zeilen liegen *oberhalb* von `currentRow` und verschieben sich daher nie! Sehr saubere Invariante!)

---

## 6. `MarkDoubleRowsTool` (`MarkDoubleRows`)

- **Fachlicher Zweck:** Gruppiert Zeilen mit identischen Einträgen in einer Referenzspalte räumlich direkt untereinander und hebt jede Duplikatgruppe farblich abwechselnd in **Rot** (`#FF0000`) und **Grün** (`#00FF00`) hervor.
- **Optionen (`MarkDoubleRowsOptions`):** `Range`, `Target`, `MarkEmptyCells`, `ContainsHeader`.
- **Ablauf & Algorithmus:**
  1. Iteriert von `currentRow` (ggf. `StartRow + 1` bei `ContainsHeader`) bis `endRow`.
  2. Innere Schleife durchsucht alle Zeilen `searchRow = currentRow + 1 .. endRow` auf Gleichheit (`StringComparison.OrdinalIgnoreCase`).
  3. Findet sie ein Duplikat außerhalb der Zielposition (`searchRow != nextInsertRow`), verschiebt `MoveRow` die komplette Zeile per `sourceRow.Cut()` und `targetRow.Insert(xlShiftDown)` direkt unter den aktuellen Block.
  4. Sobald `groupCount = nextInsertRow - currentRow > 1`, wird der gesamte Zellenblock in `keyCol` abwechselnd mit `ColorTranslator.ToOle(Red)` / `ColorTranslator.ToOle(Green)` eingefärbt (`blockRange.Interior.Color`).
  5. Setzt `currentRow = nextInsertRow` und fährt mit der nächsten Gruppe fort.
- **Komplexität & Reflexion:** O(n²) mit zellweisen COM-Abfragen in der inneren Schleife (`GetCellText`). Für typische Stücklisten im dreistelligen Bereich gut nutzbar, bei sehr großen Tabellen aber spürbar langsamer als eine vorherige Bulk-Auslesung der Schlüsselspalte.

---

## 7. `RemoveEmptyRowsTool` (`RemoveEmptyRows`)

- **Fachlicher Zweck:** Löscht alle vollständig leeren Zeilen innerhalb des gewählten Bereichs (oder gesamten Arbeitsblatts). Eine Zeile wird nur entfernt, wenn **alle** Spalten der Zeile leer sind.
- **Optionen (`RemoveEmptyRowsOptions`):** `Range` (UI bietet gezielt nur `OnlySelectedRows` an), `Target`.
- **Ablauf & Algorithmus:**
  1. Bestimmt `bounds` über `SelectionHelper.ResolveBounds`.
  2. **Bottom-Up-Schleife (`for (int r = bounds.EndRow; r >= bounds.StartRow; r--)`):** Durch Rückwärtsiteration ändert das Löschen einer Zeile (`xlShiftUp`) keine Zeilenindizes der noch zu prüfenden Zeilen oberhalb!
  3. Nutzt Excels native C-Funktion `Application.WorksheetFunction.CountA(rowRange)` – prüft blitzschnell alle 16.384 Spalten einer Zeile in einem einzigen COM-Aufruf statt manuell über Zellen zu iterieren.
  4. Ist `nonBlankCount == 0`, wird `rowRange.Delete(xlShiftUp)` ausgeführt.
- **Randnotiz:**
  - In der parameterlosen `Execute`-Methode (Zeile 18) steht ein kleiner Copy-Paste-Text (`"RemoveHyperlinksTool benötigt..."` statt `RemoveEmptyRowsTool`).
  - Da `RangeSelectionSettings.ColumnLetter` standardmäßig `"A"` ist, ermittelt `SelectionHelper.GetLastRowInColumn` im Modus „ganze Tabelle“ das Tabellenende anhand von Spalte A – Zeilen unterhalb des letzten Eintrags in Spalte A würden nicht erfasst, wenn Spalte A dort leer ist.

---

## 8. `RemoveHyperlinksTool` (`RemoveHyperlinks`)

- **Fachlicher Zweck:** Entfernt sämtliche Hyperlinks in der gewählten Spalte/Auswahl, behält die Zellinhalte bei und stellt die Standard-Schriftformatierung wieder her.
- **Optionen (`RemoveHyperlinksOptions`):** `Range`, `Target`.
- **Ablauf:**
  1. Ermittelt `bounds` über `SelectionHelper.ResolveBounds`.
  2. Erzeugt eine zusammenhängende Range über die gesamte Zielspalte (`StartRow..EndRow`).
  3. Ruft `fullColumnRange.ClearHyperlinks()` im Bulk auf.
  4. Setzt zusätzlich `Font.Underline = xlUnderlineStyleNone` und `Font.ColorIndex = xlColorIndexAutomatic` zurück (wichtiges Excel-Detail: `ClearHyperlinks()` entfernt standardmäßig nur die Link-Funktion, belässt aber oft blaue/unterstrichene Optik).

---

## 9. `CableGlandAssignmentTool` (`CableGlandAssignment`)

- **Fachlicher Zweck:** Importiert die standardisierte Firmen-Zuordnungstabelle für Kabel ↔ Kabelverschraubungen aus einer zentralen Excel-Vorlage auf dem Netzlaufwerk (`Q:\TEXTA\FORMULAR\TB1\TB1_Vor01.xls`, Tabellenblatt `#019`) als neues Blatt `"Verschraubungen"` in die Zielmappe.
- **Optionen (`CableGlandAssignmentOptions`):** `Target` (`OutputTargetSettings`).
- **Ablauf & Besonderheiten:**
  1. Prüft in `OpenWorkbook`, ob `TB1_Vor01.xls` bereits in Excel geöffnet ist (`wasAlreadyOpen`), um eine vom Anwender geöffnete Vorlage am Ende nicht ungewollt zu schließen.
  2. Falls nicht offen: Öffnet die Datei mit `UpdateLinks: 0`, `ReadOnly: true`, `AddToMru: false` (verhindert lästige Verknüpfungsdialoge, Schreibsperren auf dem Netzlaufwerk und Verschmutzung der „Zuletzt verwendet“-Liste).
  3. Kopiert Blatt `#019` hinter das Zielblatt (`sourceSheet.Copy(After: placeholderSheet)`), benennt es in `"Verschraubungen"` um und aktualisiert `ctx.TargetWorksheet`.
  4. Falls `Destination != CurrentSheet`: Löscht das temporär von `MacroPipeline.SetupDestination` angelegte Platzhalterblatt (`placeholderSheet.Delete()`).
  5. Selektiert Zelle `A2` und schließt im `finally`-Block `sourceWorkbook` (nur wenn `!wasAlreadyOpen`) ohne zu speichern (`SaveChanges: false`).
- **Randfall:** Existiert bereits ein Arbeitsblatt namens `"Verschraubungen"` in der Zielmappe, wirft Excel beim Umbenennen eine `COMException` (wird von `MacroPipeline` sauber abgefangen und als Fehler gemeldet).
