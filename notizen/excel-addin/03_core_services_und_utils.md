# 03 – Detailanalyse: Host (`AddInTB1`), Core, Modelle, Services & Utilities (`Macros`)

> **Zweck dieser Notiz:** Vollständige technische Referenz aller Infrastruktur-, Modell-, Service- und Hilfsklassen außerhalb der eigentlichen Makro-Tools und WPF-Dialoge.

---

## 1. Host-Projekt `AddInTB1`

### `ThisAddIn.cs`
- Einstiegspunkt der VSTO-Runtime (`ThisAddIn_Startup` / `ThisAddIn_Shutdown`).
- Setzt `Globals.Ribbons.Ribbon1.App = Application`, damit das Ribbon direkten Zugriff auf die Excel-Instanz hat.
- Abonniert zwei Excel-Application-Events:
  - `Application.WorkbookBeforeSave` → ruft `MacroUndoManager.PurgeBackups(wb)` auf.
  - `Application.WorkbookBeforeClose` → ruft `MacroUndoManager.PurgeBackups(wb)` auf.
- **Wichtig:** Es findet beim Start **kein** asynchrones Warmup oder Vorladen von FactWork statt (entgegen älterer Entwurfsdokumente). `ThisAddIn_Shutdown` ist leer.

### `Ribbon1.cs` & `Ribbon1.Designer.cs`
- Definiert einen benutzerdefinierten Ribbon-Tab **`F.EE TB1-Tool`** (`RibbonType = "Microsoft.Excel.Workbook"`) mit 3 Gruppen:
  1. `group3` (**Allgemein**): `undoButton` (initial `Enabled = false`).
  2. `group1` (**Allgemeine Funktionen**): 8 Buttons (`SplitBmkButton`, `FactworkDataImportButton`, `FactworkHyperlinkButton`, `RemoveHyperlinksButton`, `RemoveEmptyRowsButton`, `SxWReferenceButton`, `RemoveDoubleRowsButton`, `MarkDoubleRowsButton`).
  3. `group2` (**Allgemein Info**): `CableGlandAssignmentButton`.
- `Ribbon1_Load`:
  - Befüllt alle `Label`- und `SuperTip`-Texte dynamisch aus `Macros.Properties.Resources` (zentrale Textpflege).
  - Bindet `MacroUndoManager.StateChanged` an `undoButton.Enabled = MacroUndoManager.CanUndo`.
- `undoButton_Click`: Ruft `MacroUndoManager.RestoreLast(Globals.ThisAddIn.Application)` auf.
- Jeder Werkzeug-Click-Handler folgt dem einheitlichen 3-Zeilen-Muster:
  ```csharp
  var viewModel = new <Tool>ViewModel(App);
  var window = new TB1Dialogs.Views.<Tool>ExecuteWindow(viewModel, App);
  ShowCenteredDialog(window);
  ```
- `ShowCenteredDialog` setzt `WindowStartupLocation.CenterOwner` und ruft `window.ShowDialog()` auf.

---

## 2. Kern-Infrastruktur `Macros.Core`

### `IMacro.cs`
- `IMacro`:
  - `string Id { get; }` – eindeutiger technischer Schlüssel (wird u. a. als Key im `DialogSettingsStore` verwendet).
  - `string Name { get; }` – lokalisierter Anzeigename aus `Resources.resx`.
  - `string Description { get; }` – ausführliche Beschreibung für Info-Popup und Ribbon-SuperTip.
  - `MacroResult Execute(MacroExecutionContext context);`
- `IMacro<in TOptions> : IMacro`:
  - Kontravarianter Typparameter `in TOptions`.
  - `MacroResult Execute(MacroExecutionContext context, TOptions options);`

### `ExecutionDestination.cs`
- Enum mit 3 Zielstrategien: `CurrentSheet`, `NewSheet`, `NewWorkbook`.

### `MacroExecutionContext.cs`
- Kapselt den Laufzeitkontext eines Makro-Durchlaufs:
  - `Excel.Application Application { get; }`
  - `Excel.Workbook TargetWorkbook { get; set; }` (initial `application.ActiveWorkbook`)
  - `Excel.Worksheet SourceWorksheet { get; }` (initial `application.ActiveSheet as Excel.Worksheet`)
  - `Excel.Worksheet TargetWorksheet { get; set; }` (initial `SourceWorksheet`, wird durch `MacroPipeline.SetupDestination` ggf. umgebogen)
  - `Excel.Range SelectedRange { get; }` (`application.Selection as Excel.Range`, `null` falls Chart/Shape markiert)
  - `List<string> Warnings { get; }` + Hilfsmethode `AddWarning(string message)` (ignoriert leere Strings).

### `MacroResult.cs`
- Unveränderliches Rückgabeobjekt mit Factory-Methoden:
  - Eigenschaften: `IsSuccess`, `Message`, `Exception`, `IReadOnlyList<string> Warnings`.
  - Factory-Methoden: `Success(message, warnings)`, `Warning(message, warnings)` (`IsSuccess = true`), `Failure(message, exception)` (`IsSuccess = false`).

### `MacroPipeline.cs`
Zentrale statische Ausführungssteuerung: `Run(Excel.Application app, ExecutionDestination destination, Action<MacroExecutionContext> action)`:
1. **Validierung:** Prüft `app != null` (sonst `MacroResult.Failure`) und `action != null` (`ArgumentNullException`).
2. **Kontextaufbau:** `new MacroExecutionContext(app)`.
3. **Blattschutzprüfung:** Ist `SourceWorksheet.ProtectContents == true` und `destination == CurrentSheet`, wird sofort mit verständlicher Fehlermeldung abgebrochen.
4. **State-Capture:** `ExcelStateGuard.Capture(app)` merkt sich `ScreenUpdating`, `DisplayAlerts`, `EnableEvents`.
5. **Ausführung (`try`):**
   - Bei `CurrentSheet`: `MacroUndoManager.CreateSnapshot(context.SourceWorksheet)`.
   - `SetupDestination(context, destination)`:
     - `NewSheet`: `SourceWorksheet.Copy(After: SourceWorksheet)` → `TargetWorksheet = ActiveSheet`.
     - `NewWorkbook`: `SourceWorksheet.Copy()` (ohne Parameter erzeugt Excel automatisch eine neue Arbeitsmappe!) → `TargetWorksheet = ActiveSheet`.
     - `CurrentSheet`: `TargetWorksheet = SourceWorksheet`.
   - `originalState.ApplyOptimizations()`: setzt `ScreenUpdating`, `DisplayAlerts`, `EnableEvents` auf `false`.
     - *Hinweis:* Der XML-Kommentar erwähnt automatische Neuberechnung (`Calculation`), im Code wird `Application.Calculation` jedoch nicht umgeschaltet.
   - Ruft `action(context)` auf und liefert `MacroResult.Success(warnings: context.Warnings)`.
6. **Fehlerisolierung (`catch (Exception ex)`):** Fängt alle Fehler ab und liefert `MacroResult.Failure($"Unerwarteter Fehler bei der Ausführung: {ex.Message}", ex)`.
7. **Aufräumen (`finally`):**
   - `originalState.Restore()` stellt die ursprünglichen Excel-Flags wieder her.
   - `ActivateTargetWindow(context, destination)`: Aktiviert das Zielblatt; bei `NewWorkbook` startet ein 50-ms-`System.Windows.Forms.Timer`, der nach dem Schließen des WPF-Dialogs die neue Arbeitsmappe nach vorn holt (`targetWb.Activate()`, `targetSheet.Activate()`, `targetWin.Activate()`, Win32 `SetForegroundWindow`).

### `MacroUndoManager.cs`
Statischer 1-Stufen-Undo-Manager für `CurrentSheet`-Operationen:
- **Zustand:** `_backupSheetName`, `_originalSheetName`, `_targetWorkbookName`, `CanUndo`, `event Action StateChanged`.
- **`CreateSnapshot(Excel.Worksheet sourceWs)`:**
  - Löscht ggf. vorheriges Backup derselben Mappe (`ClearPreviousBackup`).
  - Erzeugt eindeutigen Namen `("_bkp_" + Guid.NewGuid().ToString("N")).Substring(0, 25)`.
  - Kopiert `sourceWs` direkt dahinter, benennt es um, setzt `XlSheetVisibility.xlSheetVeryHidden`, reaktiviert `sourceWs`, löst `StateChanged` aus und gibt `backupWs` per `Marshal.ReleaseComObject` frei.
- **`RestoreLast(Excel.Application app)`:**
  - Prüft `CanUndo`, `ActiveWorkbook != null` sowie Übereinstimmung mit `_targetWorkbookName` (case-insensitive).
  - Deaktiviert `DisplayAlerts`, blendet Backup wieder ein (`xlSheetVisible`), löscht das modifizierte Blatt, benennt das Backup auf `_originalSheetName` zurück, aktiviert es, setzt Zustand zurück und feuert `StateChanged`.
- **`PurgeBackups(Excel.Workbook wb)`:**
  - Iteriert über `wb.Worksheets`, löscht alle Blätter mit Präfix `"_bkp_"` und setzt `_backupSheetName = null`.

---

## 3. Konstanten & Datenmodelle (`Macros.Constants`, `Macros.Models`)

### Konstanten
- **`FactworkLanguages.cs`:** `German = "Deutsch"`, `English = "Englisch"` + Reflection-generierte Liste `All`.
- **`FactworkPropertyNames.cs`:** Definiert **21 UI-Attributnamen** (`FW-Nr.`, `BestellNr`, `Bezeichnung 1`, `Bezeichnung 2`, `EK-Preis`, `EK-Preis x ME`, `Herst.-/Typ-Nr.`, `Lieferant`, `Preis-Datum`, `Preis-Einheit`, `Rabatt`, `Teileart`, `VK-Preis`, `VK-Preis x ME`, `Verlustleistung`, `VE`, `EK-ME lfd. Jahr`, `EK-ME Vorjahr`, `Lagerbestand`, `freier Lagerbestand`, `UL-Zertifikat`) + Reflection-Liste `All`. Expliziter Kommentar weist darauf hin, dass dies UI-Anzeigenamen sind und intern auf die technischen FactWork-/POET-Feldnamen gemappt werden.

### Basismodelle
- **`RangeBounds.cs`:** Unveränderliches `readonly struct` (`StartRow`, `EndRow`, `InputColumnIndex`, `RowCount`, `IsValid`, `ShiftStartRow`, `ShiftRows`, `Equals`/`GetHashCode`).
- **`Settings.cs`:** Wiederverwendbare Konfigurations-Bausteine:
  - `RangeSelectionSettings` (`ColumnLetter = "A"`, `OnlySelectedRows`, `OnlySelection`)
  - `HeaderSettings` (`AddHeader`, `HeaderNewLine`)
  - `OutputTargetSettings` (`Destination = ExecutionDestination.CurrentSheet`)

### Werkzeug-Optionsmodelle (`Macros/Models/Options/`)
Alle 9 Optionsklassen sind reine, JSON-serialisierbare POCOs:
1. `CableGlandAssignmentOptions`: `Target` (`OutputTargetSettings`).
2. `FactworkDataImportOptions`: `Range`, `Header`, `Target`, `IsInputArticleNumber = true`, `IsAmountChecked`, `InputAmountColumn = "B"`, `SelectedLanguage = "Deutsch"`, `ObservableCollection<ArticleMappingEntry> Mappings` (Default: alle 21 FactWork-Attribute auf Spalten `C` bis `W`, alle `IsChecked = true`).
3. `FactworkHyperlinkOptions`: `Range`, `Target`, `IsInputArticleNumber = true`.
4. `MarkDoubleRowsOptions`: `Range`, `Target`, `MarkEmptyCells`, `ContainsHeader`.
5. `RemoveDoubleRowsOptions`: `Range`, `Target`, `DeleteEmptyCells`, `ContainsHeader`, `OutputNumMultipleRows`, `OutputColumn = "A"`, `OutputSumMultipleRows`, `QuantityColumn = "A"`.
6. `RemoveEmptyRowsOptions`: `Range`, `Target`.
7. `RemoveHyperlinksOptions`: `Range`, `Target`.
8. `SplitBmkStringOptions`: `Range`, `Header`, `Target`, `DelimiterSettings` (`ObservableCollection<string> Delimiters` mit Default `{"==", "++", "=", "+", "-"}`, automatisch auf mindestens 5 Einträge aufgefüllt, + `RemoveDelimiter`).
9. `SxWReferenceOptions`: `SxWTargetSettings Target` (`IsColumn`, `ReferenceCoordinate`, `ValueCoordinate`), `SxWSourceSettings Source` (zusätzlich `WorkbookName`, `WorksheetName`), `CopyFormat`.

---

## 4. ERP-Services (`Macros.Services`)

### `FactworkArticleService.cs` (656 Zeilen – Kernstück der ERP-Integration)
Implementiert `IDisposable` und kapselt sämtliche COM- und POET-Datenbankzugriffe auf FactWork:

1. **Initialisierung (`Initialize`):**
   - Instanziiert `new Factwork_VB_DataExchange()` (COM-Server `MSOfficeDataExchange`) und holt `IFactwork_VB_Artikel` über `GetIArtikel()`.
2. **Zweistufige Artikel-ID-Auflösung (`ResolveArticleId`):**
   - Ist `isInputArticleNumber == true`, wird die Eingabe direkt als FactWork-`ArtikelID` verwendet.
   - Andernfalls Lookup im `_articleIdCache` (`StringComparer.OrdinalIgnoreCase`).
   - Cache-Miss → Stufe 1: `_fwArticle.GetArtikelAusBestellNummer(inputNumber)`.
   - Fallback → Stufe 2: OQL-Query auf der POET-Datenbank:
     `select * from PtArtikelExtent as x where x.Herstellernummer="{manufacturerNumber}"` (Kontext `"PtArtikelBase"`), aus Ergebnis `row.GetValue("ArtikelID")`.
   - Ergebnis (auch Misserfolg als `string.Empty` = **Negativ-Caching**) wird in `_articleIdCache` gespeichert.
3. **Zweistufiges Attribut-Caching (`GetOrLoadArticleData` + `BuildResultsForAmount`):**
   - Cache-Schlüssel: `$"{articleId}|{normalizedLang}"` (Standard `"DE"`).
   - Bei Cache-Miss lädt `FetchArticleDataFromCom` das generische Artikel-COM-Objekt (`_fwArticle.GetGenericArtikel(articleId)`) und extrahiert **nur die in `paramSet` angeforderten Felder**.
   - **Lazy Supplier Loading:** Eine Closure `Func<dynamic> GetSupplier` ruft `GetFirstSupplier(article)` (`article.GetSet("Lieferanten")`) erst dann auf, wenn tatsächlich ein lieferantenabhängiges Attribut (`OrderNumber`, `Supplier`, `PriceUnit`, `PurchasePrice`, `Discount`, `PriceDate`) benötigt wird.
   - **Mengenberechnung außerhalb des Caches:** `EK-Preis x ME` und `VK-Preis x ME` speichern im Cache den reinen Einzelpreis; `BuildResultsForAmount` multipliziert diesen pro Zeile dynamisch mit `amount`. Dadurch bleibt der Cache wiederverwendbar, selbst wenn derselbe Artikel mehrfach mit unterschiedlichen Stückzahlen in der Stückliste vorkommt!
4. **Datenquellen der 21 Attribute im Detail:**
   - **Direkte Artikel-Felder (`article.GetValue(...)`):** `Herstellernummer`, `VerpackungsEinheit`, `Bezeichnung`, `Bezeichnung2`.
   - **Lieferanten-Objekt (`getSupplier()`):** `Bestellnummer`, `Lieferant.Name1`, `PreisEinheit` (Fallback `1.0`), `EK_Preise.Preis`, `EK_Preise.PreisDatum`, `pRabattGruppe.RabattSatz`.
   - **Verkaufspreis (`GetUnitSalesPrice`):** `VK_Preise.Preis / PreisEinheit` (Stückpreis-Normierung; bei `EK-Preis` wird `EK_Preise.Preis` direkt ohne Division durch `PreisEinheit` übernommen).
   - **POET-Zusatzmerkmale (`_dataExchange.PoetHasProperty` / `PoetGetProperty`):** `"Teileart [P8]"`, `"UL-Zertifikat: USA"`, `"Verlustleistung"`.
   - **Direkte `IFactwork_VB_Artikel`-Methoden:** `GetLagerbestand(articleId)`, `GetFreienLagerbestand(articleId, ref freeStock)`.
   - **Mehrsprachigkeit (`LoadDescriptionsIfNeeded`):** Lädt erst deutsche Standard-Bezeichnungen; bei nicht-deutscher Sprache iteriert `TryLoadTranslatedDescriptions` über das COM-Set `article.GetSet("Sprachen")`, matcht Sprachkürzel/Namen (`EN`/`ENGLISCH`, `FR`/`FRANZÖSISCH`, `IT`/`ITALIENISCH`, `ES`/`SPANISCH`) und splittet den mehrzeiligen `Text` am Zeilenumbruch auf `Bezeichnung 1` und `Bezeichnung 2`.
   - **Jahres-Einkaufsmengen (`QueryAnnualQuantities`):** OQL-Abfrage `select * from PtEKInfoExtent x where ((PtArtikel)x.Artikel).ArtikelID="{articleId}"` auf `"PtEKInfo"`, summiert `UmsaetzeLetztesJahr.SummeMenge` und `UmsaetzeAktuellesJahr.SummeMenge` über alle Treffer.
   - **Datenbankhandle (`GetDatabase`):** Lazy-cached `_database` entweder über das aktuelle Artikel-Objekt oder (falls vor dem ersten Artikel benötigt, z. B. bei Herstellernummer-Suche) über einen Dummy-Abruf `GetGenericArtikel("1")`.
5. **Typkonvertierung & Kulturbehandlung:**
   - `TryConvertToDouble` akzeptiert `double`/`int`/`decimal` sowie Strings im deutschen (`de-DE`) und invarianten Zahlenformat.
   - `ParseDateOrText` parst deutsche Datumsangaben zu `DateTime` für echte Excel-Datumswerte.
6. **Ressourcenfreigabe (`Dispose`):**
   - Leert beide Caches und ruft `ReleaseCom` auf `_database`, `_fwArticle` und `_dataExchange` auf.

### `FactworkLinkService.cs`
Implementiert `IDisposable` zur Erzeugung von FactWork-Deep-Links:
- Initialisiert `Factwork_VB_DataExchange` + `IFactwork_VB_Artikel`.
- `TryGetArticleHyperlink(inputNumber, isInputArticleNumber, out linkUrl, out displayText)`:
  - Löst Bestellnummern ggf. via `_fwArticle.GetArtikelAusBestellNummer` auf.
  - Lädt `genericArticle = _fwArticle.GetGenericArtikel(articleNumber)` und liest die interne `stringId = genericArticle.GetStringID()`.
  - Baut das FactWork-URI-Schema zusammen:
    `factwork://OpenView?ID=139&REFID=<UrlEncode(stringId)>&BASE=<letzte 2 Zeichen von GetDatabase().GetLogicalName()>`
  - Nutzt eine eigene strikte `UrlEncode`-Methode (alle Nicht-Alphanumerischen Zeichen werden als `%XX` hex-kodiert).
  - `displayText`: Bei Eingabe als FactWork-Nummer die kanonische `ArtikelID`, bei Bestellnummer die ursprüngliche `inputNumber`.

---

## 5. Hilfsklassen (`Macros.Utils`)

| Klasse | Verantwortlichkeit & technische Details |
| :--- | :--- |
| **`LetterColumnToIndex`** | Bi-direktionale Konvertierung zwischen Excel-Spaltenbuchstaben und 1-basierten Spaltenindizes (Base-26 ohne Null, `A` ↔ `1`, `Z` ↔ `26`, `AA` ↔ `27`, `XFD` ↔ `16384`). `GetIndices` filtert Leerwerte und dedupliziert per `.Distinct()`. Ungültige Eingaben fallen sicher auf `1` / `"A"` zurück. |
| **`SelectionHelper`** | Berechnet `RangeBounds` aus `RangeSelectionSettings` in 3 Modi: (1) `OnlySelection`: Zeilen + Spalte direkt aus `selectedRange`; (2) `OnlySelectedRows`: Zeilen aus `selectedRange`, Spalte aus `ColumnLetter`; (3) Gesamte Spalte: Zeile `1` bis `GetLastRowInColumn` (springt von der untersten Excel-Zeile via `End[xlUp]` nach oben und prüft den Spezialfall leerer Zeile 1). `ResolveBounds` wirft bei leerem Ergebnis eine verständliche Exception. |
| **`HeaderHelper`** | Schreibt formatierte Überschriften in Zeile 1 (Textformat `"@"`, zentriert, fett, hellgelber Hintergrund `0xE0FFFF` in BGR-Kodierung). Bei `HeaderNewLine == true` wird zuvor eine neue Zeile 1 per `xlShiftDown` eingefügt. Fixiert danach die oberste Zeile via `FreezeTopRow` (`SplitRow = 1`, `FreezePanes = true`). Berechnet anschließend die verschobenen `RangeBounds` (`CalculateBounds`), damit die eigentlichen Datenzeilen korrekt adressiert bleiben. |
| **`FormattingHelper`** | Stellt `AutofitColumns` bereit (entweder als Bereich `startIndex..startIndex+numColumns-1` oder beliebige `List<int>`), ruft `col.AutoFit()` auf und gibt jedes Spalten-COM-Objekt sofort frei. |
