# 02 – Softwaretechnische Grundprinzipien, Entwurfsmuster und COM-Konzepte

> **Zweck dieser Notiz:** Fundierte Aufarbeitung aller Architekturprinzipien, Entwurfsmuster und Excel-/COM-Spezifika im aktuellen C#-Code – inklusive ehrlicher Einordnung von Kompromissen und pragmatischen Abwägungen für den Praxisbericht.

---

## 1. Bewertung der SOLID-Prinzipien am realen Code

Das Add-In folgt den SOLID-Prinzipien nicht dogmatisch, sondern pragmatisch dort, wo sie Wartbarkeit und Erweiterbarkeit spürbar erhöhen:

| Prinzip | Umsetzungsgrad | Beleg im Ist-Code | Bewusste Einschränkungen / Befunde |
| :--- | :--- | :--- | :--- |
| **S – Single Responsibility** | **Hoch** | Strikte Projektgrenzen (`AddInTB1` / `TB1Dialogs` / `Macros`); Aufspaltung in Pipeline (`MacroPipeline`), Undo (`MacroUndoManager`), ERP-Services (`FactworkArticleService`, `FactworkLinkService`), Helper (`SelectionHelper`, `HeaderHelper`, `FormattingHelper`, `LetterColumnToIndex`) und Einstellungs-Store (`DialogSettingsStore`). | `MacroViewModelBase` zeigt Fehlermeldungen/Warnungen direkt über `System.Windows.MessageBox.Show` an (keine abstrahierte `IDialogService`-Schnittstelle – bewusst schlank gehalten). |
| **O – Open-Closed** | **Weitgehend** | Neue Werkzeuge implementieren `IMacro<TOptions>`, erhalten via `MacroPipeline.Run(...)` automatisch Blattschutzprüfung, Undo, UI-Optimierung, Fehlerisolierung und Zielrouting; im UI reicht ein schlankes ViewModel auf Basis von `MacroViewModelBase<TTool, TOptions>` plus Komposition bestehender `UserControls`. | Neue Buttons werden manuell im Ribbon-Designer (`Ribbon1.cs`) verdrahtet (kein dynamisches Plugin-Discovery per Reflection – bei 9 Werkzeugen unnötige Komplexität). |
| **L – Liskov Substitution** | **Teilweise** | Alle Werkzeuge teilen den Basistyp `IMacro` (`Id`, `Name`, `Description`, `Execute(context)`). | **Wichtige Code-Beobachtung:** Alle 9 Werkzeuge verlangen zwingend ein Options-Objekt; ihre parameterlose Basismethode `Execute(context)` ist nicht regulär ausführbar. Zudem ist die Fehlerreaktion uneinheitlich: 5 Tools geben `MacroResult.Failure(...)` zurück, 4 Tools (`MarkDoubleRowsTool`, `RemoveDoubleRowsTool`, `SplitBmkStringTool`, `SxWReferenceTool`) werfen `NotSupportedException`. Ein blindes Substituieren über `IMacro.Execute(ctx)` verletzt daher das LSP. |
| **I – Interface Segregation** | **Teilweise** | Schlanke Trennung in `IMacro` (Basis-Metadaten) und `IMacro<in TOptions> : IMacro` (parametrisierte Ausführung, kontravarianter Typparameter `in`). | Bewusster Verzicht auf 1:1-Interfaces für Services (`FactworkArticleService`) und statische Helper (YAGNI: es existiert genau ein Ziel-ERP-System). |
| **D – Dependency Inversion** | **Bewusst minimal** | An Schlüsselstellen vorhanden: `MacroPipeline.Run` arbeitet gegen das Delegate `Action<MacroExecutionContext>`, `MacroViewModelBase` gegen `IMacro<TOptions>`, Views gegen Datenkontext-Bindings/Commands. | Konkrete ViewModels instanziieren ihre Tools direkt (`new FactworkDataImportTool()`), Tools instanziieren Services lokal im `using`-Block (`new FactworkArticleService()`). **Begründung:** Deterministischer COM-Lebenszyklus (`IDisposable` sofort am Blockende), kein Overengineering durch DI-Container in einem kompakten VSTO-Add-In. |

---

## 2. Eingesetzte Entwurfsmuster (Design Patterns)

### 2.1 Execution Pipeline / Execute-Around-Method Pattern (`MacroPipeline`)
- **Problem:** Jedes Excel-Makro benötigt identische Querschnittsaufgaben: Null-/Blattschutzprüfung, Sichern/Wiederherstellen von Excel-UI-Flags, Undo-Snapshot, Blatt-Klonen für `NewSheet`/`NewWorkbook`, zentrale Exception-Behandlung und Fensterfokus-Korrektur.
- **Lösung:** `MacroPipeline.Run(app, destination, Action<MacroExecutionContext> action)` kapselt den gesamten Lebenszyklus. Das einzelne Werkzeug übergibt nur seine fachliche Kernlogik als Lambda-Delegate `ctx => { ... }`.
- **Nutzen:** Beseitigt massive Code-Duplikation (DRY) und garantiert per `try/catch/finally`, dass Excel niemals in einem „eingefrorenen“ Zustand (`ScreenUpdating = false`, `EnableEvents = false`) zurückbleibt.

### 2.2 State Guard / RAII-ähnliches Memento-Muster (`ExcelStateGuard`)
- Privater, versiegelter Typ (`private sealed class ExcelStateGuard`) innerhalb von `MacroPipeline`.
- `Capture(app)` liest den aktuellen Zustand von `ScreenUpdating`, `DisplayAlerts` und `EnableEvents` defensiv aus (jeweils in eigenem `try/catch`).
- `ApplyOptimizations()` deaktiviert diese Flags für maximalen Durchsatz.
- `Restore()` stellt im `finally`-Block exakt die **ursprünglichen** Werte in umgekehrter Reihenfolge wieder her (`EnableEvents` → `DisplayAlerts` → `ScreenUpdating`), statt pauschal `true` zu erzwingen.

### 2.3 Result Object Pattern (`MacroResult` + `MacroExecutionContext.Warnings`)
- Statt Exceptions bis in die UI durchschlagen zu lassen, liefert `Execute(...)` immer ein `MacroResult` mit `IsSuccess`, `Message`, optionaler `Exception` und einer schreibgeschützten Liste `Warnings`.
- **Trennung harter Fehler vs. fachlicher Warnungen:** Ein nicht auflösbarer Artikel in Zeile 42 bricht keinen 500-Zeilen-Import ab, sondern wird über `ctx.AddWarning(...)` gesammelt (und im `FactworkDataImportTool` zusätzlich per `HashSet` dedupliziert). Nach Abschluss zeigt `MacroViewModelBase` bis zu 10 Warnungen gebündelt an.

### 2.4 Snapshot-basiertes Undo-Muster (`MacroUndoManager`)
- **Problem in Excel-COM:** Sobald ein VSTO-Add-In Zellen oder Zeilen über COM verändert, löscht Excel aus technischen Gründen seinen eigenen Undo-Stack (`Strg+Z` wird wirkungslos).
- **Lösung:** Vor jeder In-Place-Ausführung (`ExecutionDestination.CurrentSheet`) klont `MacroUndoManager.CreateSnapshot` das aktive Blatt direkt dahinter, vergibt einen eindeutigen Namen (`_bkp_<guid>`, auf 25 Zeichen gekürzt wegen Excels 31-Zeichen-Limit) und setzt `Visible = xlSheetVeryHidden` (für Benutzer auch über das normale Excel-Kontextmenü „Einblenden“ unsichtbar).
- **Observer-Kopplung:** Über das statische Event `MacroUndoManager.StateChanged` aktualisiert `Ribbon1` automatisch `undoButton.Enabled`.
- **Cleanup:** `ThisAddIn` hängt sich an `WorkbookBeforeSave` und `WorkbookBeforeClose` und ruft `PurgeBackups(wb)` auf, damit niemals temporäre `_bkp_*`-Blätter mitgespeichert werden.

### 2.5 Generic Template Method Pattern (`MacroViewModelBase<TTool, TOptions>`)
- Abstrahiert den kompletten Dialog-Lebenszyklus für alle 9 Werkzeuge in einer einzigen generischen Basisklasse:
  - Lädt gespeicherte Optionen via `DialogSettingsStore.Load<TOptions>(Tool.Id)`.
  - Stellt `Name`, `Description`, `Options`, `OkClose` sowie `ExecuteCommand`, `CancelCommand` und `ShowInfoCommand` bereit.
  - Definiert `protected virtual bool CanExecute() => true;` als Erweiterungspunkt (Hook) für werkzeugspezifische Eingabevalidierung.
  - Führt das Tool aus, hält bei Fehlern den Dialog offen (damit der Anwender Eingaben korrigieren kann), speichert Einstellungen **nur bei Erfolg**, zeigt gesammelte Warnungen an und signalisiert das Schließen entkoppelt über `event Action RequestClose`.
- **Ergebnis:** 8 von 9 konkreten ViewModels umfassen nur **14 bis 31 Zeilen Code**.

### 2.6 Composition over Inheritance (Options-Modelle & WPF-UserControls)
- **Datenmodelle (`Macros/Models/Settings.cs`):** Wiederkehrende Konfigurationsblöcke wurden nicht über tiefe Vererbungshierarchien, sondern als wiederverwendbare Komponenten-Klassen modelliert:
  - `RangeSelectionSettings` (`ColumnLetter`, `OnlySelectedRows`, `OnlySelection`)
  - `HeaderSettings` (`AddHeader`, `HeaderNewLine`)
  - `OutputTargetSettings` (`Destination`)
  - Jede konkrete Optionsklasse (z. B. `SplitBmkStringOptions`, `FactworkDataImportOptions`) komponiert genau die benötigten Bausteine.
- **UI-Komponenten (`TB1Dialogs/Controls/`):** Analog zu den Datenbausteinen existieren 6 modulare WPF-`UserControls`, die ihre Daten per `DependencyProperty` (`FrameworkPropertyMetadataOptions.BindsTwoWayByDefault`) und `RelativeSource AncestorType=UserControl` (ohne Überschreiben des `DataContext`!) nach außen binden.

### 2.7 MVVM (Model-View-ViewModel) & Command Pattern
- Deklarative XAML-Views mit `d:DataContext` für Design-Time-Unterstützung.
- `ViewModelBase` implementiert `INotifyPropertyChanged` mit `[CallerMemberName]` und generischem `SetField<T>`.
- `RelayCommand` implementiert `ICommand` und verknüpft `CanExecuteChanged` direkt mit WPFs `CommandManager.RequerySuggested` (Buttons aktivieren/deaktivieren sich automatisch bei jeder Benutzereingabe).
- Wertkonvertierung über `EnumBooleanConverter` (für `ExecutionDestination`-RadioButtons) und `InverseBooleanConverter` (für gegenseitig exklusive RadioButtons/CheckBoxen).

### 2.8 Facade, Lazy Loading & Two-Tier Caching (`FactworkArticleService`)
- Kapselt die komplexe, untypisierte `dynamic`/COM-Welt von FactWork und POET hinter einer typsicheren C#-Fassade (`TryGetArticleValues(...)`).
- **Zweistufiger Cache:**
  1. `_articleIdCache`: Bestell-/Herstellernummer → FactWork-`ArtikelID` (inkl. **Negativ-Caching** als `string.Empty`, um wiederholte Fehl-Abfragen gegen POET zu vermeiden).
  2. `_articleDataCache`: `"ArticleID|Language"` → extrahierte Attribut-Werte (Stückpreise werden mengenneutrale gecacht; `SalesPriceTimesQty`/`PurchasePriceTimesQty` werden erst pro Zeile in `BuildResultsForAmount` mit `amount` multipliziert).
- **On-Demand / Lazy Loading:** Lieferanten-COM-Objekt (`GetFirstSupplier`), Übersetzungsset (`Sprachen`), POET-Datenbankhandle (`GetDatabase`) und Jahresumsatz-OQL (`PtEKInfoExtent`) werden nur geladen, wenn die jeweiligen Parameter tatsächlich angefordert wurden.

### 2.9 Single Source of Truth (Reflection & `.resx`)
- `FactworkPropertyNames.All` und `FactworkLanguages.All` sammeln per Reflection alle `public const string`-Felder der Klasse automatisch in einer `IReadOnlyList<string>` für UI-ComboBoxen.
- Alle deutschen Werkzeugnamen und Info-Beschreibungen liegen zentral in `Macros/Properties/Resources.resx` und werden sowohl vom Ribbon (`Ribbon1_Load`) als auch von den Werkzeugen (`IMacro.Name`/`Description`) und damit den Dialog-Headern genutzt.

### 2.10 Value Object / Immutability (`RangeBounds`)
- `RangeBounds` ist ein unveränderliches `public readonly struct` mit `IEquatable<RangeBounds>`, berechneten Eigenschaften (`RowCount`, `IsValid`) und funktionalen Transformationsmethoden (`ShiftStartRow(delta)`, `ShiftRows(delta)`), die neue Instanzen zurückgeben statt bestehenden Zustand zu mutieren (besonders sauber beim Einfügen einer Kopfzeile in `HeaderHelper`).

---

## 3. Excel-COM-Interop, Performance & WPF-Integration

Die Entwicklung von VSTO-Add-Ins bringt plattformspezifische Herausforderungen mit sich, die im Code gezielt adressiert werden:

### 3.1 Minimierung von COM-Roundtrips durch Bulk-Array-I/O (`object[,]`)
- Jeder einzelne Zugriff auf `ws.Cells[r, c].Value2` überschreitet die Managed-to-COM-Grenze (RCW-Aufruf) und ist um Größenordnungen langsamer als reine RAM-Operationen.
- Die datenintensiven Werkzeuge (`FactworkDataImportTool`, `SplitBmkStringTool`, `SxWReferenceTool`) lesen ganze Spalten/Zeilen mit einem einzigen `range.Value2`-Aufruf in ein **1-basiertes 2D-Array `object[,]`**, verarbeiten alle Daten rein im Arbeitsspeicher und schreiben das Ergebnis als `object[,]` in einem Rutsch zurück.
- **Excel-Spezialfall (1-Zellen-Bereich):** Enthält eine Range nur 1 Zelle (`rowCount == 1`), liefert Excel über `Value2` keinen `object[,]`-Array, sondern einen einzelnen Skalar (`object`). Alle drei Bulk-Tools fangen diesen Sonderfall explizit ab!

### 3.2 Deterministische COM-Speicherfreigabe (`Marshal.ReleaseComObject`)
- COM-Objekte werden in .NET durch *Runtime Callable Wrappers* (RCW) gekapselt. Bleiben Referenzen bis zur Garbage Collection offen, kann Excel im Hintergrund hängen bleiben oder Speicher/Handles verlieren.
- Im gesamten Projekt werden `Excel.Range`, `Excel.Worksheet`, `Excel.Workbook`, `Excel.Window` sowie FactWork-COM-Objekte systematisch in `try/finally`-Blöcken oder `IDisposable.Dispose()` über `Marshal.ReleaseComObject(...)` freigegeben.
- **Musterbeispiel für die „Two-Dot-Rule“:** `FactworkDataImportTool.GetColumnRange` speichert `cellStart` und `cellEnd` in lokalen Variablen, erzeugt `ws.Range[cellStart, cellEnd]` und gibt beide Zwischenobjekte im `finally` explizit frei. (Hinweis: In einigen anderen Tools wie `RemoveHyperlinksTool`, `MarkDoubleRowsTool`, `SplitBmkStringTool` und `SxWReferenceTool` wird stellenweise noch `ws.Range[ws.Cells[...], ws.Cells[...]]` inline verwendet – guter Reflexionspunkt für den Bericht.)

### 3.3 Datentyp-Sicherheit & Zahlenformate in Excel
- **Schutz führender Nullen & BMK-Präfixe:** Excel interpretiert Werte wie `001234` als Zahl `1234` und BMK-Segmente wie `=A1`, `+B2` oder `-K1` als Formeln! Daher setzen `FactworkDataImportTool` (für Artikel-/Bestell-/Herstellernummern) und `SplitBmkStringTool` (für alle Ausgabespalten) `NumberFormat = "@"` (Text) **zwingend vor** dem Schreiben von `Value2`.
- **Invariante Excel-Formatcodes:** Über COM erwartet `Range.NumberFormat` stets US-/invariante Trennzeichen (`.` als Dezimal-, `,` als Tausenderzeichen), die Excel zur Anzeige automatisch lokalisiert:
  - Euro-Währung: `#,##0.00 [$€-de-DE]`
  - Rabatt ohne Faktor-100-Fehler: `0.##" %"` (da FactWork z. B. `35.5` statt `0.355` liefert, verhindert das gequotete Literal `" %"`, dass Excel den Wert mit 100 multipliziert!).
  - Datum: `dd.mm.yyyy` nach Konvertierung via `DateTime.TryParse(..., GermanCulture)`.

### 3.4 WPF-Modalität & Fensterfokus unter Excel (Win32-Interop)
- **Owner-Kopplung:** Da WPF-Fenster nativ keinen Win32-Excel-Host als `Window.Owner` akzeptieren, nutzt jede `ExecuteWindow`-Klasse `new WindowInteropHelper(this) { Owner = new IntPtr(excelApp.Hwnd) }`. Dadurch bleibt der Dialog zuverlässig vor Excel zentriert (`CenterOwner`) und verschwindet nicht hinter dem Hauptfenster.
- **Fokus-Workaround bei `ExecutionDestination.NewWorkbook`:** Wird während eines noch offenen modalen WPF-Dialogs eine neue Excel-Arbeitsmappe erzeugt, holt Windows beim Schließen des Dialogs den Fokus automatisch auf das ursprüngliche Owner-Fenster (Quellmappe) zurück. `MacroPipeline.ActivateTargetWindow` löst dies pragmatisch mit einem 50-ms-`System.Windows.Forms.Timer`, der nach dem Schließen des Dialogs die Zielmappe aktiviert und via P/Invoke (`user32.dll` → `SetForegroundWindow(new IntPtr(targetWin.Hwnd))`) nach vorn holt.
