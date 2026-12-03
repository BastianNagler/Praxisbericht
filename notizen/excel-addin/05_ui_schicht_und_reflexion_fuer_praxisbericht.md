# 05 – WPF/MVVM-Dialogschicht (`TB1Dialogs`), Kritische Reflexion & Abgleich für den Praxisbericht

> **Zweck dieser Notiz:** Detailanalyse der Präsentationsschicht (`TB1Dialogs`), ehrliche Code-Qualitäts- und Architekturreflexion für das Fazit-Kapitel sowie eine präzise Abgleichsliste zum bestehenden Entwurf in `sections/excel.tex`.

---

## 1. Aufbau der WPF/MVVM-Schicht (`TB1Dialogs`)

### 1.1 MVVM-Grundgerüst
- **`ViewModelBase` (`INotifyPropertyChanged`):** Minimalistische Basisklasse mit `OnPropertyChanged([CallerMemberName])` und `SetField<T>(ref T field, T value)` (prüft `Equals` vor dem Benachrichtigen).
- **`RelayCommand` (`ICommand`):** Delegiert `Execute`/`CanExecute` an Lambdas und bindet `CanExecuteChanged` an `CommandManager.RequerySuggested`.
- **`MacroViewModelBase<TTool, TOptions>`:** Generische Basisklasse (`where TTool : class, IMacro<TOptions>`, `where TOptions : class, new()`):
  - Lädt beim Konstruktoraufruf sofort gespeicherte Benutzereinstellungen über `DialogSettingsStore.Load<TOptions>(Tool.Id)`.
  - Stellt `Name`, `Description`, `Options`, `OkClose` (Default `true`), `ExecuteCommand`, `CancelCommand`, `ShowInfoCommand` und `event Action RequestClose` bereit.
  - **Fehler- und Warnungs-UX:**
    - Bei `!result.IsSuccess`: Zeigt Fehler-`MessageBox` und **lässt den Dialog geöffnet**, sodass der Anwender Eingaben korrigieren kann ohne den Dialog neu zu öffnen.
    - Bei `result.IsSuccess`: Persistiert `currentOptions` im `DialogSettingsStore`, zeigt bei `Warnings.Count > 0` bis zu 10 Warnungen (+ Überlaufzähler `... und N weitere.`) und schließt bei `OkClose == true` den Dialog über `RequestClose?.Invoke()`.

### 1.2 Die 9 konkreten ViewModels (`ViewModels/ToolsVM/`)
Dank `MacroViewModelBase` sind 8 von 9 ViewModels extrem kompakt:
- **Ohne eigene Logik (14–17 Zeilen):** `CableGlandAssignmentViewModel`, `MarkDoubleRowsViewModel`, `RemoveDoubleRowsViewModel`, `RemoveEmptyRowsViewModel`.
- **Mit `CanExecute()`-Validierung (19–31 Zeilen):**
  - `RemoveHyperlinksViewModel`: verlangt nicht-leere `Options.Range.ColumnLetter`.
  - `FactworkHyperlinkViewModel`: verlangt `ColumnLetter`, sofern `!OnlySelection`.
  - `SplitBmkStringViewModel`: verlangt mindestens ein nicht-leeres Trennzeichen in `Options.Delimiters.Delimiters`.
  - `FactworkDataImportViewModel`: exponiert `FactworkParameters => FactworkPropertyNames.All` und `Languages => FactworkLanguages.All`; `CanExecute()` prüft `ColumnLetter`, `InputAmountColumn` (wenn `IsAmountChecked`) sowie mindestens ein aktives Mapping (`Mappings.Any(m => m.IsChecked)`).
- **Sonderfall `SxWReferenceViewModel` (187 Zeilen):**
  - Einziges ViewModel mit direktem (rein lesendem) Excel-COM-Zugriff: Liest über `LoadAvailableWorkbooks()` und `LoadWorksheetsForWorkbook(name)` alle geöffneten Mappen und deren Blätter in `ObservableCollection<string>` ein (mit konsequenter `Marshal.ReleaseComObject`-Freigabe für `Workbooks`, `Workbook`, `Sheets`, `Worksheet`).
  - Robuste Fallback-Logik in `InitializeWorkbookAndWorksheetSelection()`: Ist eine zuvor gespeicherte Arbeitsmappe oder ein Blatt nicht mehr geöffnet, fällt das ViewModel automatisch auf die aktive Mappe bzw. das erste vorhandene Blatt zurück.
  - `CanExecute()` verlangt gültige Auswahl für Workbook, Worksheet sowie alle vier Referenz-/Wert-Koordinaten.

### 1.3 Einstellungs-Persistenz (`DialogSettingsStore` in `Services/DialogSettingsService.cs`)
- Speichert alle Werkzeug-Optionen als verschachteltes JSON (`Dictionary<string, string>` von `toolId` → Options-JSON) in einer einzigen benutzerbezogenen .NET-Einstellung (`Properties.Settings.Default.DialogSettingsJson`, Scope `User`).
- Hält einen statischen In-Memory-`_cache`, sodass nur beim ersten Aufruf deserialisiert wird.
- **Wichtiges technisches Detail (`ObjectCreationHandling.Replace`):**
  - Da Konstruktoren/Getter von Options-Klassen Standard-Einträge in `ObservableCollection` anlegen (z. B. 21 Default-Mappings in `FactworkDataImportOptions` und 5 Default-Delimiter in `DelimiterSettings`), würde Newtonsoft.Json mit Standardeinstellung (`Auto`/`Reuse`) die gespeicherten JSON-Elemente an die Default-Liste *anhängen* (Verdopplung!). `ObjectCreationHandling = ObjectCreationHandling.Replace` verhindert genau diesen Fehler.
- Defensives `try/catch` beim Deserialisieren: Bei beschädigtem oder nach einem Update inkompatiblem JSON wird sauber auf `new TOptions()` zurückgefallen.

### 1.4 Die 6 wiederverwendbaren WPF-`UserControls` (`Controls/`)

| UserControl | DependencyProperties | Besondere UI-Logik / Validierung |
| :--- | :--- | :--- |
| **`Header`** | `Title`, `Description` | Überschrift + klickbarer `ⓘ` `ToggleButton`, der ein `Popup` (`StaysOpen="False"`, `MaxWidth="350"`) mit dem Informationstext öffnet. |
| **`SourcePicker`** | `SelectedLetter`, `OnlySelection`, `OnlySelectedRows` | Spalten-Stepper (`◀` / TextBox / `▶`, begrenzt auf `A`..`XFD` = `1..16384`) + zwei sich über `InverseBooleanConverter` gegenseitig ausschließende CheckBoxen; deaktiviert die Spaltenwahl, sobald `OnlySelection` aktiv ist. |
| **`LetterColumnPicker`** | `SelectedLetter`, `LabelText`, `IsColumn` | **Dual-Modus-Steuerelement:** Im Spaltenmodus (`IsColumn = true`): `A`..`XFD`, `MaxLength = 3`, `CharacterCasing = Upper`, Regex `^[a-zA-Z]+$`. Im Zeilenmodus (`IsColumn = false`, genutzt im `SxWReferenceExecuteWindow`): `1`..`1048576`, `MaxLength = 7`, Regex `^[0-9]+$`. Normalisiert ungültige Werte beim Moduswechsel (`"1"` bzw. `"A"`) und blockiert Leerzeichen (`PreviewKeyDown`). |
| **`HeaderPicker`** | `AddHeader`, `HeaderNewLine`, `AddHeaderLabel`, `HeaderNewLineLabel` | `OnAddHeaderChanged`-Callback setzt `HeaderNewLine` automatisch auf `false` zurück, sobald `AddHeader` abgewählt wird; zweite CheckBox ist an `IsEnabled="{Binding AddHeader}"` gebunden. |
| **`DestinationPicker`** | `Destination`, `Header` | Drei RadioButtons (`Aktives Blatt`, `Neues Blatt`, `Neue Mappe`), über `EnumBooleanConverter` an `ExecutionDestination` gebunden. |
| **`DialogActionBar`** | `ExecuteCommand`, `CancelCommand`, `CloseOnExecute`, `ShowCloseCheckBox`, `ExecuteText`, `CancelText` | CheckBox „Dialog nach Ausführung schließen“ + `Ausführen` (`IsDefault="True"`, Enter-Taste) + `Abbrechen` (`IsCancel="True"`, Esc-Taste). |

### 1.5 Die 9 Dialog-Views (`Views/*ExecuteWindow.xaml` & `.xaml.cs`)
- **Minimaler Code-Behind (28–32 Zeilen pro Fenster):** Macht überall exakt dasselbe:
  1. `InitializeComponent();`
  2. `this.DataContext = viewModel;`
  3. Win32-Owner-Bindung an Excel über `new WindowInteropHelper(this) { Owner = new IntPtr(excelApp.Hwnd) };`
  4. `viewModel.RequestClose += () => this.Close();`
- **Einheitliches Design:** `Background="#F5F6F8"`, `FontFamily="Segoe UI"`, `FontSize="12"`, `SizeToContent="WidthAndHeight"`, `ResizeMode="NoResize"`, `ShowInTaskbar="False"`, `WindowStartupLocation="CenterOwner"`.
- **Besonderheit `FactworkDataImportExecuteWindow`:** Nutzt ein `ItemsControl` mit `UniformGrid Columns="2"` für das 2-spaltige dynamische Mapping aller 21 FactWork-Attribute (CheckBox + Parameter-ComboBox mit `RelativeSource AncestorType=Window` auf `DataContext.FactworkParameters` + `LetterColumnPicker`).

---

## 2. Kritische Reflexion & Code-Qualitätsbefunde (für Fazit / Ausblick im Bericht)

Eine professionelle Reflexion im Praxisbericht gewinnt enorm an Glaubwürdigkeit, wenn neben den klaren Stärken auch reale technische Schulden und Ausbaupotenziale aus dem Code benannt werden:

### 2.1 Wesentliche Stärken des aktuellen Standes
1. **Saubere Schichttrennung & hohe Erweiterbarkeit:** Ein neues Makro lässt sich ohne Änderung an `MacroPipeline`, `MacroUndoManager` oder `DialogSettingsStore` ergänzen.
2. **Hohe Robustheit im Excel-Alltag:** Blattschutzprüfung, garantierte Wiederherstellung von Excel-Zuständen (`ExcelStateGuard`), 1-Stufen-Undo mit automatischer Backup-Bereinigung beim Speichern/Schließen, Warnungs-Aggregation ohne Komplettabbruch.
3. **Spürbare Performance-Steigerung ggü. VBA:** Bulk-Array-I/O (`object[,]`), O(1)-Dictionary-Lookups (`SxWReferenceTool`, `RemoveDoubleRowsTool`), zweistufiges FactWork-Caching inkl. Negativ-Caching und Lazy Loading.
4. **Hohe UX-Konsistenz:** Einheitliche WPF-Controls, persistierte Benutzereinstellungen pro Werkzeug, kontextsensitive Info-Popups, korrekte Modalität über Excel.

### 2.2 Konkrete technische Schulden & Verbesserungspotenziale im Ist-Code
1. **LSP-Inkonsistenz in `IMacro.Execute(context)`:** 5 Tools geben `MacroResult.Failure(...)` zurück, 4 Tools werfen `NotSupportedException`. Besser: einheitliche Rückgabe von `MacroResult.Failure(...)` oder Aufspaltung in separate Interfaces für parametrisierte vs. parameterlose Makros.
2. **Fehlende automatisierte Tests:** Die Solution enthält noch kein Testprojekt (z. B. xUnit/MSTest). Reine Logikteile wie `SplitBmkStringTool.AnalyseSegments`, `LetterColumnToIndex`, `RangeBounds` und `DialogSettingsStore` ließen sich sofort ohne Excel testen.
3. **O(n²)-COM-Verarbeitung in `MarkDoubleRowsTool`:** Liest Zellen wiederholt in einer verschachtelten Schleife direkt aus Excel statt die Schlüsselspalte vorab als `object[,]` einzulesen.
4. **Vereinzelt nicht befolgte Two-Dot-Rule & unvollständige COM-Freigaben:**
   - Inline-Aufrufe wie `ws.Range[ws.Cells[...], ws.Cells[...]]` in `RemoveHyperlinksTool`, `MarkDoubleRowsTool`, `SplitBmkStringTool`, `SxWReferenceTool` (vs. vorbildliches `GetColumnRange` in `FactworkDataImportTool`).
   - Transiente COM-Subobjekte in `FactworkArticleService` (`GetSubObjectValue`, `GetUnitSalesPrice`, `entry` in `TryLoadTranslatedDescriptions` / `QueryAnnualQuantities`) werden nicht einzeln per `ReleaseCom` freigegeben.
5. **Kleinere Bugs / Unschärfen im Code:**
   - **OQL-String-Interpolation in `FactworkArticleService`:** `Herstellernummer="{manufacturerNumber}"` und `ArtikelID="{articleId}"` escapen keine Anführungszeichen (Fehleranfälligkeit bei Sonderzeichen in Herstellernummern).
   - **Prüfreihenfolge in `FactworkLinkService.TryGetArticleHyperlink`:** Ruft `_fwArticle.GetArtikelAusBestellNummer(inputNumber)` auf, *bevor* `if (!_isInitialized ...)` geprüft wird (mögliche `NullReferenceException` bei uninitialisiertem Service).
   - **Copy-Paste-Fehlermeldung in `RemoveEmptyRowsTool.cs:18`:** Meldet `"RemoveHyperlinksTool benötigt zwingend Optionen..."`.
   - **Ungenutzter Code & Pakete:** `FactworkDataImportTool.IsIdentifierParameter` ungenutzt; `using static Microsoft.IO.RecyclableMemoryStreamManager;` in `MacroViewModelBase.cs:6` ungenutzt; ungenutzte NuGet-Pakete (`CommunityToolkit.Mvvm`, `Castle.Core`, `System.Text.Json`, `Microsoft.IO.RecyclableMemoryStream`) blähen `TB1Dialogs`/`AddInTB1` auf.
   - **XAML-Style-Duplikation:** Die `<Window.Resources>`-Styles (`GroupBox`, `TextBox`, `CheckBox`, `RadioButton`) sind in allen 9 `ExecuteWindow.xaml`-Dateien identisch kopiert statt in einem gemeinsamen `ResourceDictionary` ausgelagert.
   - **XML-Doc vs. Code in `MacroPipeline.ExcelStateGuard`:** Kommentar spricht von Aussetzen automatischer Neuberechnung, tatsächlich werden nur `ScreenUpdating`, `DisplayAlerts` und `EnableEvents` gesteuert (nicht `Application.Calculation`).
   - **Undo-Grenzen (`MacroUndoManager`):** Statischer 1-Stufen-Snapshot (kein Multi-Step-Undo-Stack); beim Wechsel zwischen mehreren geöffneten Arbeitsmappen räumt `ClearPreviousBackup` nur die *neue* Mappe auf, sodass ein altes `_bkp_*`-Blatt in der vorherigen Mappe bis zum nächsten Speichern/Schließen liegen bleibt.
   - **Veraltete Repository-Dokumentation:** `README.md` und `ONBOARDING.md` beschreiben noch die alte Architektur (`MacroBase`, `Macros/Functions/`, `ExecutionBoxControl`, `FWArticleWindow`, dialogloses `CableGlandAssignment`).

---

## 3. Abgleichs-Checkliste für die spätere Arbeit an `Praxisbericht/sections/excel.tex`

Beim künftigen Überarbeiten/Schreiben des Praxisberichts auf Basis des aktuellen Codes sollten folgende Abweichungen gegenüber dem bisherigen Entwurf in `sections/excel.tex` beachtet bzw. korrigiert werden:

1. **Kein asynchrones Warmup in `ThisAddIn.cs`:** Der Entwurf erwähnt „asynchrones Vorladen“ beim Excel-Start – dies existiert im aktuellen `ThisAddIn.cs` nicht (dort werden nur `Ribbon1.App` gesetzt sowie `WorkbookBeforeSave`/`WorkbookBeforeClose` für `MacroUndoManager.PurgeBackups` registriert).
2. **Exakte Control-Namen verwenden:** Die realen `UserControls` heißen `SourcePicker`, `HeaderPicker`, `DestinationPicker`, `LetterColumnPicker`, `Header` und `DialogActionBar` (nicht `RangePicker` / `OutputTargetPicker`).
3. **Excel-Zugriff in `TB1Dialogs` präzisieren:** Die UI-Schicht führt keine Datenmanipulationen durch, liest aber in `SxWReferenceViewModel` schreibgeschützt Metadaten (Namen geöffneter Workbooks/Worksheets) aus Excel aus.
4. **LSP-Darstellung präzisieren:** Im aktuellen Code liefern 5 Tools `MacroResult.Failure`, während 4 Tools `NotSupportedException` werfen (entweder im Code vereinheitlichen oder im Bericht exakt so reflektieren).
5. **Kein Testprojekt im Repo:** Falls im Bericht Integrationstests gegen unsichtbare Excel-Instanzen erwähnt werden, sollte klar abgegrenzt werden, ob dies ein manuelles/geplantes Konzept oder tatsächlich im Repo enthaltener Code ist (im aktuellen `TB1-1.sln` existiert kein Testprojekt).
6. **Zahlenformatierung & `MacroViewModelBase` + `DialogSettingsStore`:** Diese besonders gelungenen Architekturteile (`ObjectCreationHandling.Replace`, generisches `MacroViewModelBase`, `MacroUndoManager` mit `xlSheetVeryHidden`, `ActivateTargetWindow`-Fokus-Timer) verdienen eine prominente Darstellung im Bericht!
