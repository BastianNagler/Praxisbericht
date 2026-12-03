# 01 – Überblick, Technologie-Stack und Gesamtarchitektur (TB1 Excel Add-In)

> **Zweck dieser Notiz:** Code-basierte Ist-Analyse der Visual-Studio-Solution `TB1-1.sln` als fachliche und technische Grundlage für den Praxisbericht. Alle Angaben wurden direkt aus dem aktuellen C#-, XAML- und Projektcode verifiziert.

---

## 1. Fachlicher Kontext & Motivation

Das Projekt **AddInTB1** (Anzeigename im Excel-Menüband: **`F.EE TB1-Tool`**) ist ein unternehmensspezifisches **Microsoft Excel VSTO Add-In** für die Elektrokonstruktion (F.EE GmbH). Es automatisiert wiederkehrende Tabellenbearbeitungen an Stücklisten, Kabellisten, Betriebsmittelkennzeichnungen (BMK nach IEC 81346) und Artikelauswertungen, die typischerweise zwischen **EPLAN Electric P8** und dem unternehmensweiten ERP-System **FactWork** ausgetauscht werden.

### Historische Entwicklung (belegt durch Git-Historie und Projektartefakte)
- **Ausgangslage:** Bestehendes VBA-Makro-Add-In (`TB1-Makro.xlsm` liegt noch im Überordner `Excel/`) ohne moderne Typsicherheit, ohne Schichtenarchitektur und mit hoher Fehleranfälligkeit bei COM-Aufrufen.
- **Erste C#-Portierung (Legacy-Stand, noch in `README.md` / `ONBOARDING.md` dokumentiert):** Monolithischere Struktur mit `MacroBase`-Vererbung in `Macros/Functions/`, Code-Behind-Click-Handlern in den WPF-Dialogen (`FWArticleWindow`, `ExecutionBoxControl`, `InfoBoxControl`) und separaten „Execute“-Fenstern.
- **Aktueller Refactoring-Stand (Ist-Code in `TB1-1`):** Konsequent modernisierte, modulare 3-Schichten-Architektur mit `IMacro<in TOptions>`, zentraler `MacroPipeline`, Snapshot-basiertem `MacroUndoManager`, gekapselten FactWork-Services mit Caching, generischem MVVM (`MacroViewModelBase<TTool, TOptions>`), JSON-Einstellungspersistenz und sechs wiederverwendbaren WPF-`UserControls`.

---

## 2. Technologie-Stack & Projektkonfiguration

| Aspekt | Ist-Zustand im Code |
| :--- | :--- |
| **Solution** | `TB1-1.sln` (Visual Studio Solution Format 12.00, 3 Projekte) |
| **Zielframework** | **.NET Framework 4.8.1** (`v4.8.1`), C#-Sprachversion **7.3** (x64/x86-Konfigurationen) |
| **Add-In-Technologie** | **VSTO 4.0** (`Microsoft.VisualStudio.Tools.Applications.Runtime`, `Microsoft.Office.Tools.Excel`), `LoadBehavior = 3` (automatisches Laden beim Excel-Start) |
| **UI-Framework** | **WPF** (`PresentationCore`, `PresentationFramework`, `WindowsBase`, `System.Xaml`) für Dialoge + VSTO Ribbon Designer (`RibbonBase`) für das Excel-Menüband |
| **Excel-Anbindung** | `Microsoft.Office.Interop.Excel` v15.0 (`EmbedInteropTypes = true`, No-PIA-Deployment) |
| **FactWork-ERP-Anbindung** | Lokale Datei-Referenzen in `packages/`: `Factwork_VB.dll` (COM-Interop, `EmbedInteropTypes = true`), `FwInterop.dll` (Managed Types, `EmbedInteropTypes = false`), plus COM-Referenz `PoetGenericAccess` (POET-Objektdatenbank hinter FactWork) |
| **Serialisierung** | `Newtonsoft.Json` 13.0.4 (Persistenz der Dialog-Optionen im `DialogSettingsStore`) |
| **Deployment** | ClickOnce (`AddInTB1/publish/`, `AddInTB1.vsto`, `setup.exe`), `ApplicationVersion = 1.1.0.1`, Signierung via Testzertifikat (`AddInTB1_TemporaryKey.pfx`), Update-Intervall 7 Tage |
| **Plattform-Bitness** | Explizite Plattform-Builds (`AnyCPU`, `x64`, `x86`); muss zur installierten Excel- und FactWork-COM-Registrierung (32-Bit vs. 64-Bit) passen |
| **Dokumentation** | XML-Doc-Kommentare (`Macros.xml`, `AddInTB1.xml`, `TB1Dialogs.xml`) + Doxygen/PlantUML-Setup in `Excel/Doku/` |
| **Automatisierte Tests** | Aktuell **kein** eigenes Testprojekt in der Solution vorhanden |

> **Hinweis zu ungenutzten Paketreferenzen:** In `AddInTB1` und `TB1Dialogs` sind noch ältere bzw. nicht genutzte NuGet-Referenzen eingetragen (z. B. `CommunityToolkit.Mvvm` 8.4.0, `Castle.Core` 5.1.1, `System.Text.Json` 10.0.0.14, `Microsoft.IO.RecyclableMemoryStream` 3.0.1). Tatsächlich werden eigene `ViewModelBase`/`RelayCommand`-Implementierungen sowie `Newtonsoft.Json` verwendet.

---

## 3. Dreischichtige Komponentenarchitektur

Die Solution teilt die Verantwortlichkeiten physisch in **drei Assemblies** auf, mit streng azyklischen Projektabhängigkeiten:

```mermaid
flowchart TD
    Excel["Microsoft Excel Host-Prozess<br/>(COM / VSTO Runtime)"]
    FW["FactWork ERP / POET DB<br/>(COM: Factwork_VB, PoetGenericAccess)"]
    Template["Netzlaufwerk-Vorlage<br/>Q:\TEXTA\FORMULAR\TB1\TB1_Vor01.xls"]

    subgraph Solution["TB1-1.sln (.NET Framework 4.8.1)"]
        Host["AddInTB1 (Host & Einstieg)<br/>ThisAddIn, Ribbon1"]
        UI["TB1Dialogs (Präsentation / WPF MVVM)<br/>Views, ViewModels, Controls, Converters, DialogSettingsStore"]
        Domain["Macros (Fachlogik & Infrastruktur)<br/>Core, Tools, Models, Services, Utils, Constants, Resources"]
    end

    Excel <-->|VSTO Lifecycle & Ribbon Events| Host
    Host -->|erzeugt ViewModel & Window| UI
    Host -->|Undo & Backup-Purge| Domain
    UI -->|ruft IMacro.Execute & liest Constants/Models| Domain
    Domain -->|COM Interop: Lesen/Schreiben/Formatieren| Excel
    Domain -->|COM Interop & OQL| FW
    Domain -->|ReadOnly Workbook Open| Template
```

### Verantwortlichkeiten der drei Projekte

1. **`AddInTB1` (Host- und Integrationsschicht)**
   - Projekt-Referenzen: `Macros`, `TB1Dialogs`.
   - **Klassen:** `ThisAddIn.cs`, `Ribbon1.cs` (+ Designer-Dateien).
   - **Aufgaben:**
     - Übergibt beim Add-In-Start (`ThisAddIn_Startup`) die aktive `Excel.Application`-Instanz an `Ribbon1.App`.
     - Registriert Excel-Lebenszyklus-Events (`WorkbookBeforeSave`, `WorkbookBeforeClose`), um versteckte Undo-Sicherungsblätter über `MacroUndoManager.PurgeBackups(wb)` zu bereinigen.
     - Definiert das Excel-Menüband **`F.EE TB1-Tool`** mit 3 Gruppen:
       - *Allgemein*: `Rückgängig machen` (dynamisch aktiviert über `MacroUndoManager.StateChanged`)
       - *Allgemeine Funktionen*: 8 Werkzeug-Buttons
       - *Allgemein Info*: `Zuordnung Kabel <-> Verschraubung`
     - Lädt Button-Labels und SuperTips zentral aus `Macros.Properties.Resources`.
     - Instanziiert pro Klick exakt das zugehörige ViewModel + WPF-Window und zeigt es modal zentriert über Excel an (`ShowCenteredDialog`).

2. **`TB1Dialogs` (Präsentationsschicht – WPF & MVVM)**
   - Projekt-Referenzen: `Macros`.
   - **Struktur:**
     - `Views/` – 9 schlanke WPF-Fenster (`*ExecuteWindow.xaml` + minimalem Code-Behind für `DataContext`, `WindowInteropHelper.Owner` und `RequestClose`).
     - `ViewModels/` – `ViewModelBase`, `RelayCommand`, generisches `MacroViewModelBase<TTool, TOptions>` sowie 9 dünne Tool-ViewModels in `ViewModels/ToolsVM/`.
     - `Controls/` – 6 wiederverwendbare WPF-`UserControls` (`Header`, `SourcePicker`, `LetterColumnPicker`, `HeaderPicker`, `DestinationPicker`, `DialogActionBar`).
     - `Converters/` – `EnumBooleanConverter`, `InverseBooleanConverter`.
     - `Services/` – `DialogSettingsStore` (JSON-Persistenz in User-Settings).
   - **Abgrenzung:** Keine fachliche Tabellenmanipulation. Einzige Ausnahme für direkten Excel-Lesezugriff in der UI-Schicht ist `SxWReferenceViewModel`, das geöffnete Arbeitsmappen und deren Arbeitsblätter aus `_excelApp.Workbooks` ausliest, um die ComboBoxen im Dialog zu füllen.

3. **`Macros` (Domänen-, Service- und Infrastruktur-Schicht)**
   - Projekt-Referenzen: **keine** (vollständig UI-agnostisch, kennt weder WPF-Dialoge noch das VSTO-Ribbon).
   - **Struktur:**
     - `Core/` – `IMacro` / `IMacro<in TOptions>`, `ExecutionDestination`, `MacroExecutionContext`, `MacroPipeline` (inkl. `ExcelStateGuard`), `MacroResult`, `MacroUndoManager`.
     - `Models/` – `RangeBounds` (`readonly struct`), `Settings.cs` (`RangeSelectionSettings`, `HeaderSettings`, `OutputTargetSettings`) und `Models/Options/` (9 typsichere Options-POCOs).
     - `Tools/` – 9 konkrete Werkzeug-Implementierungen (`*Tool.cs`).
     - `Services/` – `FactworkArticleService`, `FactworkLinkService`.
     - `Utils/` – `SelectionHelper`, `HeaderHelper`, `LetterColumnToIndex`, `FormattingHelper`.
     - `Constants/` – `FactworkPropertyNames`, `FactworkLanguages`.
     - `Properties/Resources.resx` – zentrale UI-Namen und Beschreibungstexte aller Werkzeuge.

---

## 4. End-to-End-Ausführungsfluss

Der folgende Ablauf gilt einheitlich für alle 9 Werkzeuge (mit `SxWReference` als kleinem Sonderfall ohne `DestinationPicker`, da immer auf `CurrentSheet` gearbeitet wird):

```mermaid
sequenceDiagram
    actor User as Konstrukteur
    participant Ribbon as AddInTB1.Ribbon1
    participant View as TB1Dialogs.*ExecuteWindow
    participant VM as MacroViewModelBase<TTool,TOptions>
    participant Store as DialogSettingsStore
    participant Tool as Macros.Tools.*Tool
    participant Pipe as Macros.Core.MacroPipeline
    participant Undo as MacroUndoManager
    participant Excel as Excel COM

    User->>Ribbon: Klick auf Werkzeug-Button
    Ribbon->>VM: new <Tool>ViewModel(App)
    VM->>Store: Load<TOptions>(Tool.Id)
    Store-->>VM: gespeicherte oder Standard-Options
    Ribbon->>View: new <Tool>ExecuteWindow(vm, App)
    Note over View: Setzt DataContext, WindowInteropHelper.Owner = App.Hwnd
    Ribbon->>View: ShowDialog()

    User->>View: Optionen anpassen & Klick auf "Ausführen"
    View->>VM: ExecuteCommand (prüft CanExecute())
    VM->>Tool: Execute(new MacroExecutionContext(App), Options)
    Tool->>Pipe: MacroPipeline.Run(App, Destination, action)

    Pipe->>Excel: Blattschutz prüfen (ProtectContents)
    Pipe->>Excel: ExcelStateGuard.Capture()
    opt Destination == CurrentSheet
        Pipe->>Undo: CreateSnapshot(SourceWorksheet)
        Undo->>Excel: Kopie als xlSheetVeryHidden (_bkp_<guid>)
        Undo-->>Ribbon: StateChanged -> undoButton.Enabled = true
    end
    Pipe->>Excel: SetupDestination (Current / NewSheet / NewWorkbook)
    Pipe->>Excel: ApplyOptimizations (ScreenUpdating/Alerts/Events = false)
    Pipe->>Tool: action(ctx) ausführen
    Tool->>Excel: Lesen / Verarbeiten / Schreiben / Formatieren
    Pipe->>Excel: finally: ExcelStateGuard.Restore()
    Pipe->>Excel: ActivateTargetWindow (bei NewWorkbook: 50ms Timer + SetForegroundWindow)
    Pipe-->>Tool: MacroResult (IsSuccess, Message, Warnings)
    Tool-->>VM: MacroResult

    alt IsSuccess == false
        VM->>User: MessageBox (Fehler) – Dialog bleibt offen!
    else IsSuccess == true
        VM->>Store: Save(Tool.Id, Options)
        opt Warnings.Count > 0
            VM->>User: MessageBox (max. 10 Warnungen + Zähler)
        end
        opt OkClose == true
            VM->>View: RequestClose -> Close()
        end
    end
```
