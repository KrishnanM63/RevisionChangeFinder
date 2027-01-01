# Revision Change Finder

**Revision Change Finder** is a Windows Forms desktop application (.NET Framework 4.5.2) for comparing two Excel (`.xlsx`) or CSV (`.csv`) revisions side-by-side, highlighting cell- and row-level changes, filtering results, and exporting styled comparison reports back to Excel.

---

## Key Features

- **Side-by-Side File Selection & Drag-and-Drop**
  - Dedicated **Old Revision (Base)** and **New Revision (Revised)** cards displaying file name, size, and format.
  - Drag and drop `.xlsx` or `.csv` files directly onto either card (dropping 2 files loads both).
  - Custom **Excel & CSV File Picker** (`ExcelFilePickerDialog`) that filters out folders and unrelated file types, showing only `.xlsx` and `.csv` files with instant filename search and folder switching.

- **Comparison & Change Detection**
  - Compares headers and rows between the two revisions and classifies each row/cell as:
    - **Modified** (amber highlight, shown as `OldValue → NewValue`)
    - **Added** (green highlight)
    - **Removed** (red highlight)
    - **Unchanged**
  - Live **KPI Summary Cards** showing counts for `Modified`, `Added`, `Removed`, and `Unchanged` rows.

- **Interactive Filtering & Search**
  - **Live Search**: Filter rows in real time across visible cells.
  - **Column Filter (`Show Column`)**: Focus on `(All Columns)` or a single column.
  - **Show Only Changes**: Hide unchanged rows.
  - **Status Tabs**: Quickly switch between `All`, `Modified`, `Added`, and `Removed`.

- **Styled Excel Export (`.xlsx`)**
  - Exports the comparison results (respecting `Show only changes` and `Show Column` filters) into a formatted `.xlsx` workbook with a frozen header row, color-coded cells, and auto-fitted column widths—generated natively using `System.IO.Compression` and `System.Xml.Linq` without requiring Microsoft Excel to be installed.

---

## Project Architecture

The solution is organized into clean logical layers inside the `RevisionChangeFinder` project:

| Layer / Namespace | File(s) | Responsibility |
| --- | --- | --- |
| **Domain** (`RevisionChangeFinder.Domain`) | `RevisionChangeFinder/Models.cs` | Core models: `ChangeType`, `SheetData`, `CellResult`, `ColumnResult`, `RowResult`, `CompareResult`. |
| **Application** (`RevisionChangeFinder.Application`) | `RevisionChangeFinder/CompareService.cs` | `ISheetReader` abstraction and `CompareService` (`GetHeaders`, `Compare`). |
| **Infrastructure** (`RevisionChangeFinder.Infrastructure`) | `RevisionChangeFinder/ExcelSheetReader.cs` | Reads `.xlsx`/`.xls` and `.csv` files into `SheetData` using `ExcelDataReader`. |
| **Infrastructure** (`RevisionChangeFinder.Infrastructure`) | `RevisionChangeFinder/ExcelExporter.cs` | Builds styled OpenXML `.xlsx` workbooks using `ZipArchive` and `XDocument`. |
| **Presentation** (`RevisionChangeFinder.Presentation`) | `RevisionChangeFinder/MainForm.cs`, `MainForm.Designer.cs` | Modern dashboard UI, KPI cards, drag-and-drop cards, search/filter toolbar, and results grid. |
| **Presentation** (`RevisionChangeFinder.Presentation`) | `RevisionChangeFinder/ExcelFilePickerDialog.cs` | Custom `.xlsx`/`.csv`-only file picker dialog with search and folder presets. |
| **Entry Point** (`RevisionChangeFinder`) | `RevisionChangeFinder/Program.cs` | Application startup wiring `CompareService(new ExcelSheetReader())` into `MainForm`. |
| **Assets** | `RevisionChangeFinder/AppIcon.ico` | Multi-resolution application icon (`16×16`, `32×32`, `48×48`, `256×256`). |

---

## Requirements & Dependencies

- **OS**: Windows
- **Framework**: .NET Framework 4.5.2
- **IDE**: Visual Studio 2015 or newer (C# 6+ / Roslyn compiler)
- **NuGet Packages** (already configured in `packages.config`):
  - `ExcelDataReader` (`3.6.0`)
  - `ExcelDataReader.DataSet` (`3.6.0`)

---

## Building & Running

1. Open `RevisionChangeFinder.sln` in **Visual Studio**.
2. Restore NuGet packages if prompted (for `ExcelDataReader` and `ExcelDataReader.DataSet`).
3. Build the solution (`Ctrl + Shift + B`) and run (`F5`).

---

## How to Use

1. **Load Files**: Click **Change File** on the **Old Revision (Base)** and **New Revision (Revised)** cards (or drag and drop `.xlsx` / `.csv` files onto the cards).
2. **Compare**: Click **Compare Files ⇄** in the top-right header.
3. **Inspect & Filter**:
   - View the summary counts in the four KPI cards.
   - Use the search box, **Show Column** dropdown, **Show only changes** checkbox, or status tabs (`All`, `Modified`, `Added`, `Removed`) to narrow down results.
4. **Export**: Click **Export to Excel** to save the comparison as a styled `.xlsx` report.
