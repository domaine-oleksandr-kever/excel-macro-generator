# excel-macro-generator

Generate a **macro-enabled Excel file (`.xlsm`)** — with a pre-filled data table,
working **VBA macros**, and clickable **Form Control buttons** — using nothing but
the Python standard library. **No Excel, no LibreOffice, no pip packages required.**

Works on macOS, Windows, Linux, and cloud sandboxes (including Claude Code in the browser).

## Usage

```bash
python3 make_xlsm.py                 # -> ./Sales_Report.xlsm
python3 make_xlsm.py -o report.xlsm  # custom output name
python3 make_xlsm.py --no-buttons    # table + macros, no buttons
```

Then open the file in Excel → **Enable Macros** → click a button, or run a macro
via **Tools → Macro → Macros**. On a Mac, macros live in a `.xlsm`/`.docm`; a plain
`.xlsx` cannot store them.

## What you get

- Sheet **Data** with a sales table (ID, Region, Product, Units, Unit Price, Total).
- Six macros: `SortByTotalDesc`, `HighlightAboveAverage`, `ClearHighlights`,
  `AddRecord`, `BuildRegionSummary`, `ShowStats`.
- Six Form Control buttons on the sheet, each wired to a macro (Mac-friendly —
  Form Controls, **not** ActiveX, which Word/Excel for Mac do not support).

## Customise

Edit the **CONFIG** section at the top of `make_xlsm.py`:
- `HEADERS` / `ROWS` — the table contents.
- `BUTTONS` — `(label, macro_name)` pairs.
- `MODULE1_SRC` — the VBA macro code itself.

## How it works

An `.xlsm` is a ZIP that embeds an OLE2 *Compound File* (`xl/vbaProject.bin`)
holding the VBA project. This script builds that compound file by hand — including
**MS-OVBA** compression of the module source and a hand-written FAT/mini-FAT —
so a valid, Excel-openable macro file is produced without any Office install.
Buttons are added via the legacy **VML** drawing layer (`x:FmlaMacro`).
