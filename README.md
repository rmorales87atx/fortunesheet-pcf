# Fortune Spreadsheet PCF Control

A Power Apps Component Framework (PCF) control for Canvas Apps that wraps the
[FortuneSheet](https://github.com/ruilisi/fortune-sheet) spreadsheet engine
(MIT, a TypeScript rewrite of Luckysheet). The control mounts a full
spreadsheet UI inside a Canvas App and exposes the workbook contents as a
bound JSON property so app makers can read, persist, and round-trip data
through Power Fx.

- **Namespace / Constructor:** `FortunePCF.FortuneSpreadsheet`
- **FortuneSheet version:** `1.0.x`
- **PCF API version:** `1.3.x`
- **Designed for:** Power Apps Canvas Apps (works in commercial and GCC; no
  external CDN dependency)

This control is the lighter-weight successor to `UniverPCF.UniverSpreadsheet`
in the sibling `univer-js/` directory. Univer was abandoned because its
production bundle pushed against the 5 MB Canvas PCF ceiling, required custom
webpack stubs and patch-package patches, and forced every deploying tenant to
raise the org-wide `MaxUploadFileSize` to 100 MB. FortuneSheet is roughly an
order of magnitude smaller and ships without any of that surgery.

## Properties

| Manifest name      | Type         | Usage | Default | Description                                                                |
| ------------------ | ------------ | ----- | ------- | -------------------------------------------------------------------------- |
| `WorkbookData`     | `Multiple`   | bound | `""`    | JSON snapshot of the workbook (FortuneSheet sheets-array shape).           |
| `ReadOnly`         | `TwoOptions` | input | `false` | When `true`, all cell edits are blocked.                                   |
| `EditableRanges`   | `Multiple`   | input | `""`    | JSON list of editable ranges; everything else on those sheets is locked.   |
| `ProtectStructure` | `TwoOptions` | input | `false` | Blocks add/delete/rename of sheet tabs (UI affordance + programmatic).     |
| `HostValues`       | `Object`     | input | `{}`    | Record of named scalars exposed to cells via the custom `HOST()` formula.  |

`WorkbookData` is a **two-way binding**:

- **In:** when the bound variable changes, the control reloads the workbook
  from the new JSON via `WorkbookInstance.updateSheet(...)`. Empty / invalid
  JSON falls back to a single blank sheet named `Sheet1`.
- **Out:** when the user edits a cell, the control debounces edits for 250 ms,
  serializes the workbook, and pushes the JSON back through
  `notifyOutputChanged`. The `_lastApplied` / `_lastEmitted` round-trip
  guards prevent the input/output feedback loop.

> **Why is `WorkbookData` a string and not an `Object`?** Power Apps Canvas
> PCF doesn't expose an `Object` `of-type` for arbitrary records — the
> supported types are `SingleLine.*`, `Multiple`, the numeric types,
> `TwoOptions`, `Enum`, `OptionSet`, `Lookup.*`, `MultiSelectOptionSet`, and
> `DateAndTime.*`. The `Multiple` (multi-line text) shape is the conventional
> way to pass JSON. Power Fx's built-in `JSON()` function makes the
> conversion painless:
>
> ```powerfx
> // From a Power Fx record
> WorkbookData: JSON(varWorkbookRecord)
>
> // From a string
> WorkbookData: varWorkbookJsonText
> ```

### `WorkbookData` JSON shape

The string is a serialized FortuneSheet sheets array. A minimal example:

```json
[
  {
    "name": "Sales",
    "id": "sales",
    "order": 0,
    "row": 100,
    "column": 26,
    "status": 1,
    "celldata": [
      { "r": 0, "c": 0, "v": { "v": "Region", "m": "Region", "ct": { "fa": "@", "t": "s" }, "bl": 1 } },
      { "r": 0, "c": 1, "v": { "v": "Q1",     "m": "Q1",     "ct": { "fa": "@", "t": "s" }, "bl": 1 } },
      { "r": 0, "c": 2, "v": { "v": "Q2",     "m": "Q2",     "ct": { "fa": "@", "t": "s" }, "bl": 1 } },
      { "r": 0, "c": 3, "v": { "v": "Total",  "m": "Total",  "ct": { "fa": "@", "t": "s" }, "bl": 1 } },

      { "r": 1, "c": 0, "v": { "v": "North", "m": "North", "ct": { "fa": "@",       "t": "s" } } },
      { "r": 1, "c": 1, "v": { "v": 1200,    "m": "1200",  "ct": { "fa": "General", "t": "n" } } },
      { "r": 1, "c": 2, "v": { "v": 1500,    "m": "1500",  "ct": { "fa": "General", "t": "n" } } },
      { "r": 1, "c": 3, "v": { "f": "=SUM(B2:C2)" } }
    ],
    "config": {}
  }
]
```

Cell field cheat-sheet (`celldata[i].v`) — sourced from FortuneSheet's
[cell-format guide](https://github.com/ruilisi/fortune-sheet/blob/master/docs/guide/cell.md):

| Field   | Meaning                                                                                       |
| ------- | --------------------------------------------------------------------------------------------- |
| `v`     | Raw value (string, number, or boolean)                                                        |
| `m`     | Formatted display string (the engine recomputes for formulas)                                 |
| `f`     | Formula text (`"=SUM(B2:C2)"`); the engine fills in `v`/`m` on calc                           |
| `ct.t`  | Cell type: `"g"` general, `"s"` text, `"n"` number, `"d"` date/time                           |
| `ct.fa` | Format string — see *Common `ct.fa` values* below                                             |
| `bl`    | Bold: `0` regular, `1` bold                                                                   |
| `it`    | Italic: `0` regular, `1` italic                                                               |
| `un`    | Underline: `0` none, `1` underline                                                            |
| `cl`    | Strikethrough: `0` regular, `1` strike                                                        |
| `fc`    | Font color, hex (e.g. `"#990000"`)                                                            |
| `bg`    | Background color, hex (e.g. `"#f6b26b"`)                                                      |
| `ff`    | Font family — string name (e.g. `"Arial"`) or numeric index `0`–`12` (Times, Arial, Tahoma…) |
| `fs`    | Font size in pt (e.g. `9`, `14`)                                                              |
| `ht`    | Horizontal align: `0` center, `1` left, `2` right                                             |
| `vt`    | Vertical align: `0` middle, `1` top, `2` bottom                                               |
| `tr`    | Text rotation: `0` 0°, `1` 45°, `2` -45°, `3` vertical, `4` 90°, `5` -90°                     |
| `tb`    | Text break: `"0"` truncate, `"1"` overflow, `"2"` wrap                                        |

Common `ct.fa` values:

| Category   | Format strings                                                                       |
| ---------- | ------------------------------------------------------------------------------------ |
| General    | `"General"` (auto), `"@"` (plain text)                                               |
| Number     | `"0"`, `"0.0"`, `"0.00"`, `"#,##0"`, `"#,##0.00"`                                    |
| Percentage | `"0%"`, `"0.00%"`                                                                    |
| Scientific | `"0.00E+00"`, `"##0.0E+0"`                                                           |
| Fraction   | `"# ?/?"`, `"# ??/??"`                                                               |
| Currency   | `"$ 0.00"`, `"€ 0.00"`, `"¥ 0.00"`, `"¥(0.00)"` (accounting)                         |
| Ten-thousand | `"w"`, `"w0.00"`                                                                   |
| Time       | `"hh:mm"`, `"hh:mm AM/PM"`                                                           |
| Date       | `"yyyy-MM-dd"`, `"yyyy/MM/dd"`, `"yyyy-MM-dd hh:mm"`                                 |

The full type definition lives in `@fortune-sheet/core/dist/types.d.ts`
(`Sheet`, `CellWithRowAndCol`, `Cell`); the snippet above covers the fields
makers most often need to author by hand.

### Reading `WorkbookData` from Power Fx (user-defined types)

The control emits each sheet's cells as a sparse `celldata` array — one
record per non-empty cell, with `r`/`c`/`v` carrying row, column, and the
cell payload. (Dense `data` matrices that bloat Power Apps state are stripped
on emit; the engine accepts either form on input — see *Inputs that arrive
as a dense `data` matrix* below.) The named types below model that emitted
shape exactly, and a companion UDF `ReadWorkbookCells` flattens it into a
one-row-per-cell table that drops straight into a Gallery, `Filter()`, or
`Patch()`.

> **Prerequisite**: enable both **User-defined types** and **User-defined
> functions** in *Settings → Upcoming features* of the consuming app, and
> declare the snippets below in **App.Formulas**.

```powerfx
// Inner "ct" descriptor on a cell payload.
//   t  — cell type: "g" general, "s" text, "n" number, "d" date/time
//   fa — format string, e.g. "General", "@", "0.00", "0%", "$ 0.00",
//        "yyyy-MM-dd", "hh:mm AM/PM" (see the cell field cheat-sheet above
//        for the full list).
FortuneCellTypeInfo := Type({
    fa: Text,
    t:  Text
});

// The actual cell payload (celldata[i].v). Every field is optional in
// FortuneSheet's emitted JSON; ParseJSON returns Blank() for missing keys
// rather than failing, so over-declaring is safe.
FortuneCell := Type({
    v:  Dynamic,               // raw value — JSON string OR number OR boolean. Coerce at read with Text()/Value()/Boolean()
    m:  Text,                  // formatted display string
    f:  Text,                  // formula text, e.g. "=SUM(B2:C2)"
    ct: FortuneCellTypeInfo,
    bl: Number,                // bold:          0 regular, 1 bold
    it: Number,                // italic:        0 regular, 1 italic
    un: Number,                // underline:     0 none,    1 underline
    cl: Number,                // strikethrough: 0 regular, 1 strike
    fc: Text,                  // font color "#rrggbb"
    bg: Text,                  // background color "#rrggbb"
    ff: Text,                  // font family — string name (e.g. "Arial") or numeric index 0–12
    fs: Number,                // font size (pt)
    ht: Number,                // horizontal align: 0 center, 1 left, 2 right
    vt: Number,                // vertical align:   0 middle, 1 top,  2 bottom
    tr: Number,                // text rotation:    0 0°, 1 45°, 2 -45°, 3 vertical, 4 90°, 5 -90°
    tb: Text                   // text break: "0" truncate, "1" overflow, "2" word-wrap
});

// One non-empty cell entry inside a sheet's `celldata` array.
FortuneCellEntry := Type({
    r: Number,                 // 0-based row index
    c: Number,                 // 0-based column index
    v: FortuneCell
});

// A single sheet.
FortuneSheet := Type({
    name:     Text,
    id:       Text,
    order:    Number,
    row:      Number,
    column:   Number,
    status:   Number,          // 1 = active sheet
    color:    Text,            // tab color (optional)
    hide:     Number,          // 1 = hidden
    celldata: [FortuneCellEntry],
    config:   Dynamic
});

// Top-level workbook payload (array of sheets).
FortuneWorkbook := Type([FortuneSheet]);

WorkbookCells := Type([{
    Sheet: Text, Row: Number, Column: Number,
    Value: Dynamic,            // passes FortuneCell.v through unchanged (string|number|bool); coerce per Kind
    Formatted: Text, Formula: Text, Kind: Text, Format: Text
}]);

// Flatten the workbook into one row per non-empty cell. Iterates each sheet's
// `celldata` directly — no full grid sweep, so cost scales with the number of
// populated cells, not row × column.
ReadWorkbookCells(json: Text): WorkbookCells = Ungroup(
    ForAll(
        ParseJSON(json, FortuneWorkbook) As S,
        ForAll(
            S.celldata As E,
            {
                Sheet:     S.name,
                Row:       E.r + 1,            // 1-based, matching spreadsheet conventions
                Column:    E.c + 1,
                Value:     E.v.v,
                Formatted: E.v.m,
                Formula:   E.v.f,
                Kind:      E.v.ct.t,
                Format:    E.v.ct.fa
            }
        )
    ),
    Value
);
```

Usage:

```powerfx
// All non-null cells across all sheets
Set(varCells, ReadWorkbookCells(FortuneSpreadsheet1.WorkbookData))

// Bind to a Gallery
Gallery_Cells.Items: varCells

// Just the formulas on Sheet1
Filter(varCells, Sheet = "Sheet1", !IsBlank(Formula))

// Numeric value at B1 — Row/Column are 1-based (B1 → Row 1, Column 2).
// Value column is Dynamic, coerce with Value()/Text()/Boolean() based on
// the cell's Kind ("n" → Value, "s" → Text, "b" → Boolean, "d" → DateValue(Formatted)).
Value(LookUp(varCells, Sheet = "Sheet1" && Row = 1 && Column = 2, Value))
```

Notes:

- **Cell `v` is a union** (JSON string, number, boolean, or date-as-string
  depending on `ct.t`). FortuneSheet stores formula results and direct numeric
  entries as raw JSON numbers (e.g. `"v": 36` for cell `B5` with `=4*9`), so
  the schema declares `v: Dynamic` — anything else (`v: Text`/`v: Number`)
  errors with *"expected string but got number"* on the first numeric cell.
  The flat `WorkbookCells.Value` column propagates the same `Dynamic`, so
  consumers must coerce on read: `Text(row.Value)`, `Value(row.Value)`,
  `Boolean(row.Value)`, or `DateValue(row.Formatted)` based on `row.Kind`
  (`"s"` / `"n"` / `"b"` / `"d"`).
- **Cost**: scales with the number of populated cells, not the grid size.
  Wrap the call in a `Set(varCells, ...)` to memoize and bind galleries to
  `varCells` rather than calling the UDF in a property expression that
  re-evaluates often.

#### Inputs that arrive as a dense `data` matrix

Some sources (older exports, third-party tools) emit the workbook in the
dense `data` form instead of `celldata`. The control accepts both shapes —
inputs with `data` are converted to `celldata` internally before mounting,
and the next emission goes back out as `celldata`. If you need to read a raw
`data`-form workbook from Power Fx (not the control's output), declare a
parallel `FortuneSheetDense := Type({ ..., data: Dynamic })` and walk the
nested matrix with `Index(Index(s.data, r), c)`. The `celldata`-based UDF
above is the right starting point for anything that came out of
`FortuneSpreadsheetN.WorkbookData`.

### Bootstrapping `WorkbookData` from an existing .xlsx

For real templates, hand-authoring JSON gets old fast. The repo ships a Python
helper at `scripts/xlsx_to_fortune.py` that converts an `.xlsx` workbook into
the sheets-array shape the control consumes:

```bash
pip install openpyxl
python scripts/xlsx_to_fortune.py templates/quarterly-report.xlsx
# → templates/quarterly-report.json
```

Useful flags:

| Flag                    | Description                                      |
| ----------------------- | ------------------------------------------------ |
| `-o path/out.json`      | Write to a specific file                         |
| `--stdout`              | Print JSON to stdout (pipe into other tooling)   |
| `--indent 2`            | Pretty-print for diffing / hand-tweaking         |

The exporter covers cells, formulas, number formats, fonts (bold/italic/
underline/strike/size/family/color), solid fills, alignment, wrap, merged
cells, freeze panes, column widths, row heights, hidden rows/columns, and tab
colors. It skips charts, images, conditional formatting, data validation
rules, defined names, comments, and theme/indexed colors — those should be
configured at runtime since they don't round-trip cleanly through Excel's
file format.

## EditableRanges and ProtectStructure

`EditableRanges` accepts a JSON array of `{ "sheet"?: string, "range": "A1:B5" }`
entries:

```powerfx
EditableRanges: JSON([
  { sheet: "Form",     "range": "B2:D2"  },
  { sheet: "Form",     "range": "B5:B20" },
  { sheet: "Comments", "range": "A1:A100" }
])
```

For each named sheet:

- Cell edits succeed only inside one of the listed ranges.
- Cell edits outside the listed ranges are blocked at the
  `beforeUpdateCell` hook layer.
- Paste is **blanket-denied** while `EditableRanges` is active on any sheet —
  a single paste can touch arbitrary cells and FortuneSheet doesn't enumerate
  destinations up-front, so allowing it would let users escape the lock.
- Sheets with no entry in the list are unrestricted (subject to global
  `ReadOnly`).
- Omitting `sheet` targets the active sheet at the moment the edit fires.
- Setting the property back to `""` (or an empty array) clears all
  restrictions.

`ProtectStructure: true`:

- `beforeAddSheet` / `beforeDeleteSheet` / `beforeUpdateSheetName` hooks
  return `false`, blocking those operations regardless of how they're
  triggered (toolbar, context menu, programmatic).
- The right-click context menu on sheet tabs is replaced with an empty array
  (`sheetTabContextMenu: []`).
- The "+" add-sheet button is hidden via a CSS rule keyed on
  `[aria-label="New sheet"]`.

Cell-level editing is **not** affected by `ProtectStructure` — use `ReadOnly`
or `EditableRanges` for that.

## HostValues and the `HOST()` formula

`HostValues` is a record-shaped input that surfaces Power Fx values inside the
workbook through a custom `HOST(key)` formula. Cells can pull live values from
the surrounding Canvas App without round-tripping through `WorkbookData`.

```yaml
HostValues:
  Caption: =varGlobalCaption
  Region:  ="EMEA"
  PriceID: =LookUp(Products, ID = 4, Price)
```

In any cell: `=HOST("Caption")`, `=HOST("PriceID") * 1.1`, etc.

Semantics:

- `HOST(key)` looks up `key` in the latest `HostValues` record. The lookup is
  case-sensitive and returns the matching scalar.
- **Missing key** → `#N/A`.
- **Non-scalar value** (record, table, array, `Date`, etc.) → `#VALUE!`. Coerce
  to a primitive in Power Fx first (`Text(...)`, `Value(...)`, `DateValue(...)`).
- Reactivity follows Power Apps semantics: when the underlying expression
  re-evaluates (a variable changes, `Refresh()` runs, etc.), the control
  detects the new value, recomputes any cells that use `HOST(...)`, and emits
  the updated `WorkbookData`.

Implementation notes:

- FortuneSheet has no public custom-function API. The control patches
  `Parser.prototype.parse` once at module load so every workbook's parser
  registers `HOST` lazily on its first formula evaluation.
- `HOST()` does **not** appear in the formula-bar autocomplete or function
  tooltip — those are driven by the locale `functionlist` and require a
  separate registration. Typing `=HOST("...")` still evaluates correctly.
- If multiple `FortuneSpreadsheet` controls exist on a single screen, they
  share one global lookup map; `HOST()` resolves against whichever control
  most recently received a `HostValues` update. Use one control per screen
  if you need per-instance values.

## Two-way binding semantics

The 250 ms debounce coalesces fast keystroke streams, paste operations, and
fill-down sequences into a single `notifyOutputChanged` call. The
`_lastApplied` / `_lastEmitted` guards mean:

- The control never re-renders the workbook with the same JSON it just
  emitted (which would scroll the user back to A1 mid-edit).
- The control never emits the same JSON it just received from a Power Fx
  binding (which would create an infinite update loop).

Round-tripping a workbook through `Set(varWorkbook, Self.WorkbookData)` and
back into `WorkbookData: varWorkbook` is a no-op as far as the UI is
concerned.

## Prerequisites

- Node.js 18 or 20 (the LTS lines that pcf-scripts supports)
- The [Power Platform CLI (`pac`)](https://learn.microsoft.com/power-platform/developer/cli/introduction)
  for deploying solutions
- A Power Apps environment with the **Power Apps component framework for
  canvas apps** feature enabled (Power Platform admin center → Environments →
  your environment → Settings → Product → Features)

## Local development

```bash
npm install
npm run build              # development build
npm run build -- --buildMode production   # production build (minified)
npm start                  # opens the PCF test harness in a browser
```

| Script             | Purpose                                                            |
| ------------------ | ------------------------------------------------------------------ |
| `prebuild`         | Copies `@fortune-sheet/react/dist/index.css` to `FortuneSpreadsheet/css/fortune.css`. Runs automatically before every build. |
| `build`            | Runs `pcf-scripts build`.                                          |
| `rebuild`          | Clean + build.                                                     |
| `start`            | Launches `pcf-scripts start` (live test harness).                  |
| `lint` / `lint:fix`| Runs ESLint over the project.                                      |

To produce a webpack-bundle-analyzer report (helpful for size investigations):

```bash
FORTUNE_PCF_ANALYZE=1 npm run build
# → bundle-report.html in the project root
```

## Deployment to a Power Platform environment

Two common paths. The recommended one for a single control is **Push directly
via `pac pcf push`**.

### Option A — `pac pcf push` (fastest)

```bash
# 1. Authenticate once (browser sign-in)
pac auth create --url https://<your-env>.crm.dynamics.com

# 2. Build a production bundle
npm run build -- --buildMode production

# 3. Push the control. -pp is the publisher prefix.
pac pcf push --publisher-prefix fortune
```

After the push completes, the control appears in **Make.powerapps.com →
Solutions → Default solution → Custom controls** under
`FortunePCF.FortuneSpreadsheet`.

### Option B — package as a managed/unmanaged solution

```bash
# 1. Production build
npm run build -- --buildMode production

# 2. Scaffold a solution project alongside this PCF project (only once)
mkdir ../FortuneSpreadsheetSolution && cd ../FortuneSpreadsheetSolution
pac solution init --publisher-name fortune --publisher-prefix fortune

# 3. Reference this PCF project
pac solution add-reference --path ../fortune-js

# 4. Build the .zip (msbuild produces an unmanaged solution by default)
dotnet build -c Release   # or: msbuild /p:Configuration=Release

# 5. Import bin/Release/FortuneSpreadsheetSolution.zip via the maker portal
```

> **Note on `MaxUploadFileSize`**: the FortuneSheet bundle is small enough
> that the default 5 MB tenant `MaxUploadFileSize` is expected to be
> sufficient. The 100 MB bump that was required for the Univer-based control
> is **not** needed here. If you do hit
> `Webresource content size is too big.` (`ErrorCode 0x80160000`) at import
> time, raise the limit; otherwise leave it alone.

## Using the control in a Canvas App

1. In the maker portal, open your app and turn on
   **Settings → Upcoming features → Components → Code components for canvas
   apps** (if not already on).
2. **Insert → Get more components → Code → FortuneSpreadsheet** → **Import**.
3. Drop the imported `FortuneSpreadsheet` control onto a screen. It auto-sizes
   to its container; give it generous height (≥ 400 px).
4. Bind the properties:

   ```powerfx
   // OnVisible of the screen
   Set(varWorkbook, "")     // empty string => blank workbook
   ```

   On the control:

   ```
   WorkbookData: varWorkbook
   OnChange:    Set(varWorkbook, Self.WorkbookData)
   ```

### Example: persist the workbook to a Dataverse text field

```powerfx
// OnVisible of EditScreen — load the saved JSON into the control
Set(
  varWorkbook,
  LookUp(Spreadsheets, ID = ThisItem.ID).WorkbookJson
)

// OnChange of the FortuneSpreadsheet control — push edits back into a buffer
Set(varWorkbook, Self.WorkbookData)

// OnSelect of a Save button
Patch(
  Spreadsheets,
  LookUp(Spreadsheets, ID = ThisItem.ID),
  { WorkbookJson: varWorkbook }
)
```

> **Note** — `WorkbookData` is a `Multiple` (multi-line text) property, which
> Power Fx treats as `Text`. Dataverse multi-line text columns hold up to 1 MB,
> which is plenty for typical workbooks; very large workbooks may need a
> dedicated file column.

### Example: template with editable input cells

```powerfx
// OnVisible
Set(varWorkbook, MyTemplateJson)   // a workbook with header rows + form area

// On the FortuneSpreadsheet control
WorkbookData:    varWorkbook
ReadOnly:        false
EditableRanges:  JSON([
  { sheet: "Form",     "range": "B2:D2" },
  { sheet: "Form",     "range": "B5:B20" },
  { sheet: "Comments", "range": "A1:A100" }
])
```

The `Form` and `Comments` sheets are locked except for the listed ranges; any
other sheets in the workbook stay fully editable. Reset to `""` to remove all
template restrictions.

### Example: locked structure with editable cells

```powerfx
WorkbookData:        varWorkbook
ReadOnly:            false
ProtectStructure:    true       // tabs are locked; cells stay editable
```

Useful when the template defines a fixed set of sheets users must fill in
without reorganizing.

### Example: cells driven by Power Apps state via `HOST()`

```powerfx
// Properties on the FortuneSpreadsheet control
WorkbookData: varWorkbook
HostValues: {
    UserName:  User().FullName,
    Region:    Dropdown_Region.Selected.Value,
    UnitPrice: LookUp(Products, ID = ThisItem.ProductID, Price),
    AsOf:      Text(Today(), "yyyy-mm-dd")
}
```

In the workbook, cells can reference these directly:

```
A1: =HOST("UserName")
B1: ="Region: " & HOST("Region")
C1: =HOST("UnitPrice") * 1.1
D1: =HOST("AsOf")
```

When `Dropdown_Region` changes or `ThisItem.ProductID` re-binds, the affected
cells recompute automatically.

### Example: read-only display

```powerfx
ReadOnly:    true
WorkbookData: varReportSnapshot
```

Cell editing is blocked and the toolbar's edit-affecting buttons disable
themselves automatically.

## Limitations

- **No image / chart import from .xlsx.** FortuneSheet supports images at
  runtime, but the Python converter doesn't roundtrip them.
- **Theme / indexed colors aren't translated** by `xlsx_to_fortune.py`. Direct
  ARGB colors map across.
- **`ProtectStructure` does not block reordering tabs by drag.** It blocks
  add / delete / rename. Drag-reorder isn't gated by a `before*` hook in
  FortuneSheet's API surface as of 1.0.4.
- **Paste is denied while `EditableRanges` is active.** This is a deliberate
  conservative choice — see the section above.
- **Full-column references with `MATCH(..., 0)` crash.** Patterns like
  `=INDEX(Sheet2!B:B, MATCH($A2, Sheet2!$A:$A, 0))` work in Excel but throw
  `#ERROR!` here. The bundled `@formulajs/formulajs` `MATCH` calls
  `.toLowerCase()` on every cell value when matching strings, and full-column
  ranges include trailing `null` cells beyond the data — the first null
  blows up. **Workaround:** bound the range to actual data, e.g.
  `=INDEX(Sheet2!$B$1:$B$20, MATCH($A2, Sheet2!$A$1:$A$20, 0))`.
- **`HOST()` is not in the autocomplete dropdown.** The function evaluates
  fine when typed; it just isn't advertised by the formula-bar suggestions.
- **`HOST()` lookups are screen-global.** All `FortuneSpreadsheet` instances
  on a screen resolve `HOST()` against the most recently updated `HostValues`
  prop. Use a single control per screen when per-instance values matter.
- Locale: English only. Adding more locales is a small change (pass `lang`
  to `<Workbook>` and import the matching locale file from `@fortune-sheet/core/dist/locale`).

## Project layout

```
.
├── FortuneSpreadsheet/
│   ├── ControlManifest.Input.xml       # PCF manifest
│   ├── index.ts                        # Control implementation (mounts FortuneSheet via React)
│   ├── Host.tsx                        # JSX wrapper around <Workbook> (kept JSX-free of index.ts)
│   ├── formula-parser.d.ts             # Ambient module decl for @fortune-sheet/formula-parser
│   ├── css/
│   │   ├── fortune.css                 # Generated by scripts/copy-fortune-css.js
│   │   └── FortuneSpreadsheet.css      # Host wrapper styles
│   └── generated/                      # Regenerated by pcf-scripts on each build
├── webpack.config.js                   # Custom webpack overrides (bundle-analyzer only)
├── scripts/
│   ├── copy-fortune-css.js             # Pre-build CSS copy
│   └── xlsx_to_fortune.py              # Build-time xlsx → JSON converter
├── featureconfig.json                  # Enables custom webpack in pcf-scripts
└── fortune-js.pcfproj                  # MSBuild project for solution packaging
```

## Troubleshooting

- **`pcf-1045: bundle exceeds the maximum size of 5MB`** — A new dependency
  pushed the bundle over budget. Run `FORTUNE_PCF_ANALYZE=1 npm run build`
  and inspect `bundle-report.html`.
- **EditableRanges not enforced** — Confirm the JSON parses (check browser
  console for parse warnings) and that the `sheet` field matches the
  worksheet's display name exactly (case-sensitive).
- **Add-sheet "+" still visible with `ProtectStructure: true`** — Likely a
  locale issue. The CSS hides `[aria-label="New sheet"]`; if FortuneSheet
  changes that label in a future release, update
  `FortuneSpreadsheet/css/FortuneSpreadsheet.css`.
- **`WorkbookData` doesn't update on every keystroke** — By design. Edits
  are debounced for 250 ms before `notifyOutputChanged` fires, both to limit
  Power Fx churn and to coalesce paste / fill-down operations.
- **Workbook renders blank after a programmatic `Set()` to dense `data`** —
  Fixed in 1.0.5. Previously, JSON containing `data` (a dense matrix) but no
  `celldata` slot triggered FortuneSheet's `initSheetData` to overwrite
  `data` with an empty grid; the control now converts `data` → `celldata`
  before mounting so both shapes round-trip cleanly.
- **A programmatic reset (`Set(workbookVar, originalJson)`) is silently
  ignored** — Fixed in 1.0.5. Previously, the echo-detector compared
  incoming JSON against the *original* applied state forever, so resetting
  back to that value looked like a stale echo. The detector now tracks the
  *current* engine state, so any push that differs from what's on screen
  takes effect.
- **A formula like `=INDEX(Other!B:B, MATCH(...))` returns `#ERROR!`** —
  See the matching entry under *Limitations* above.
- **`HOST("foo")` returns `#N/A`** — The key isn't present in `HostValues`.
  Lookup is case-sensitive; check spelling and that the Power Fx expression
  actually returned a value.
- **`HOST("foo")` returns `#VALUE!`** — The value resolved to a non-scalar
  (record, table, `Date`, etc.). Wrap it in `Text(...)`, `Value(...)`, or a
  similar Power Fx coercion so a primitive crosses the boundary.

## License

This wrapper is provided as-is. FortuneSheet itself is licensed under MIT;
see [the FortuneSheet repository](https://github.com/ruilisi/fortune-sheet)
for terms.
