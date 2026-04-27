#!/usr/bin/env python3
"""Convert an .xlsx workbook to a FortuneSheet sheets-array JSON snapshot.

The output is the same shape the FortuneSpreadsheet PCF control consumes via
its `WorkbookData` property: a JSON array of FortuneSheet `Sheet` objects with
cells, formulas, basic styling, merges, freeze panes, column widths, and row
heights.

Requires: openpyxl  (pip install openpyxl)

Usage:
    python xlsx_to_fortune.py input.xlsx                     # writes input.json
    python xlsx_to_fortune.py input.xlsx -o workbook.json
    python xlsx_to_fortune.py input.xlsx --stdout            # prints to stdout
    python xlsx_to_fortune.py input.xlsx --indent 2          # pretty-print

Limitations (intentional, to keep the script small):
  * Theme/indexed colors are skipped (only direct ARGB colors map across).
  * Conditional formatting, data validation, charts, images, and pivot tables
    are not exported. Configure them through FortuneSheet's runtime APIs.
  * Defined names, comments, and rich-text per-run formatting are dropped.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

try:
    from openpyxl import load_workbook
    from openpyxl.cell.cell import Cell
    from openpyxl.utils import column_index_from_string
    from openpyxl.utils.cell import coordinate_from_string, range_boundaries
    from openpyxl.workbook import Workbook
    from openpyxl.worksheet.worksheet import Worksheet
except ImportError:  # pragma: no cover - import-time guidance
    print(
        "openpyxl is required. Install it with: pip install openpyxl",
        file=sys.stderr,
    )
    raise


# FortuneSheet (Luckysheet-derived) cell-type discriminators on `v.ct.t`
CT_STRING = "s"
CT_NUMBER = "n"
CT_BOOLEAN = "b"
CT_INLINE = "inlineStr"

# Excel column-width unit ≈ 7 px per character (defaults assume Calibri 11)
PX_PER_CHAR = 7.0
DEFAULT_COL_WIDTH_PX = 73    # FortuneSheet default
# Excel row height is in points; convert to px at 96 DPI / 72 pt
PT_TO_PX = 96.0 / 72.0
DEFAULT_ROW_HEIGHT_PX = 19   # FortuneSheet default

# FortuneSheet alignment enums (mirrors Luckysheet):
#   ht (horizontal): 0 center, 1 left, 2 right
#   vt (vertical):   0 center, 1 top,  2 bottom
ALIGN_H = {"left": 1, "center": 0, "centerContinuous": 0, "right": 2, "justify": 1, "fill": 1, "distributed": 0}
ALIGN_V = {"top": 1, "center": 0, "bottom": 2, "justify": 0, "distributed": 0}


def _color_to_hex(color) -> str | None:
    """Map an openpyxl Color to '#RRGGBB'; returns None if not direct ARGB."""
    if color is None:
        return None
    if getattr(color, "type", None) != "rgb":
        return None
    rgb = color.rgb
    if not rgb or not isinstance(rgb, str):
        return None
    if len(rgb) == 8:
        rgb = rgb[2:]  # drop alpha
    if len(rgb) != 6:
        return None
    return "#" + rgb.upper()


def _value_payload(cell: Cell) -> dict[str, Any]:
    """Build the inner `v` dict (cell value/format/style) for a single cell.

    FortuneSheet stores everything that affects a cell's appearance and value
    inside `celldata[i].v`: raw value (`v`), formatted display (`m`), value
    type (`ct.t`), number format (`ct.fa`), font / fill / alignment flags.
    """
    v: dict[str, Any] = {}
    value = cell.value

    # ---- Value / formula / display
    if isinstance(value, str) and value.startswith("="):
        v["f"] = value
        # Engine recomputes; leave `v` undefined so it's recalculated.
    elif isinstance(value, bool):
        v["v"] = bool(value)
        v["m"] = "TRUE" if value else "FALSE"
        v["ct"] = {"fa": "General", "t": CT_BOOLEAN}
    elif isinstance(value, (int, float)):
        v["v"] = value
        # Use openpyxl's formatted display when possible; fall back to str.
        v["m"] = _format_number(value, cell.number_format)
        v["ct"] = {"fa": cell.number_format or "General", "t": CT_NUMBER}
    elif value is None:
        # Style-only cell — caller decides whether to keep it.
        pass
    else:
        s = str(value)
        v["v"] = s
        v["m"] = s
        v["ct"] = {"fa": "@", "t": CT_STRING}

    # If we recorded a formula but the workbook also cached a value (we loaded
    # with data_only=False so we get formulas, not cached results), we don't
    # populate `v` — the engine recomputes on first render.

    # ---- Number format override (applies even when no value is set)
    nf = cell.number_format
    if nf and nf != "General" and "ct" not in v and value is not None:
        v["ct"] = {"fa": nf, "t": CT_NUMBER if isinstance(value, (int, float)) else CT_STRING}

    # ---- Font
    font = cell.font
    if font is not None:
        if font.bold:
            v["bl"] = 1
        if font.italic:
            v["it"] = 1
        if font.underline and font.underline != "none":
            v["un"] = 1
        if font.strike:
            v["cl"] = 1  # cl = strikethrough in Luckysheet/FortuneSheet
        if font.name:
            v["ff"] = font.name
        if font.size:
            v["fs"] = float(font.size)
        fc = _color_to_hex(font.color)
        if fc:
            v["fc"] = fc

    # ---- Fill (solid only)
    fill = cell.fill
    if fill is not None and getattr(fill, "patternType", None) == "solid":
        bg = _color_to_hex(fill.fgColor)
        if bg:
            v["bg"] = bg

    # ---- Alignment
    align = cell.alignment
    if align is not None:
        if align.horizontal in ALIGN_H:
            v["ht"] = ALIGN_H[align.horizontal]
        if align.vertical in ALIGN_V:
            v["vt"] = ALIGN_V[align.vertical]
        if align.wrap_text:
            # tb = text-break: 0 truncate, 1 overflow, 2 wrap
            v["tb"] = "2"

    return v


def _format_number(value, number_format: str | None) -> str:
    """Best-effort string display for a numeric value with the given format."""
    if number_format in (None, "General", "@"):
        return str(value)
    # Fallback: don't try to faithfully render Excel format codes here. The
    # FortuneSheet engine re-formats on render using `ct.fa`, so `m` is just an
    # initial display string. `str(value)` keeps the JSON small and readable.
    return str(value)


def _parse_freeze(freeze_panes: str | None) -> dict | None:
    """Convert openpyxl freeze_panes (e.g. 'B3') into FortuneSheet's `frozen`.

    Returns None if there's no freeze, otherwise:
      { "type": "rangeBoth"|"rangeRow"|"rangeColumn",
        "range": { "row_focus": rIdx, "column_focus": cIdx } }
    """
    if not freeze_panes:
        return None
    try:
        col_letters, row_idx = coordinate_from_string(freeze_panes)
        col_idx = column_index_from_string(col_letters) - 1  # 0-based
        row_idx = max(0, int(row_idx) - 1)
    except Exception:
        return None

    if col_idx > 0 and row_idx > 0:
        ftype = "rangeBoth"
    elif row_idx > 0:
        ftype = "rangeRow"
    elif col_idx > 0:
        ftype = "rangeColumn"
    else:
        return None

    return {
        "type": ftype,
        "range": {"row_focus": row_idx - 1, "column_focus": col_idx - 1},
    }


def _parse_merges(ws: Worksheet) -> dict[str, dict[str, int]]:
    """FortuneSheet merge config: keyed by 'r_c' anchor → {r,c,rs,cs}."""
    out: dict[str, dict[str, int]] = {}
    for merged in ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = range_boundaries(str(merged))
        anchor_r = min_row - 1
        anchor_c = min_col - 1
        out[f"{anchor_r}_{anchor_c}"] = {
            "r": anchor_r,
            "c": anchor_c,
            "rs": (max_row - min_row + 1),
            "cs": (max_col - min_col + 1),
        }
    return out


def _column_widths(ws: Worksheet) -> dict[str, int]:
    """FortuneSheet config.columnlen[colIndex] = pixelWidth."""
    out: dict[str, int] = {}
    for letter, dim in ws.column_dimensions.items():
        if not letter or not dim.width:
            continue
        try:
            idx = column_index_from_string(letter) - 1
        except Exception:
            continue
        out[str(idx)] = round(float(dim.width) * PX_PER_CHAR)
    return out


def _row_heights(ws: Worksheet) -> dict[str, int]:
    """FortuneSheet config.rowlen[rowIndex] = pixelHeight."""
    out: dict[str, int] = {}
    for idx, dim in ws.row_dimensions.items():
        if idx is None or not dim.height:
            continue
        out[str(int(idx) - 1)] = round(float(dim.height) * PT_TO_PX)
    return out


def _hidden_columns(ws: Worksheet) -> dict[str, int]:
    """FortuneSheet config.colhidden[colIndex] = 0 (the value 0 means hidden)."""
    out: dict[str, int] = {}
    for letter, dim in ws.column_dimensions.items():
        if not letter or not dim.hidden:
            continue
        try:
            idx = column_index_from_string(letter) - 1
        except Exception:
            continue
        out[str(idx)] = 0
    return out


def _hidden_rows(ws: Worksheet) -> dict[str, int]:
    out: dict[str, int] = {}
    for idx, dim in ws.row_dimensions.items():
        if idx is None or not dim.hidden:
            continue
        out[str(int(idx) - 1)] = 0
    return out


def _sheet_id(name: str, used: set[str]) -> str:
    """Produce a deterministic, unique sheet id derived from the sheet name."""
    safe = "".join(ch if ch.isalnum() else "-" for ch in name).strip("-").lower() or "sheet"
    candidate = safe
    n = 2
    while candidate in used:
        candidate = f"{safe}-{n}"
        n += 1
    used.add(candidate)
    return candidate


def _convert_sheet(ws: Worksheet, order: int, used_ids: set[str]) -> dict:
    sid = _sheet_id(ws.title, used_ids)

    celldata: list[dict] = []
    max_row = ws.max_row or 0
    max_col = ws.max_column or 0

    if max_row and max_col:
        for row in ws.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
            for cell in row:
                v = _value_payload(cell)
                if not v:
                    continue
                celldata.append({"r": cell.row - 1, "c": cell.column - 1, "v": v})

    config: dict[str, Any] = {}
    merges = _parse_merges(ws)
    if merges:
        config["merge"] = merges
    cw = _column_widths(ws)
    if cw:
        config["columnlen"] = cw
    rh = _row_heights(ws)
    if rh:
        config["rowlen"] = rh
    ch = _hidden_columns(ws)
    if ch:
        config["colhidden"] = ch
    rhid = _hidden_rows(ws)
    if rhid:
        config["rowhidden"] = rhid

    sheet: dict[str, Any] = {
        "name": ws.title,
        "id": sid,
        "order": order,
        "row": max(max_row, 100),
        "column": max(max_col, 26),
        "celldata": celldata,
        "config": config,
        "status": 1 if order == 0 else 0,  # 1 = active sheet
        "showGridLines": 1 if ws.sheet_view.showGridLines else 0,
    }

    frozen = _parse_freeze(ws.freeze_panes)
    if frozen:
        sheet["frozen"] = frozen

    tab_color = _color_to_hex(ws.sheet_properties.tabColor)
    if tab_color:
        sheet["color"] = tab_color

    return sheet


def convert(workbook_path: Path) -> list[dict]:
    wb: Workbook = load_workbook(workbook_path, data_only=False)
    used_ids: set[str] = set()
    return [_convert_sheet(ws, idx, used_ids) for idx, ws in enumerate(wb.worksheets)]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("input", type=Path, help="Path to the .xlsx file")
    parser.add_argument("-o", "--output", type=Path, help="Output JSON path (defaults to <input>.json)")
    parser.add_argument("--stdout", action="store_true", help="Write JSON to stdout instead of a file")
    parser.add_argument("--indent", type=int, default=None, help="Pretty-print with this indent")
    args = parser.parse_args(argv)

    if not args.input.exists():
        print(f"input not found: {args.input}", file=sys.stderr)
        return 1

    payload = convert(args.input)
    text = json.dumps(payload, indent=args.indent, ensure_ascii=False)

    if args.stdout:
        sys.stdout.write(text)
        if not text.endswith("\n"):
            sys.stdout.write("\n")
    else:
        out_path = args.output or args.input.with_suffix(".json")
        out_path.write_text(text, encoding="utf-8")
        print(f"wrote {out_path} ({len(text):,} chars, {len(payload)} sheet(s))")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
