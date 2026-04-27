import * as React from "react";
import { Workbook, WorkbookInstance } from "@fortune-sheet/react";
import type { Sheet, Hooks } from "@fortune-sheet/core";

/**
 * Thin React wrapper around FortuneSheet's <Workbook>. Lives in its own .tsx
 * file because the PCF manifest validator only accepts a `.ts` entrypoint
 * (see ControlManifest.Input.xml `<code path="index.ts">`); index.ts stays
 * JSX-free and renders this component via React's createRoot API.
 *
 * Reactive props (allowEdit, structureProtected, dataVersion) flow through
 * normally. The hooks wrapper and onChange callback are held by useRef so
 * Workbook's data-init useEffect doesn't re-fire on every parent re-render —
 * the wrapper still dispatches to live methods at fire time, so
 * EditableRanges / ProtectStructure changes take effect.
 *
 * `dataVersion` is used as Workbook's React `key`, so external data swaps
 * (the user pasting new WorkbookData JSON) deterministically remount the
 * engine. We can't use Workbook's imperative `updateSheet` API for arbitrary
 * incoming JSON because it matches sheets by `id` — incoming JSON without
 * matching ids gets *appended* rather than replacing the workbook.
 */

export interface HostController {
    /** Live read at fire time so external state changes don't trigger re-renders. */
    readData: () => Sheet[];
    readHooks: () => Hooks;
    onChange: (d: Sheet[]) => void;
    forwardedRef: React.MutableRefObject<WorkbookInstance | null>;
}

export interface HostProps {
    controller: HostController;
    allowEdit: boolean;
    structureProtected: boolean;
    /** True when EditableRanges contains at least one entry. The
     * `beforeUpdateCell` hook only catches typed-into-cell edits; clear /
     * delete-cell / sort go through different code paths that bypass hooks,
     * so we additionally remove those items from the context menus. */
    editableRangesActive: boolean;
    /** Bumped by index.ts whenever external WorkbookData changes; used as
     * the Workbook's React key to force a clean remount. */
    dataVersion: number;
}

// Default cellContextMenu / headerContextMenu (mirrored from
// @fortune-sheet/core's defaultSettings). We filter from these defaults so
// our protection knobs work even though we don't otherwise customize the
// menus.
const DEFAULT_CELL_CONTEXT_MENU = [
    "copy", "paste", "|",
    "insert-row", "insert-column", "delete-row", "delete-column",
    "delete-cell", "hide-row", "hide-column",
    "set-row-height", "set-column-width", "|",
    "clear", "sort", "orderAZ", "orderZA", "filter", "chart", "image",
    "link", "data", "cell-format",
];
const DEFAULT_HEADER_CONTEXT_MENU = [
    "copy", "paste", "|",
    "insert-row", "insert-column", "delete-row", "delete-column",
    "delete-cell", "hide-row", "hide-column",
    "set-row-height", "set-column-width", "|",
    "clear", "sort", "orderAZ", "orderZA",
];

// Items that change the row/column structure of the sheet.
const STRUCTURE_ITEMS = new Set([
    "insert-row", "insert-column", "delete-row", "delete-column",
    "hide-row", "hide-column", "set-row-height", "set-column-width",
    // delete-cell shifts surrounding cells, so it counts as structural too.
    "delete-cell",
]);

// Items that mutate cell contents and bypass the beforeUpdateCell hook.
const CONTENT_MUTATION_ITEMS = new Set([
    "paste", "clear", "delete-cell", "sort", "orderAZ", "orderZA", "data",
]);

function filterMenu(
    items: readonly string[],
    drop: (item: string) => boolean,
): string[] {
    const out: string[] = [];
    for (const it of items) if (!drop(it)) out.push(it);
    // Collapse adjacent "|" separators and strip leading/trailing ones.
    const cleaned: string[] = [];
    for (const it of out) {
        if (it === "|" && (cleaned.length === 0 || cleaned[cleaned.length - 1] === "|")) continue;
        cleaned.push(it);
    }
    while (cleaned[cleaned.length - 1] === "|") cleaned.pop();
    return cleaned;
}

/**
 * Wrapper hooks object that delegates to the live hooks at fire time. The
 * outer reference stays stable across renders, but each method dispatches
 * to whatever index.ts has staged most recently.
 */
function buildLiveHooks(read: () => Hooks): Hooks {
    return {
        beforeUpdateCell: (r, c, v) => read().beforeUpdateCell?.(r, c, v) ?? true,
        beforePaste: (sel, content) => read().beforePaste?.(sel, content) ?? true,
        beforeAddSheet: (s) => read().beforeAddSheet?.(s) ?? true,
        beforeDeleteSheet: (id) => read().beforeDeleteSheet?.(id) ?? true,
        beforeUpdateSheetName: (id, oldN, newN) =>
            read().beforeUpdateSheetName?.(id, oldN, newN) ?? true,
    };
}

export const Host: React.FC<HostProps> = ({
    controller,
    allowEdit,
    structureProtected,
    editableRangesActive,
    dataVersion,
}) => {
    // Stable across renders. Workbook's data-init useEffect deps include
    // `hooks` and `onChange` — handing it the same references each render
    // avoids re-firing that effect mid-edit.
    const stableHooks = React.useRef<Hooks>(buildLiveHooks(controller.readHooks));
    const stableOnChange = React.useRef<(d: Sheet[]) => void>(controller.onChange);

    // `data` is read fresh on each remount (i.e. when dataVersion changes).
    // Workbook only consumes its `data` prop on initial mount (it guards on
    // _.isEmpty(luckysheetfile)), so passing fresh data here only matters
    // when React actually remounts via the key prop below.
    const data = controller.readData();
    const sheetTabMenu = structureProtected ? EMPTY_MENU : undefined;

    const cellMenu = React.useMemo(() => {
        if (!structureProtected && !editableRangesActive) return undefined;
        return filterMenu(DEFAULT_CELL_CONTEXT_MENU, (it) =>
            (structureProtected && STRUCTURE_ITEMS.has(it)) ||
            (editableRangesActive && CONTENT_MUTATION_ITEMS.has(it))
        );
    }, [structureProtected, editableRangesActive]);
    const headerMenu = React.useMemo(() => {
        if (!structureProtected && !editableRangesActive) return undefined;
        return filterMenu(DEFAULT_HEADER_CONTEXT_MENU, (it) =>
            (structureProtected && STRUCTURE_ITEMS.has(it)) ||
            (editableRangesActive && CONTENT_MUTATION_ITEMS.has(it))
        );
    }, [structureProtected, editableRangesActive]);

    // After each (re)mount, force-compute all formulas. Pre-set
    // `{ "f": "=..." }` cells in incoming WorkbookData carry no cached `v`,
    // and FortuneSheet doesn't auto-compute on initial load — affected
    // cells render blank until the user manually re-enters the formula.
    // Using dataVersion as the dep means this fires on every remount the
    // index.ts triggers via the Workbook key. The setTimeout(0) defers
    // until after Workbook's own data-init useEffect has wired up the
    // workbook context — calling calculateFormula synchronously inside
    // this effect runs before that and silently no-ops.
    React.useEffect(() => {
        const t = window.setTimeout(() => {
            try { controller.forwardedRef.current?.calculateFormula?.(); }
            catch { /* ignore */ }
        }, 0);
        return () => window.clearTimeout(t);
    }, [dataVersion, controller]);

    return (
        <Workbook
            key={dataVersion}
            ref={controller.forwardedRef}
            data={data}
            allowEdit={allowEdit}
            hooks={stableHooks.current}
            sheetTabContextMenu={sheetTabMenu}
            cellContextMenu={cellMenu}
            headerContextMenu={headerMenu}
            onChange={stableOnChange.current}
            showToolbar={true}
            showFormulaBar={true}
            showSheetTabs={true}
            currency="$"
            lang="en"
        />
    );
};

// Reuse the same empty-array reference whenever ProtectStructure is on, so
// the prop's identity doesn't churn between renders.
const EMPTY_MENU: string[] = [];
