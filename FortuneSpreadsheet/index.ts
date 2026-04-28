import * as React from "react";
import { createRoot, Root } from "react-dom/client";
import { WorkbookInstance } from "@fortune-sheet/react";
import { locale } from "@fortune-sheet/core";
import type { Sheet, Hooks, Context, Cell, CellWithRowAndCol } from "@fortune-sheet/core";
import * as formulaParser from "@fortune-sheet/formula-parser";

import { Host, HostController, HostProps } from "./Host";

// Shared map populated from the most recent HostValues prop. Lookup target
// for the HOST() formula registered on every fortune-sheet Parser instance
// (see _patchParserOnce below). With multiple FortuneSpreadsheet PCFs on
// one screen, all HOST() calls would resolve against whichever instance
// updated last — acceptable v1 limitation; documented in the manifest.
const _hostValues = new Map<string, unknown>();

// Parser error sentinels. The parser maps a thrown Error whose `message`
// matches one of these to the corresponding "#N/A" / "#VALUE!" cell render
// (see node_modules/@fortune-sheet/formula-parser/lib/error.js).
const _ERR_NA = (formulaParser as unknown as { ERROR_NOT_AVAILABLE?: string }).ERROR_NOT_AVAILABLE ?? "N/A";
const _ERR_VALUE = (formulaParser as unknown as { ERROR_VALUE?: string }).ERROR_VALUE ?? "VALUE";

// Patch Parser.prototype.parse to lazily register HOST on first evaluation.
// fortune-sheet's FormulaCache does `this.parser = new formulaParser.Parser()`
// (core/dist/index.js:56196), and there is no public custom-function API on
// @fortune-sheet/react. Webpack exposes the formula-parser module as an
// immutable ESM namespace — `Parser` is a read-only getter, so replacing the
// constructor fails with "Cannot set property Parser of #<Object>". Patching
// the prototype's `parse` method sidesteps that: every parser instance lands
// here on its first formula evaluation, registers HOST once, then delegates.
(function _patchParserOnce(): void {
    interface ParserInstance {
        setFunction: (n: string, fn: (p: unknown[]) => unknown) => void;
        parse: (...args: unknown[]) => unknown;
        __hostRegistered?: boolean;
    }
    const ParserCtor = (formulaParser as unknown as { Parser?: { prototype?: ParserInstance & { __hostPatched?: boolean } } }).Parser;
    const proto = ParserCtor?.prototype;
    if (!proto || proto.__hostPatched) return;
    const origParse = proto.parse;
    // Forward ALL arguments — fortune-sheet calls parse(expression, { sheetId })
    // and the parser resolves cell references against that options bag. Dropping
    // the second arg breaks every A1-style reference with #ERROR!.
    proto.parse = function (this: ParserInstance, ...args: unknown[]): unknown {
        if (!this.__hostRegistered) {
            try { this.setFunction("HOST", _hostLookup); }
            catch (err) { console.warn("[FortuneSpreadsheet] HOST setFunction failed", err); }
            this.__hostRegistered = true;
        }
        return origParse.apply(this, args);
    };
    proto.__hostPatched = true;
})();

function _hostLookup(params: unknown[]): unknown {
    const key = params?.[0];
    if (typeof key !== "string" || key.length === 0) {
        throw new Error(_ERR_VALUE);
    }
    if (!_hostValues.has(key)) {
        throw new Error(_ERR_NA);
    }
    const v = _hostValues.get(key);
    if (v === null || v === undefined) {
        throw new Error(_ERR_NA);
    }
    if (typeof v === "object") {
        // Records, arrays, Date, etc. — Power Apps users should reduce to a
        // primitive themselves (Text(), Value(), etc.) before passing in.
        throw new Error(_ERR_VALUE);
    }
    return v;
}

// FortuneSheet ships the toolbar font picker with "Times New Roman" first in
// the locale's top-level `fontarray`, and shows `fontarray[0]` as the
// displayed value whenever the active cell has no explicit `ff`. Reorder
// the array in place so Arial surfaces as the default. Module-level — runs
// once per bundle load.
// (The actual rendered font for cells with no `ff` is already
// Helvetica Neue → Helvetica → Arial → sans-serif via the engine's
// hard-coded defaultFont(); this only changes what the toolbar displays.)
(function setDefaultFontToArial() {
    const target = "Arial";
    const promote = (loc: { fontarray?: string[] } | undefined): void => {
        const arr = loc?.fontarray;
        if (!Array.isArray(arr)) return;
        const idx = arr.indexOf(target);
        if (idx === 0) return;
        if (idx > 0) arr.splice(idx, 1);
        arr.unshift(target);
    };
    // Mutate every locale we might resolve to. The harness sometimes auto-
    // detects "en-US" (which falls back to "en") but the user could also
    // pass a different lang via Settings; keep them all in sync.
    try {
        for (const lang of ["en", "es", "ru", "hi", "zh", "zh_tw"]) {
            promote(locale({ lang } as Context) as { fontarray?: string[] });
        }
    } catch {
        /* non-fatal */
    }
})();

// FortuneSheet's CSS ships as a separate manifest CSS resource
// (FortuneSpreadsheet/css/fortune.css, copied at prebuild from
// node_modules/@fortune-sheet/react/dist/index.css). Importing it here would
// inline ~63 KB into bundle.js for no reason — see scripts/copy-fortune-css.js.

import { IInputs, IOutputs } from "./generated/ManifestTypes";

const SAVE_DEBOUNCE_MS = 250;

interface RangeBox {
    r1: number;
    c1: number;
    r2: number;
    c2: number;
}

export class FortuneSpreadsheet implements ComponentFramework.StandardControl<IInputs, IOutputs> {
    private _container!: HTMLDivElement;
    private _root?: Root;
    private _wbRef = React.createRef<WorkbookInstance>();
    private _notifyOutputChanged!: () => void;

    private _data: Sheet[] = [this._defaultSheet()];
    private _readOnly = false;
    private _structureProtected = false;
    /** sheet name (or "" for "active") → list of editable boxes. Empty map = no restrictions. */
    private _editableBySheet = new Map<string, RangeBox[]>();
    private _appliedEditableRanges = "";

    private _lastApplied = "";
    private _lastEmitted = "";
    /** Canonicalized (sorted-keys) form of _lastApplied / _lastEmitted, used
     * for round-trip equality checks. Raw-string comparison is unreliable
     * because the PCF host re-serializes echoed JSON with different key
     * ordering. */
    private _lastAppliedNorm = "";
    private _lastEmittedNorm = "";
    /** Bounded set of recent emission canonicals. The PCF host's
     * _onOutputChanged is async (it uses setTimeout) so when the user is
     * typing quickly, stale echoes can arrive AFTER newer emits. Without
     * remembering older emissions, those stale echoes look like external
     * input and trigger wb.updateSheet — which reverts the newer edits.
     * Capacity is small; we only need to cover in-flight echoes. */
    private _recentEmitNorms: string[] = [];
    private static readonly RECENT_EMIT_CAPACITY = 32;
    private _suppressEmit = false;
    private _saveTimer: number | undefined;
    private _mounted = false;
    private _controller?: HostController;
    /** Bumped whenever external WorkbookData changes; used as Workbook's
     * React `key` so the engine cleanly remounts with the new data instead
     * of trying to merge via the broken updateSheet API. */
    private _dataVersion = 0;
    private _resizeObserver?: ResizeObserver;
    private _resizeRaf?: number;
    private _onContextMenuCapture?: (e: Event) => void;
    private _onWheelCapture?: (e: Event) => void;

    public init(
        _context: ComponentFramework.Context<IInputs>,
        notifyOutputChanged: () => void,
        _state: ComponentFramework.Dictionary,
        container: HTMLDivElement
    ): void {
        this._notifyOutputChanged = notifyOutputChanged;

        // PCF may call init again with the same container on layout/theme
        // changes. The React root mounted to that node is still valid; bail.
        if (this._container === container) return;

        if (this._root) this._teardown();

        this._container = container;
        container.classList.add("fortune-pcf-host");
        container.innerHTML = "";
        container.style.boxSizing = "border-box";

        try {
            this._root = createRoot(container);
        } catch (err) {
            this._renderInitError(err);
        }

        // Power Apps Player attaches container-level listeners that swallow
        // events FortuneSheet expects to consume itself. Handlers below
        // intercept those events before they leave (or sometimes before
        // they reach) the control's DOM subtree.
        //
        // contextmenu — bubble phase: fortune-sheet's React-rendered
        //   context menu is built during the target/bubble of the right-
        //   click; we just stop the event before PA's app shell can
        //   dismiss it on the way up.
        this._onContextMenuCapture = (e: Event) => { e.stopPropagation(); };
        // wheel — CAPTURE phase: PA's app frame intercepts upward wheel
        //   deltas (the original report: "down works, up doesn't"). To
        //   guarantee both directions, we capture the event at the host
        //   before any descendant runs, suppress fortune-sheet's own wheel
        //   handler entirely, and drive the engine's scroll by setting
        //   `.luckysheet-scrollbar-y/.luckysheet-scrollbar-x.scrollTop/
        //   scrollLeft` directly — those elements have onScroll handlers
        //   that update context state and trigger a re-render, so the
        //   engine still does the actual repaint. Loses the engine's
        //   row-snap step, but a pixel-level wheel scroll is the canonical
        //   spreadsheet UX anyway.
        this._onWheelCapture = (e: Event) => {
            const we = e as WheelEvent;
            e.stopPropagation();
            if (we.cancelable) we.preventDefault();
            if (we.deltaY === 0 && we.deltaX === 0) return;
            if (we.deltaY !== 0) {
                const sbY = this._container.querySelector(".luckysheet-scrollbar-y") as HTMLElement | null;
                if (sbY) sbY.scrollTop = sbY.scrollTop + we.deltaY;
            }
            if (we.deltaX !== 0) {
                const sbX = this._container.querySelector(".luckysheet-scrollbar-x") as HTMLElement | null;
                if (sbX) sbX.scrollLeft = sbX.scrollLeft + we.deltaX;
            }
        };
        container.addEventListener("contextmenu", this._onContextMenuCapture);
        container.addEventListener("wheel", this._onWheelCapture, { capture: true, passive: false });

        // FortuneSheet's <Workbook> only re-lays-out on `window.resize`
        // (see node_modules/@fortune-sheet/react: useEffect attaches
        // window.addEventListener("resize", ...)). Canvas Apps resizing
        // the PCF slot doesn't fire window resize, so the canvas keeps
        // its initial dimensions and the bottom (sheet tab bar) gets
        // clipped. Bridge the gap with a ResizeObserver that dispatches
        // a synthetic resize whenever the host's box changes. rAF-coalesce
        // to avoid storms during user-driven drag-resize in Studio.
        if (typeof ResizeObserver !== "undefined") {
            this._resizeObserver = new ResizeObserver(() => {
                if (this._resizeRaf !== undefined) return;
                this._resizeRaf = window.requestAnimationFrame(() => {
                    this._resizeRaf = undefined;
                    try { window.dispatchEvent(new Event("resize")); }
                    catch { /* ignore */ }
                });
            });
            this._resizeObserver.observe(container);
        }
    }

    public updateView(context: ComponentFramework.Context<IInputs>): void {
        this._applySize(context);

        if (!this._root) return;

        // Stage state first.
        this._readOnly = context.parameters.ReadOnly?.raw === true;
        this._structureProtected = context.parameters.ProtectStructure?.raw === true;
        this._applyEditableRanges(context.parameters.EditableRanges?.raw ?? "");
        const hostValuesChanged = this._applyHostValues(context.parameters.HostValues?.raw);
        this._container.classList.toggle("no-add-sheet", this._structureProtected);

        const incoming = this._normalizeWorkbookInput(context.parameters.WorkbookData?.raw as string);

        // The PCF host (and the test harness) re-serializes JSON between
        // emit and echo with different key ordering, whitespace, etc. — so
        // raw-string comparison against _lastEmitted/_lastApplied always
        // misses, causing wb.updateSheet to fire on every echo and destroy
        // any in-progress edit. Compare canonicalized (sort_keys-style)
        // strings against a bounded set of recent emissions (covers stale
        // echoes that arrive after newer emits — see _recentEmitNorms).
        const incomingNorm = this._canonicalize(incoming.parsed);
        const isEcho = !!incomingNorm && (
            incomingNorm === this._lastAppliedNorm ||
            this._recentEmitNorms.includes(incomingNorm)
        );
        const dataChanged = !!incomingNorm && !isEcho;

        // eslint-disable-next-line no-console
        console.log("[FS] updateView", {
            mounted: this._mounted,
            wbReady: !!this._wbRef.current,
            dataChanged,
            isEcho,
            incomingLen: incoming.canonical.length,
            lastAppliedLen: this._lastApplied.length,
            recentEmits: this._recentEmitNorms.length,
            readOnly: this._readOnly,
            structureProtected: this._structureProtected,
            editableSheets: this._editableBySheet.size,
        });

        if (dataChanged) {
            this._data = this._toSheets(incoming.parsed);
            this._lastApplied = incoming.canonical;
            this._lastAppliedNorm = incomingNorm;
            // Bump dataVersion so Workbook remounts with the new data via
            // its React key. wb.updateSheet was unreliable: it matches
            // sheets by id and incoming JSON without a matching id gets
            // appended (sheets count grows from 1 to 2) instead of
            // replacing the workbook. A key-based remount is the cleanest
            // way to swap the entire workbook.
            this._dataVersion += 1;
            // Suppress the onChange that fires immediately after the new
            // Workbook mounts (it would otherwise re-emit the data we just
            // received and then count it as a fresh edit on the next echo).
            this._suppressEmit = true;
            setTimeout(() => { this._suppressEmit = false; }, 50);
        }

        // Mount the React tree on first call; re-render on subsequent calls
        // so reactive props (allowEdit, structureProtected) flow through.
        // Hooks and onChange use stable refs inside Host to avoid disturbing
        // the in-progress edit.
        this._mounted = true;
        this._render();

        // Recompute when HostValues changed but data didn't — when data also
        // changed, the dataVersion-bump path in Host.tsx already fires
        // calculateFormula() after the remount. Defer via setTimeout(0) so
        // we don't race a fresh mount that hasn't wired up its workbook
        // context yet (same reasoning as Host.tsx).
        if (hostValuesChanged && !dataChanged) {
            window.setTimeout(() => {
                try { this._wbRef.current?.calculateFormula?.(); }
                catch { /* ignore */ }
            }, 0);
        }
    }

    /**
     * Stable string form for round-trip equality. Recursively sorts object
     * keys so two JSONs that round-tripped through different serializers
     * compare equal. Returns "" for null/undefined.
     */
    private _canonicalize(v: unknown): string {
        if (v === null || v === undefined) return "";
        try {
            return JSON.stringify(v, this._sortReplacer());
        } catch {
            return "";
        }
    }

    private _sortReplacer(): (key: string, value: unknown) => unknown {
        const seen = new WeakSet<object>();
        return (_key, value) => {
            if (value && typeof value === "object" && !Array.isArray(value)) {
                if (seen.has(value as object)) return undefined;
                seen.add(value as object);
                const obj = value as Record<string, unknown>;
                const sorted: Record<string, unknown> = {};
                for (const k of Object.keys(obj).sort()) sorted[k] = obj[k];
                return sorted;
            }
            return value;
        };
    }

    public getOutputs(): IOutputs {
        return { WorkbookData: this._lastEmitted || this._lastApplied };
    }

    public destroy(): void {
        this._teardown();
    }

    private _teardown(): void {
        if (this._saveTimer !== undefined) {
            window.clearTimeout(this._saveTimer);
            this._saveTimer = undefined;
        }
        if (this._resizeRaf !== undefined) {
            window.cancelAnimationFrame(this._resizeRaf);
            this._resizeRaf = undefined;
        }
        try { this._resizeObserver?.disconnect(); } catch { /* ignore */ }
        this._resizeObserver = undefined;
        if (this._container) {
            if (this._onContextMenuCapture) {
                this._container.removeEventListener("contextmenu", this._onContextMenuCapture);
            }
            if (this._onWheelCapture) {
                this._container.removeEventListener("wheel", this._onWheelCapture, true);
            }
        }
        this._onContextMenuCapture = undefined;
        this._onWheelCapture = undefined;
        try { this._root?.unmount(); } catch { /* ignore */ }
        this._root = undefined;
        this._mounted = false;
        this._controller = undefined;
    }

    private _render(): void {
        if (!this._root) return;
        if (!this._controller) {
            this._controller = {
                readData: () => this._data,
                readHooks: () => this._buildHooks(),
                onChange: (d) => this._handleChange(d),
                forwardedRef: this._wbRef as React.MutableRefObject<WorkbookInstance | null>,
            };
        }
        const props: HostProps = {
            controller: this._controller,
            allowEdit: !this._readOnly,
            structureProtected: this._structureProtected,
            editableRangesActive: this._editableBySheet.size > 0,
            dataVersion: this._dataVersion,
        };
        this._root.render(React.createElement(Host, props));
    }

    /**
     * Build the hooks object once per render. Two responsibilities:
     *  - EditableRanges enforcement via beforeUpdateCell / beforePaste.
     *    FortuneSheet has no runtime authority enforcement; the documented
     *    `config.authority.allowRangeList` shape is typed `any` and ignored
     *    by the engine. Hooks are the only reliable mechanism.
     *  - ProtectStructure enforcement via beforeAddSheet / beforeDeleteSheet /
     *    beforeUpdateSheetName.
     */
    private _buildHooks(): Hooks {
        const hooks: Hooks = {};

        if (this._editableBySheet.size > 0) {
            hooks.beforeUpdateCell = (r, c) => this._isEditable(r, c);
            hooks.beforePaste = () => {
                // Block paste while EditableRanges is active. Paste touches
                // arbitrary cells and fortune-sheet doesn't tell us which
                // ones up-front, so the safest behavior is to deny.
                return false;
            };
        }

        if (this._structureProtected) {
            hooks.beforeAddSheet = () => false;
            hooks.beforeDeleteSheet = () => false;
            hooks.beforeUpdateSheetName = () => false;
        }

        return hooks;
    }

    private _isEditable(row: number, col: number): boolean {
        const wb = this._wbRef.current;
        if (!wb) return true;
        let sheetName: string | undefined;
        try {
            sheetName = wb.getSheet?.()?.name;
        } catch {
            return true;
        }

        // Lookup priority: explicit sheet match, then the "active" wildcard
        // (entries with no `sheet` field).
        const ranges = (sheetName && this._editableBySheet.get(sheetName))
            ?? this._editableBySheet.get("");

        if (!ranges) {
            // No restriction recorded for this sheet → fully editable.
            return true;
        }

        for (const b of ranges) {
            if (row >= b.r1 && row <= b.r2 && col >= b.c1 && col <= b.c2) {
                return true;
            }
        }
        return false;
    }

    private _applyEditableRanges(raw: string): void {
        if (raw === this._appliedEditableRanges) return;
        this._appliedEditableRanges = raw;
        this._editableBySheet = new Map();

        if (!raw || !raw.trim()) return;

        let parsed: unknown;
        try {
            parsed = JSON.parse(raw);
        } catch (err) {
            console.warn("[FortuneSpreadsheet] EditableRanges parse failed", err);
            return;
        }
        if (!Array.isArray(parsed)) return;

        for (const e of parsed) {
            if (!e || typeof e !== "object") continue;
            const entry = e as { sheet?: unknown; range?: unknown };
            if (typeof entry.range !== "string") continue;
            const box = this._parseRange(entry.range);
            if (!box) continue;
            const key = typeof entry.sheet === "string" ? entry.sheet : "";
            const list = this._editableBySheet.get(key);
            if (list) list.push(box);
            else this._editableBySheet.set(key, [box]);
        }
    }

    /**
     * Parse "A1", "A1:B5", "$A$1:$B$5" into 0-based row/col bounding box.
     * Returns null on garbage input.
     */
    private _parseRange(ref: string): RangeBox | null {
        const cleaned = ref.replace(/\$/g, "").toUpperCase().trim();
        const parts = cleaned.split(":");
        if (parts.length === 0 || parts.length > 2) return null;
        const a = this._parseCellRef(parts[0]);
        if (!a) return null;
        const b = parts.length === 2 ? this._parseCellRef(parts[1]) : a;
        if (!b) return null;
        return {
            r1: Math.min(a.r, b.r),
            c1: Math.min(a.c, b.c),
            r2: Math.max(a.r, b.r),
            c2: Math.max(a.c, b.c),
        };
    }

    /**
     * Replace the shared _hostValues map from the latest HostValues prop.
     * Returns true iff the visible-to-formulas content actually changed (used
     * by updateView to decide whether to force a recompute).
     */
    private _applyHostValues(raw: unknown): boolean {
        const incoming: Record<string, unknown> =
            raw && typeof raw === "object" && !Array.isArray(raw)
                ? (raw as Record<string, unknown>)
                : {};
        const incomingKeys = Object.keys(incoming);

        let changed = incomingKeys.length !== _hostValues.size;
        if (!changed) {
            for (const k of incomingKeys) {
                if (!_hostValues.has(k) || !Object.is(_hostValues.get(k), incoming[k])) {
                    changed = true;
                    break;
                }
            }
        }
        if (!changed) return false;

        _hostValues.clear();
        for (const k of incomingKeys) _hostValues.set(k, incoming[k]);
        return true;
    }

    private _parseCellRef(ref: string): { r: number; c: number } | null {
        const m = /^([A-Z]+)([0-9]+)$/.exec(ref);
        if (!m) return null;
        let col = 0;
        for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
        const row = parseInt(m[2], 10);
        if (!row) return null;
        return { r: row - 1, c: col - 1 };
    }

    private _handleChange(d: Sheet[]): void {
        // eslint-disable-next-line no-console
        console.log("[FS] onChange from Workbook", { suppressed: this._suppressEmit, sheets: d.length });
        if (this._suppressEmit) return;
        if (this._saveTimer !== undefined) window.clearTimeout(this._saveTimer);
        this._saveTimer = window.setTimeout(() => {
            this._saveTimer = undefined;
            this._emit(d);
        }, SAVE_DEBOUNCE_MS);
    }

    private _emit(d: Sheet[]): void {
        // FortuneSheet's onChange hands us sheets with `data` populated
        // (a rows×cols dense matrix). Emit them as `celldata` (sparse) so
        // the JSON stays compact in Power Apps state AND round-trips back
        // through `_toSheets` cleanly — see _toSheets for why a sheet with
        // `data` but no `celldata` blanks the workbook on remount.
        const projected = this._projectForEmit(d);
        let json: string;
        try {
            json = JSON.stringify(projected);
        } catch (err) {
            console.error("[FortuneSpreadsheet] serialize failed", err);
            return;
        }
        if (json === this._lastEmitted) return;
        const norm = this._canonicalize(projected);
        // If the engine produced the same workbook (modulo key order) as the
        // last input we accepted from Power Apps, swallow — that's the
        // initial-load echo path.
        if (norm && norm === this._lastAppliedNorm) {
            this._lastEmitted = json;
            this._lastEmittedNorm = norm;
            this._rememberEmit(norm);
            return;
        }
        this._lastEmitted = json;
        this._lastEmittedNorm = norm;
        // The engine state has now diverged from whatever the maker last
        // pushed in via WorkbookData. Update _lastAppliedNorm to match the
        // emitted state — otherwise a maker who programmatically resets
        // WorkbookData back to the original value gets silently ignored
        // (it would match the stale _lastAppliedNorm and look like an echo).
        this._lastAppliedNorm = norm;
        this._lastApplied = json;
        this._rememberEmit(norm);
        // eslint-disable-next-line no-console
        console.log("[FS] notifyOutputChanged", { jsonLen: json.length });
        this._notifyOutputChanged();
    }

    /** Convert engine-internal `data` matrices to sparse `celldata` for
     * emission. Idempotent: sheets that already have `celldata` and no
     * `data` pass through. */
    private _projectForEmit(d: Sheet[]): Sheet[] {
        return d.map((s) => {
            if (!s || typeof s !== "object") return s;
            // If celldata is already populated and data is absent, no-op.
            if (Array.isArray(s.celldata) && !Array.isArray(s.data)) return s;
            const out: Sheet = { ...s };
            if (Array.isArray(s.data) && s.data.length > 0) {
                out.celldata = this._dataToCelldata(s.data);
            } else if (out.celldata == null) {
                out.celldata = [];
            }
            delete out.data;
            return out;
        });
    }

    private _rememberEmit(norm: string): void {
        if (!norm) return;
        const i = this._recentEmitNorms.indexOf(norm);
        if (i !== -1) this._recentEmitNorms.splice(i, 1);
        this._recentEmitNorms.push(norm);
        if (this._recentEmitNorms.length > FortuneSpreadsheet.RECENT_EMIT_CAPACITY) {
            this._recentEmitNorms.shift();
        }
    }

    private _normalizeWorkbookInput(raw: unknown): {
        canonical: string;
        parsed: Sheet[] | null;
    } {
        if (raw === null || raw === undefined) return { canonical: "", parsed: null };

        // Test harnesses occasionally hand the control a parsed array directly
        // instead of a JSON string.
        if (Array.isArray(raw)) {
            const canonical = JSON.stringify(raw);
            return { canonical, parsed: raw as Sheet[] };
        }
        if (typeof raw === "object") return { canonical: "", parsed: null };

        const trimmed = String(raw).trim();
        if (!trimmed) return { canonical: "", parsed: null };
        try {
            const obj = JSON.parse(trimmed);
            if (Array.isArray(obj)) {
                return { canonical: trimmed, parsed: obj as Sheet[] };
            }
        } catch {
            /* fall through */
        }
        return { canonical: trimmed, parsed: null };
    }

    private _toSheets(parsed: Sheet[] | null): Sheet[] {
        if (!parsed || parsed.length === 0) {
            return [this._defaultSheet()];
        }
        // Backfill required defaults on each sheet so FortuneSheet doesn't
        // render a 0×0 grid (causes "A1:NaN" in the cell-ref readout) when
        // makers pass a minimal `[{ "name": "X" }]` payload.
        return parsed.map((s, i) => {
            const out: Sheet = {
                row: 100,
                column: 26,
                status: i === 0 ? 1 : 0,
                config: {},
                ...s,
            };
            // FortuneSheet's initSheetData ALWAYS rebuilds `data` from
            // `celldata` on mount (see core/dist/index.js:initSheetData and
            // react/dist/index.js's local copy). If incoming JSON has only
            // `data` (typical when a previous emission round-tripped
            // through Power Apps) and we leave `celldata` undefined, the
            // engine treats it as empty and overwrites `data` with a
            // rows×cols matrix of nulls — the workbook renders blank.
            // Convert `data` → `celldata` here, then drop `data` so there's
            // a single source of truth the engine consumes correctly.
            if (out.celldata == null && Array.isArray(out.data) && out.data.length > 0) {
                out.celldata = this._dataToCelldata(out.data);
            } else if (out.celldata == null) {
                out.celldata = [];
            }
            delete out.data;
            return out;
        });
    }

    /** Sparse projection of a dense cell matrix. Mirrors fortune-sheet's
     * own `dataToCelldata` helper — kept local to avoid depending on a
     * private export. */
    private _dataToCelldata(data: (Cell | null)[][]): CellWithRowAndCol[] {
        const out: CellWithRowAndCol[] = [];
        for (let r = 0; r < data.length; r += 1) {
            const row = data[r];
            if (!Array.isArray(row)) continue;
            for (let c = 0; c < row.length; c += 1) {
                const v = row[c];
                if (v != null) out.push({ r, c, v });
            }
        }
        return out;
    }

    private _defaultSheet(): Sheet {
        return {
            name: "Sheet1",
            id: "sheet-1",
            row: 100,
            column: 26,
            order: 0,
            status: 1,
            celldata: [],
            config: {},
        } as Sheet;
    }

    private _applySize(context: ComponentFramework.Context<IInputs>): void {
        // Studio supplies allocated pixel dimensions via mode. Player and
        // standalone harness report -1 and expect the control to fill its
        // host slot — clear the inline overrides and let the
        // .fortune-pcf-host class do the work (100% + min-height: 400px).
        //
        // CRITICAL: when we DO have an allocated height, also pin
        // `min-height` and `max-height` inline. The CSS fallback declares
        // `min-height: 400px`, which silently overrides smaller allocated
        // heights and causes the control to bleed below the slot into
        // adjacent Power Apps controls. Setting both bounds inline locks
        // the host to exactly the allocated pixels.
        const w = context.mode?.allocatedWidth;
        const h = context.mode?.allocatedHeight;
        const s = this._container.style;
        if (typeof w === "number" && w > 0) {
            s.width = `${w}px`;
            s.minWidth = `${w}px`;
            s.maxWidth = `${w}px`;
        } else {
            s.width = "";
            s.minWidth = "";
            s.maxWidth = "";
        }
        if (typeof h === "number" && h > 0) {
            s.height = `${h}px`;
            s.minHeight = `${h}px`;
            s.maxHeight = `${h}px`;
        } else {
            s.height = "";
            s.minHeight = "";
            s.maxHeight = "";
        }
    }

    private _renderInitError(err: unknown): void {
        console.error("[FortuneSpreadsheet] init failed", err);
        const msg = err instanceof Error ? err.message : String(err);
        this._container.innerHTML = "";
        const banner = document.createElement("div");
        banner.style.padding = "12px";
        banner.style.color = "#b91c1c";
        banner.style.fontFamily = "monospace";
        banner.style.whiteSpace = "pre-wrap";
        banner.style.background = "#fef2f2";
        banner.style.border = "1px solid #fecaca";
        banner.textContent = `FortuneSpreadsheet failed to initialise:\n${msg}`;
        this._container.appendChild(banner);
    }
}
