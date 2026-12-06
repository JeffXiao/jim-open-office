/**
 * Live column resize: make dragging a column border resize the column
 * smoothly, the way Google Sheets does, instead of Univer's stock
 * behaviour of showing only a thin guide line while you drag and then
 * jumping the whole grid to the new width when you let go.
 *
 * WHY Univer jumps: its HeaderResizeRenderController (sheets-ui 1.5.2)
 * only moves a helper line during the drag and applies the width once,
 * on pointer-up, via DeltaColumnWidthCommand. Nothing in Open Sheet
 * changes that — the jump is Univer's built-in interaction, not a bug
 * in our code. So this module adds a live layer on top of it:
 *
 *   - While a border drag is in progress (detected by the helper line
 *     shape Univer adds to the scene, key
 *     `__SpreadsheetHeaderResizeControllerShapeHelper__`), every pointer
 *     move applies the new width straight away through
 *     SetWorksheetColWidthMutation. A mutation on its own writes no undo
 *     entry, so a whole drag costs no undo steps while it is happening.
 *   - On release Univer still fires its own DeltaColumnWidthCommand
 *     with the full mouse delta. If the width were already at the final
 *     value that command would add the delta a second time (the column
 *     would end up twice as wide as the drag). To stop that, a
 *     beforeCommandExecuted listener puts the affected columns back to
 *     their drag-start widths just before that command's handler reads
 *     them — so the command lands on the raw dragged width and records
 *     exactly one undo entry (start -> raw), the same entry it would
 *     have recorded without the live layer. An onCommandExecuted
 *     listener then corrects the width to the clamped live width
 *     (floor / snap-to-zero) when the two differ, as a direct
 *     mutation with no extra undo entry — so Undo still restores the
 *     start width, and the sheet only ever renders the clamped width.
 *
 * The live width has a floor and a snap, so a column cannot collapse
 * by accident: an ordinary drag stops at MIN_LIVE_COL_WIDTH (12px)
 * instead of shrinking to a sliver, and the column only hides (0)
 * when the border is dragged to or past the column's left edge
 * (COLLAPSE_SNAP_PX = 0) — the two columns only "flip" together when
 * the dragging column is essentially touching the next one. The release
 * correction above applies the same clamp, so the width cannot jump
 * past the floor or the snap when the pointer is released. (Redo
 * replays the raw width, not the clamped one, so after Undo + Redo a
 * floored column can sit a few px off the clamped width — a minor
 * imperfection accepted to keep Undo exact.)
 *
 * The live width is throttled to one mutation per animation frame, and
 * a drag only counts once the pointer moved at least MIN_DRAG_OFFSET
 * scene units — the same threshold Univer uses (MINIMAL_OFFSET = 2) —
 * so a sub-threshold wiggle changes nothing and records no undo.
 *
 * Scope: columns only. Row borders use the same Univer mechanism
 * (DeltaRowHeightCommand + a horizontal helper line) and would need the
 * same treatment on the vertical axis; that is a follow-up, not part of
 * this change.
 */
import type { Univer } from '@univerjs/core';
import { ICommandService, IUniverInstanceService, RANGE_TYPE } from '@univerjs/core';
import { IRenderManagerService } from '@univerjs/engine-render';
import type { Scene, SpreadsheetSkeleton } from '@univerjs/engine-render';
import {
    DeltaColumnWidthCommand,
    SetWorksheetColWidthMutation,
    SheetsSelectionsService,
    getSheetCommandTarget,
} from '@univerjs/sheets';
import { SheetSkeletonManagerService, getTransformCoord } from '@univerjs/sheets-ui';

/**
 * Key of the guide-line shape Univer adds to the scene while a column
 * border is being dragged (HEADER_RESIZE_CONTROLLER_SHAPE_HELPER in
 * sheets-ui 1.5.2). Its presence is the signal that a resize drag is
 * in progress — cheaper and more reliable than re-implementing
 * Univer's border hover detection.
 */
const RESIZE_HELPER_KEY = '__SpreadsheetHeaderResizeControllerShapeHelper__';

/**
 * Univer only treats a border drag as a resize once the pointer moved
 * this far (MINIMAL_OFFSET in sheets-ui 1.5.2, in scene units). The
 * live layer uses the same threshold so a tiny wiggle neither resizes
 * nor records an undo step.
 */
const MIN_DRAG_OFFSET = 2;

/**
 * Widest a column may become from a live drag. Univer's auto-fit caps
 * at the same order of magnitude; a drag cannot reach it from a normal
 * viewport anyway, but the clamp keeps a stray pointer event from
 * producing an absurd width that the mutation would otherwise accept
 * (it only rejects negative or non-finite values).
 */
const MAX_LIVE_COL_WIDTH = 2000;

/**
 * Narrowest a column may become from an ordinary live drag. Without a
 * floor, a normal drag to make a column a bit narrower can easily wipe
 * it out (an 88px column is gone after an 88px drag), and two columns
 * end up looking like one. The floor makes the column resist
 * collapsing: it stops here instead of shrinking to a sliver.
 */
const MIN_LIVE_COL_WIDTH = 12;

/**
 * How close to zero (in scene units) the dragged width must get
 * before the column actually collapses to hidden. Zero means the
 * border has to be dragged to or past the column's left edge — i.e.
 * the dragging column is essentially touching the next column — before
 * the two "flip" together. A drag that stops short of the edge snaps
 * back to the floor above instead of hiding the column. (An earlier
 * 4px snap still let a column collapse too easily in a dense sheet
 * with narrow columns: the 8px of drag from the 12px floor to the
 * 4px snap was easy to blow through in one fast drag, as Jeff showed
 * in a video of the Portfolio Optimization sheet where a ~40px
 * column collapsed after pausing at the floor.)
 */
const COLLAPSE_SNAP_PX = 0;

/** A selection as the live layer reads it (column ranges only matter). */
export type ResizeSelection = {
    rangeType: RANGE_TYPE;
    startColumn: number;
    endColumn: number;
};

/**
 * Clamp a live-dragged column width to the range Univer accepts, with
 * a floor that resists accidental collapse and a snap that hides the
 * column only when it is deliberately dragged to (nearly) zero.
 *
 *   - Non-finite input (a bad pointer event) becomes 0 rather than
 *     propagating a NaN into the column manager.
 *   - A width at or below COLLAPSE_SNAP_PX (0) means the border was
 *     dragged to or past the column's left edge, so the column hides
 *     (0). This is the only way a drag collapses a column — the
 *     "flip" into the next column — and it takes the full width of
 *     the column to get there.
 *   - Any other width below the floor stops at MIN_LIVE_COL_WIDTH
 *     instead of shrinking to a sliver: an ordinary drag cannot wipe
 *     a column out, so two columns stop looking like one by accident.
 *   - Above the floor the width is used as-is, capped at the max.
 */
export function clampLiveColumnWidth(width: number): number {
    if (!Number.isFinite(width)) return 0;
    if (width <= COLLAPSE_SNAP_PX) return 0;
    return Math.max(MIN_LIVE_COL_WIDTH, Math.min(MAX_LIVE_COL_WIDTH, width));
}

/**
 * The width a column should have when its border has been dragged by
 * `deltaSceneX` scene units from its start position. The delta is in
 * scene units (already divided by the zoom), so a drag tracks the
 * pointer 1:1 at any zoom level.
 */
export function liveColumnWidth(startWidth: number, deltaSceneX: number): number {
    return clampLiveColumnWidth(startWidth + deltaSceneX);
}

/**
 * Find the column whose right border sits nearest to `sceneX`.
 * `borderSceneX[i]` is the scene x of the right edge of column i
 * (skeleton.getOffsetByColumn(i)). At the first pointer move of a drag
 * the helper line is still within a few units of the border it started
 * on, so the nearest border is the anchor column.
 */
export function findAnchorColumn(borderSceneX: number[], sceneX: number): number {
    let best = 0;
    let bestDistance = Number.POSITIVE_INFINITY;
    for (let i = 0; i < borderSceneX.length; i++) {
        const distance = Math.abs(borderSceneX[i] - sceneX);
        if (distance < bestDistance) {
            bestDistance = distance;
            best = i;
        }
    }
    return best;
}

/**
 * Which columns a border drag resizes, mirroring
 * DeltaColumnWidthCommand's rangeType logic exactly:
 * - the whole sheet is selected -> every column;
 * - the anchor sits inside a selected column range -> every column in
 *   the selected column ranges;
 * - otherwise -> just the anchor column.
 */
export function resolveResizeColumns(
    anchorCol: number,
    selections: ResizeSelection[],
    columnCount: number,
): number[] {
    const isAllSheet =
        selections.length === 1 && selections[0].rangeType === RANGE_TYPE.ALL;
    if (isAllSheet) {
        return Array.from({ length: columnCount }, (_, i) => i);
    }
    const columnSelections = selections.filter(
        (selection) => selection.rangeType === RANGE_TYPE.COLUMN,
    );
    const anchorInSelection = columnSelections.some(
        (selection) => selection.startColumn <= anchorCol && anchorCol <= selection.endColumn,
    );
    if (anchorInSelection) {
        const columns = new Set<number>();
        for (const selection of columnSelections) {
            for (let c = selection.startColumn; c <= selection.endColumn; c++) {
                columns.add(c);
            }
        }
        return [...columns].sort((a, b) => a - b);
    }
    return [anchorCol];
}

/** State held for the one drag currently in progress, if any. */
type ActiveDrag = {
    unitId: string;
    subUnitId: string;
    /** Columns being resized (anchor, or the selection it sits in). */
    columns: number[];
    /** Width of each resized column when the drag started. */
    startWidths: Map<number, number>;
    /** Scene x of the dragged border when the drag started. */
    startBorderSceneX: number;
    /** Scene x of the pointer on the last move (for the final delta). */
    lastMouseSceneX: number;
    /** The width most recently written live (null until the first one). */
    lastAppliedWidth: number | null;
    /** Number of rows in the sheet, for the mutation ranges. */
    rowCount: number;
};

/** The current sheet's scene and skeleton, resolved fresh per event. */
type ResolvedScene = {
    scene: Scene;
    skeleton: SpreadsheetSkeleton;
    unitId: string;
    subUnitId: string;
};

/**
 * Live column resize. One instance per Univer app; attach it once after
 * Univer boots and dispose it when the app goes away. It adds no UI of
 * its own — it only makes Univer's existing border drag resize live.
 */
export class LiveColumnResize {
    readonly #univer: Univer;
    readonly #container: HTMLElement;
    #disposed = false;
    #active: ActiveDrag | null = null;
    /**
     * The clamped width a just-finished drag should end at, waiting
     * for Univer's release command to finish so the correction can be
     * applied after it (see #onCommandExecuted). Null when no drag is
     * awaiting correction.
     */
    #pendingCorrection: {
        unitId: string;
        subUnitId: string;
        columns: number[];
        rowCount: number;
        clampedWidth: number;
        rawWidth: number;
    } | null = null;
    /** Latest target width waiting for the next animation frame, if any. */
    #pendingWidth: number | null = null;
    #rafId = 0;
    #detach: Array<() => void> = [];

    constructor(univer: Univer, container: HTMLElement) {
        this.#univer = univer;
        this.#container = container;
    }

    /** Start listening. Safe to call once; a second call is a no-op. */
    attach(): void {
        if (this.#detach.length > 0) return;
        const injector = this.#univer.__getInjector();
        const commandService = injector.get(ICommandService);
        // The reset that keeps Univer's release command honest (see the
        // header comment). It fires for every command, so it checks the
        // id and that a live drag is actually in progress first.
        const beforeCommand = commandService.beforeCommandExecuted((commandInfo) => {
            this.#onBeforeCommand(commandInfo);
        });
        this.#detach.push(() => beforeCommand.dispose());
        // The correction that applies the floor / snap after the release
        // command (see the header comment). It fires after the command's
        // handler has run, so the width it writes is the final one.
        const afterCommand = commandService.onCommandExecuted((commandInfo) => {
            this.#onCommandExecuted(commandInfo);
        });
        this.#detach.push(() => afterCommand.dispose());

        // Pointer tracking lives on the DOM, not on a scene object, so a
        // workbook replacement (Reset / Open) cannot leave us subscribed
        // to a disposed scene — the current scene and skeleton are
        // resolved fresh on every move.
        const onMove = (evt: PointerEvent) => this.#onPointerMove(evt);
        const onUp = (evt: PointerEvent) => this.#onPointerUp(evt);
        this.#container.addEventListener('pointermove', onMove);
        window.addEventListener('pointerup', onUp, true);
        window.addEventListener('pointercancel', onUp, true);
        this.#detach.push(() => {
            this.#container.removeEventListener('pointermove', onMove);
            window.removeEventListener('pointerup', onUp, true);
            window.removeEventListener('pointercancel', onUp, true);
        });
    }

    dispose(): void {
        if (this.#disposed) return;
        this.#disposed = true;
        for (const detach of this.#detach) detach();
        this.#detach = [];
        if (this.#rafId !== 0) {
            cancelAnimationFrame(this.#rafId);
            this.#rafId = 0;
        }
        this.#active = null;
        this.#pendingCorrection = null;
        this.#pendingWidth = null;
    }

    /**
     * Resolve the current sheet's scene and skeleton. Returns null when
     * there is no workbook yet (or the render unit is not ready), in
     * which case a move is simply ignored.
     */
    #resolveScene(): ResolvedScene | null {
        const injector = this.#univer.__getInjector();
        const target = getSheetCommandTarget(injector.get(IUniverInstanceService));
        if (target == null) return null;
        const { unitId, subUnitId } = target;
        const renderUnit = injector.get(IRenderManagerService).getRenderUnitById(unitId);
        if (renderUnit == null) return null;
        const scene = renderUnit.scene;
        // SheetSkeletonManagerService is registered in the render unit's
        // own (child) injector, not the root injector — asking the root
        // injector for it throws a DI error ("Expect 1 dependency
        // item"). The render unit's injector is where this sheet's
        // skeleton lives, so resolve it there via the render unit's
        // `with` accessor (it returns the service directly, typed).
        const skeleton = renderUnit
            .with(SheetSkeletonManagerService)
            .getCurrentSkeleton();
        if (scene == null || skeleton == null) return null;
        return { scene, skeleton, unitId, subUnitId };
    }

    #onPointerMove(evt: PointerEvent): void {
        if (this.#disposed) return;
        // Only pointer moves over a sheet canvas can be a border drag.
        // (The container also holds scrollbars and overlays; their
        // offsetX/offsetY are relative to the wrong element and would
        // corrupt the scene coordinate.)
        if (!(evt.target instanceof HTMLCanvasElement)) return;
        const resolved = this.#resolveScene();
        if (resolved == null) return;
        const { scene, skeleton } = resolved;
        // A resize drag is in progress exactly when Univer's helper line
        // is in the scene. When it is absent this is an ordinary move
        // (hover, cell drag, column move) and there is nothing to do.
        // The same helper key is used for row drags, so only proceed
        // when the line is vertical (tall and thin) — a row drag's line
        // is horizontal (wide and thin) and belongs to Univer alone.
        const helper = scene.getObject(RESIZE_HELPER_KEY);
        if (helper == null || helper.width >= helper.height) {
            // No column drag in progress. If a drag ended without its
            // release command firing (a sub-threshold wiggle, or a
            // missed pointer-up), drop the stale state here so the next
            // drag starts clean instead of inheriting it.
            if (this.#active != null) {
                this.#active = null;
                this.#pendingWidth = null;
            }
            return;
        }
        const { x: mouseSceneX } = getTransformCoord(evt.offsetX, evt.offsetY, scene, skeleton);
        if (this.#active == null) {
            this.#active = this.#beginDrag(resolved, mouseSceneX);
            if (this.#active == null) return;
        }
        const active = this.#active;
        active.lastMouseSceneX = mouseSceneX;
        const startWidth = active.startWidths.get(active.columns[0]) ?? 0;
        const delta = mouseSceneX - active.startBorderSceneX;
        // Below Univer's minimal offset the drag does not count yet, so
        // write nothing — a wiggle must not change a width or cost an
        // undo step.
        if (Math.abs(delta) < MIN_DRAG_OFFSET) return;
        const width = liveColumnWidth(startWidth, delta);
        if (width === active.lastAppliedWidth) return;
        // One mutation per animation frame: pointer moves can arrive
        // faster than the sheet can re-render, and only the latest
        // width matters.
        this.#pendingWidth = width;
        if (this.#rafId === 0) {
            this.#rafId = requestAnimationFrame(() => {
                this.#rafId = 0;
                const pending = this.#pendingWidth;
                this.#pendingWidth = null;
                if (pending == null || this.#active == null || this.#disposed) return;
                this.#applyLiveWidth(this.#active, pending);
            });
        }
    }

    /**
     * First move of a drag: work out which column(s) are being resized
     * and remember their start widths and the border's start position.
     * Returns null when the drag cannot be resolved (no skeleton data),
     * in which case the drag simply falls back to Univer's stock
     * guide-line behaviour.
     */
    #beginDrag(resolved: ResolvedScene, mouseSceneX: number): ActiveDrag | null {
        const { skeleton, unitId, subUnitId } = resolved;
        const columnCount = skeleton.worksheet.getColumnCount();
        if (columnCount <= 0) return null;
        // Border scene-x for every column, so the anchor is the border
        // nearest the pointer. At the first move the helper is still
        // within a few units of the border it started on.
        const borders: number[] = [];
        for (let c = 0; c < columnCount; c++) {
            borders.push(skeleton.getOffsetByColumn(c));
        }
        const anchorCol = findAnchorColumn(borders, mouseSceneX);
        const injector = this.#univer.__getInjector();
        const selections = injector
            .get(SheetsSelectionsService)
            .getCurrentSelections()
            .map((selection) => ({
                // rangeType is optional in the selection type; a
                // selection without one behaves as a plain cell range.
                rangeType: selection.range.rangeType ?? RANGE_TYPE.NORMAL,
                startColumn: selection.range.startColumn,
                endColumn: selection.range.endColumn,
            }));
        const columns = resolveResizeColumns(anchorCol, selections, columnCount);
        const startWidths = new Map<number, number>();
        for (const column of columns) {
            startWidths.set(column, skeleton.worksheet.getColumnWidth(column));
        }
        return {
            unitId,
            subUnitId,
            columns,
            startWidths,
            startBorderSceneX: skeleton.getOffsetByColumn(anchorCol),
            lastMouseSceneX: mouseSceneX,
            lastAppliedWidth: null,
            rowCount: skeleton.worksheet.getRowCount(),
        };
    }

    /** Write `width` to every resized column, with no undo entry. */
    #applyLiveWidth(active: ActiveDrag, width: number): void {
        const injector = this.#univer.__getInjector();
        const commandService = injector.get(ICommandService);
        const ranges = active.columns.map((column) => ({
            startRow: 0,
            endRow: Math.max(0, active.rowCount - 1),
            startColumn: column,
            endColumn: column,
        }));
        const ok = commandService.syncExecuteCommand(SetWorksheetColWidthMutation.id, {
            unitId: active.unitId,
            subUnitId: active.subUnitId,
            colWidth: width,
            ranges,
        });
        if (ok) {
            active.lastAppliedWidth = width;
        }
    }

    #onPointerUp(evt: PointerEvent): void {
        if (this.#disposed || this.#active == null) return;
        void evt;
        const active = this.#active;
        // The drag is over. Univer's release command is about to fire
        // (its own pointer-up handler runs around now) exactly when the
        // drag passed the minimal offset — the beforeCommand listener
        // below consumes the active drag then. If the drag never passed
        // the offset no command will fire, so drop the stale state here
        // instead of leaving it for the next drag to inherit.
        const finalDelta = active.lastMouseSceneX - active.startBorderSceneX;
        if (Math.abs(finalDelta) < MIN_DRAG_OFFSET) {
            this.#active = null;
        }
        if (this.#rafId !== 0) {
            cancelAnimationFrame(this.#rafId);
            this.#rafId = 0;
        }
        this.#pendingWidth = null;
    }

    /**
     * Runs just before any command executes. When Univer's release
     * command fires for a live drag, put the resized columns back to
     * their drag-start widths first: the command then computes
     * destWidth = startWidth + delta (the raw dragged width) and
     * records one undo entry, start -> raw. Without this the command
     * would read the already-live width and add the delta a second
     * time. The clamped live width is remembered in #pendingCorrection
     * so #onCommandExecuted can correct the width to it after the
     * command, when the two differ. The two width writes happen
     * synchronously inside the same task, so the sheet only ever
     * renders the final width.
     */
    #onBeforeCommand(commandInfo: {
        id: string;
        params?: { anchorCol?: number; deltaX?: number };
    }): void {
        if (this.#disposed || this.#active == null) return;
        if (commandInfo.id !== DeltaColumnWidthCommand.id) return;
        const active = this.#active;
        this.#active = null;
        const injector = this.#univer.__getInjector();
        const commandService = injector.get(ICommandService);
        const ranges = active.columns.map((column) => ({
            startRow: 0,
            endRow: Math.max(0, active.rowCount - 1),
            startColumn: column,
            endColumn: column,
        }));
        // The command's own delta (scene units, same units the live
        // width was computed from) and anchor column. Fall back to the
        // drag's own bookkeeping when a param is missing, so a
        // malformed command still resets to the start width.
        const params = commandInfo.params ?? {};
        const deltaX =
            typeof params.deltaX === 'number' && Number.isFinite(params.deltaX)
                ? params.deltaX
                : active.lastMouseSceneX - active.startBorderSceneX;
        const anchorCol =
            typeof params.anchorCol === 'number'
                ? params.anchorCol
                : active.columns[0];
        const startWidth =
            active.startWidths.get(anchorCol) ??
            active.startWidths.get(active.columns[0]) ??
            0;
        // The raw width the command is about to set. The correction
        // target is the live width the user actually saw during the
        // drag (the last width the live layer wrote), NOT a re-clamp
        // of the command's delta: the command's deltaX runs ~2px off
        // the live delta (its start point is captured a little
        // differently), and near the floor/snap boundary that is
        // enough to flip the decision — a drag that stopped at the
        // 12px floor would collapse to 0 on release. The live width
        // is already clamped, so it is the authoritative target.
        // Fall back to clamping the command's raw width only when the
        // live layer never wrote a width (no live drag to correct
        // to).
        const rawWidth = startWidth + deltaX;
        const clampedWidth =
            active.lastAppliedWidth ?? clampLiveColumnWidth(rawWidth);
        this.#pendingCorrection = {
            unitId: active.unitId,
            subUnitId: active.subUnitId,
            columns: active.columns,
            rowCount: active.rowCount,
            clampedWidth,
            rawWidth,
        };
        // One mutation per column would also work; a single mutation
        // with a per-column width map restores them all at once.
        const colWidth: Record<number, number> = {};
        for (const column of active.columns) {
            colWidth[column] = active.startWidths.get(column) ?? 0;
        }
        commandService.syncExecuteCommand(SetWorksheetColWidthMutation.id, {
            unitId: active.unitId,
            subUnitId: active.subUnitId,
            colWidth,
            ranges,
        });
    }

    /**
     * Runs just after any command executes. When Univer's release
     * command for a live drag has finished, correct the width to the
     * clamped live width when it differs from the raw width the
     * command set. This is a direct mutation, so it writes no extra
     * undo entry — the single entry the command recorded (start ->
     * raw) stays the only one, and Undo restores the start width.
     * It runs synchronously after the command's handler (the command
     * service awaits the handler first), inside the same task, so the
     * sheet never renders the unclamped width.
     */
    #onCommandExecuted(commandInfo: { id: string }): void {
        if (this.#disposed || this.#pendingCorrection == null) return;
        if (commandInfo.id !== DeltaColumnWidthCommand.id) return;
        const correction = this.#pendingCorrection;
        this.#pendingCorrection = null;
        // Nothing to correct when the drag was not clamped: the
        // command already landed on the width the user saw.
        if (correction.clampedWidth === correction.rawWidth) return;
        const injector = this.#univer.__getInjector();
        const commandService = injector.get(ICommandService);
        const ranges = correction.columns.map((column) => ({
            startRow: 0,
            endRow: Math.max(0, correction.rowCount - 1),
            startColumn: column,
            endColumn: column,
        }));
        commandService.syncExecuteCommand(SetWorksheetColWidthMutation.id, {
            unitId: correction.unitId,
            subUnitId: correction.subUnitId,
            colWidth: correction.clampedWidth,
            ranges,
        });
    }
}

/**
 * Create and attach a live column resize for an app. Returns null when
 * the Univer container element is missing (nothing to attach to).
 */
export function createLiveColumnResize(univer: Univer, containerId: string): LiveColumnResize | null {
    const container = document.getElementById(containerId);
    if (container == null) return null;
    const live = new LiveColumnResize(univer, container);
    live.attach();
    return live;
}
