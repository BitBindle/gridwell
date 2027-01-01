import { getCellNameFromCoords } from '../utils/helpers.js';
import { getColumnNameFromId, movedIndex } from '../utils/internalHelpers.js';
import libraryBase from '../utils/libraryBase.js';
import { clippedWidth, isRendered } from '../utils/position.js';
import { toGrid, toScreen } from '../utils/zoom.js';
import type { WorksheetState, Worksheet, SelectedWorksheet } from '../types/internal';

/** The column and the row of a corner of the selection, then of the other corner: [x1, y1, x2, y2]. */
type Range = [number, number, number, number];

/**
 * The focus is on no element, for example after the focused element was removed
 */
function isFocusLost() {
    const active = document.activeElement;

    return !active || active === document.body;
}

/** The position nearest to `from` that shows, of `count` positions, or null. */
function nearest(from: number, count: number, shows: (index: number) => boolean) {
    for (let distance = 0; distance <= Math.max(from, count); distance++) {
        for (const index of [from - distance, from + distance]) {
            if (index >= 0 && index < count && shows(index)) {
                return index;
            }
        }
    }
    return null;
}

/** The corner of the selection that moves: 0 for the cell in selection.range[0] and [1], 1 for the cell in [2] and [3]. */
type Corner = 0 | 1;

/** 0 moves to the last visible cell in that direction (with Ctrl), 1 moves to the next visible cell. */
type Step = 0 | 1;

/**
 * Whether the worksheet has a selection
 */
function hasSelection(worksheet: Worksheet): worksheet is SelectedWorksheet {
    return worksheet.selection.range ? true : false;
}

/**
 * The bottom on the screen of a row of sticky cells, from its first cell that shows, or null when no cell shows, for
 * example when the header is hidden.
 */
function stickyBottom(row: HTMLElement) {
    for (const cell of row.children) {
        const rect = cell.getBoundingClientRect();
        if (rect.height > 0) {
            return rect.bottom;
        }
    }
    return null;
}

/**
 * The selection of a worksheet: the selected range, the highlighted cells, the cells that a drag of the corner fills,
 * and the cell that has the keyboard focus. It selects cells and updates their classes, the ARIA attributes, the corner
 * and the toolbar, keeps the selected cell the tab stop of the grid, and tells which cells are selected.
 *
 * Each worksheet has one, as worksheet.selection. updateSelectionFromCoords, resetSelection, selectAll, getSelection,
 * getSelected, getSelectedColumns, getSelectedRows, getRange, isSelected, getHighlighted, up, down, left, right, first and last call it.
 */
export class Selection {
    readonly worksheet: Worksheet;

    /**
     * The selected range, or null when nothing is selected. The column [0] and row [1] of the cell where the selection
     * starts, and the column [2] and row [3] of the cell where it ends. The end can be left of or above the start.
     */
    range: Range | null = null;

    /** The selected range from left to right and top to bottom, or null before the first selection. */
    bounds: Range | null = null;

    /** The records of the selected cells. */
    private cells: WorksheetState['records'][number] = [];

    /** Whether the cells of a row came into `cells` after cells that belong after them. */
    private unordered = false;

    /** Whether the rows of the row source mode need all classes of the selection again, at the end of the task. */
    private repaint = false;

    /**
     * The elements that got a class of the selection: headers, rows and cells. A cell can have a class and not be in
     * highlighted, for example when its row is hidden or when a merged range now covers it.
     */
    private marked = new Set<HTMLElement>();

    /** The rows and columns of the selection with its merged ranges, also the hidden ones. Null in the row source mode. */
    private area: Range | null = null;

    /** Whether scheduleBorders put a placement in the queue. */
    private scheduled = false;

    /** The cells that a drag of the selection corner fills, while the drag goes on. */
    fill: HTMLTableCellElement[] = [];

    /** The cell that has the roving tabindex (the tab stop of the grid), or null before the grid has one. */
    activeCell: HTMLTableCellElement | null = null;

    /** Whether the keyboard focus is in the grid or in its editor. */
    focusInGrid = false;

    /** The column whose header a press selected first, or null. Another selection does not clear it: see columnAnchor. */
    column: number | null = null;

    /** The row whose number a press selected first, or null. Another selection does not clear it: see rowAnchor. */
    row: number | null = null;

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    /** The selected cells, column by column. In the row source mode, row by row. */
    get highlighted() {
        if (this.unordered) {
            this.unordered = false;
            const byRow = !!this.worksheet.rowSource;
            this.cells.sort((a, b) => (byRow ? a.y - b.y || a.x - b.x : a.x - b.x || a.y - b.y));
        }
        return this.cells;
    }

    set highlighted(cells) {
        this.cells = cells;
        this.unordered = false;
    }

    /** Add cells of one row to the selected cells. The order comes with the next read, so a loop of calls sorts once. */
    highlight(cells: WorksheetState['records'][number]) {
        const last = this.cells[this.cells.length - 1];
        if (last && cells.length && !(this.worksheet.rowSource && last.y < cells[0].y)) {
            this.unordered = true;
        }
        this.cells.push(...cells);
    }

    /** Remove the fill border from the cells that a drag of the corner was going to fill, and forget them. */
    clearFill() {
        // Remove current selection
        for (const cell of this.fill) {
            cell.classList.remove('selection');
            cell.classList.remove('selection-left');
            cell.classList.remove('selection-right');
            cell.classList.remove('selection-top');
            cell.classList.remove('selection-bottom');
        }

        this.fill = [];
    }

    updateCorner() {
        this.placeCorner();
        if (this.worksheet.corner) {
            this.worksheet.parent.toolbarManager.update(this.worksheet);
        }
    }

    /** Place the fill handle at the last selected cell that shows. */
    placeCorner() {
        const worksheet = this.worksheet;

        // A worksheet that loadWorksheet builds again has no corner until its table is created
        if (!worksheet.corner) {
            return;
        }

        // A hidden worksheet, for example in another tab, has no layout. Rows.observeHeader places the corner when it shows.
        if (!isRendered(worksheet.content)) {
            return;
        }

        // If any selected cells
        const last = this.lastShown();
        if (!last) {
            worksheet.corner.style.top = '-2000px';
            worksheet.corner.style.left = '-2000px';
        } else {
            const contentRect = worksheet.content.getBoundingClientRect();
            const x1 = contentRect.left;
            const y1 = contentRect.top;

            const lastRect = last.getBoundingClientRect();
            const x2 = lastRect.left;
            const y2 = lastRect.top;
            const w2 = lastRect.width;
            const h2 = lastRect.height;

            // Read the layout before the writes to the corner, so that the browser does not lay out the page twice
            const covered = worksheet.options.selectionCopy !== false && this.isCornerCovered(last, lastRect);

            // The corner is in the zoomed wrapper, so its place is in grid pixels
            const x = toGrid(worksheet, x2 - x1 + worksheet.content.scrollLeft + w2) - 4;
            const y = toGrid(worksheet, y2 - y1 + worksheet.content.scrollTop + h2) - 4;

            // Place the corner in the correct place
            worksheet.corner.style.top = `${y}px`;
            worksheet.corner.style.left = `${x}px`;

            this.showCorner(!covered);
        }
    }

    /** Check if the sticky cells at the top or at the left of the content cover the fill handle of the cell. */
    private isCornerCovered(cell: HTMLElement, rect: DOMRect) {
        // A merged range whose frozen columns are all hidden can be under the row numbers and the frozen columns as a whole
        const clipped = toScreen(this.worksheet, clippedWidth(cell));
        if (clipped && rect.width - clipped < 1) {
            return true;
        }
        return this.isCornerUnderColumns(cell, rect.right) || this.isCornerUnderHeader(cell, rect.bottom);
    }

    /**
     * Check if the row numbers, or the frozen columns next to them, cover the fill handle at the right of the cell. `right`
     * is the right of the cell on the screen. A cell of a frozen column is not under them.
     */
    private isCornerUnderColumns(cell: HTMLElement, right: number) {
        const worksheet = this.worksheet;

        const freezeColumns = worksheet.options.freezeColumns || 0;
        if (parseInt(cell.getAttribute('data-x')!) < freezeColumns) {
            return false;
        }
        const index = cell.parentElement!.firstElementChild!.getBoundingClientRect();
        // The row numbers can be hidden
        if (!index.width && !freezeColumns) {
            return false;
        }
        const left = index.width ? index.right : worksheet.content.getBoundingClientRect().left;
        // The frozen columns stay for a scroll of the content only. For a scroll of the page, only the row numbers stay.
        const frozen = worksheet.content.scrollLeft > 0 ? toScreen(worksheet, worksheet.columns.getFreezeWidth()) : 0;
        return right < left + frozen;
    }

    /**
     * Check if the sticky header rows, or the frozen rows, cover the fill handle at the bottom of the cell. `bottom` is the
     * bottom of the cell on the screen. The cells of these rows are sticky, so their place on the screen tells where they
     * stop, for a scroll of the content and for a scroll of the page. A cell of a frozen row is not under the frozen rows.
     */
    private isCornerUnderHeader(cell: HTMLElement, bottom: number) {
        const worksheet = this.worksheet;

        const header = worksheet.thead.lastElementChild as HTMLElement | null;
        let covered = header ? stickyBottom(header) : null;
        const frozen = worksheet.rowManager.getFreezeCount();
        if (frozen > 0 && parseInt(cell.getAttribute('data-y')!) >= frozen) {
            // The last frozen row that shows. A hidden row has no size on the screen.
            for (let y = frozen - 1; y >= 0; y--) {
                const row = worksheet.rows[y]?.element;
                const rowBottom = row ? stickyBottom(row) : null;
                if (rowBottom !== null) {
                    if (covered === null || rowBottom > covered) {
                        covered = rowBottom;
                    }
                    break;
                }
            }
        }
        // The fill handle starts 4 pixels above the bottom of the cell
        return covered !== null && bottom - toScreen(worksheet, 4) < covered;
    }

    /**
     * Show or hide the fill handle. A worksheet with selectionCopy false has no fill handle.
     */
    private showCorner(show: boolean) {
        const worksheet = this.worksheet;
        if (!show) {
            worksheet.corner.style.display = 'none';
        } else if (worksheet.options.selectionCopy !== false) {
            worksheet.corner.style.display = '';
        }
    }

    /**
     * Place the borders of the selection and the corner at the end of the current task, after hideRow or showRow. This reads
     * the layout, so a loop of calls needs one layout, not one for each call. With repaint, all rows of the row source mode
     * get the classes of the selection again.
     */
    scheduleBorders(repaint = false) {
        this.repaint = this.repaint || repaint;
        if (this.scheduled) {
            return;
        }
        this.scheduled = true;
        queueMicrotask(() => {
            this.scheduled = false;
            // The worksheet can be built again before the placement
            if (this.worksheet.selection === this) {
                this.placeBorders();
                this.placeCorner();
            }
        });
    }

    /** Move the top and the bottom border of the selection to its first and its last row that show. */
    private placeBorders() {
        const worksheet = this.worksheet;
        const { records, rows } = worksheet;
        if (worksheet.rowSource) {
            if (this.range) {
                const before = this.bounds?.join();
                const [x1, y1, x2, y2] = this.range.map(Number) as Range;
                this.bounds = this.sourceBounds(x1, y1, x2, y2);
                if (this.repaint || this.bounds.join() !== before) {
                    worksheet.rowSource.selectRows();
                    // selectRows gives the tab stop to the selected cell, which can be in a hidden row
                    this.updateTabStop();
                }
            }
            this.repaint = false;
            return;
        }
        const { area, bounds } = this;
        if (!area || !bounds) {
            return;
        }
        function shows(y: number) {
            return rows[y]?.element.style.display !== 'none';
        }
        let [, top, , bottom] = area;
        while (top < bottom && !shows(top)) {
            top++;
        }
        while (bottom > top && !shows(bottom)) {
            bottom--;
        }
        // When every selected row is hidden, the top and bottom are the selected rows, as in areaOf
        if (!shows(top)) {
            [, top, , bottom] = area;
        }
        const [left, oldTop, right, oldBottom] = bounds;
        const move = (border: string, from: number, to: number) => {
            for (const record of records[from]?.slice(left, right + 1) ?? []) {
                record.element.classList.remove(border);
            }
            for (const record of records[to]?.slice(left, right + 1) ?? []) {
                if (worksheet.headers[record.x].style.display !== 'none') {
                    this.mark(record.element, border);
                }
            }
        };
        if (top !== oldTop) {
            move('highlight-top', oldTop, top);
        }
        if (bottom !== oldBottom) {
            move('highlight-bottom', oldBottom, bottom);
        }
        this.bounds = [left, top, right, bottom];
    }

    /**
     * Give rows that show again the selection, after showRow. The selected range stays, and no event occurs. Only these rows
     * change, so a loop of showRow calls stays fast with a large selection.
     */
    addRows(rows: number[]) {
        const { rowSource } = this.worksheet;
        if (!rows.length) {
            return;
        }
        if (rowSource) {
            for (const y of rows.map(Math.floor)) {
                const row = this.worksheet.rows[y];
                if (row && !this.marked.has(row.element)) {
                    rowSource.selectRow(y);
                }
            }
        } else if (this.area && this.bounds) {
            const [, first, , last] = this.area;
            for (const y of rows.map(Number)) {
                if (y >= first && y <= last) {
                    this.addRow(y);
                }
            }
        }
        // A row above the selection moves the corner too
        this.scheduleBorders();
        // The selected cell can be in one of the rows
        this.updateTabStop();
    }

    /** Add the cells of one row to the selection, without the top and the bottom border. */
    private addRow(y: number) {
        const { records, rows } = this.worksheet;
        const [left, , right] = this.bounds!;
        // A row that was hidden after the selection is in it already
        if (this.marked.has(rows[y].element)) {
            return;
        }
        const cells = records[y].slice(left, right + 1).filter((record) => record.element.style.display !== 'none');
        for (const record of cells) {
            this.mark(record.element, 'highlight');
            record.element.setAttribute('aria-selected', 'true');
        }
        this.mark(records[y][left].element, 'highlight-left');
        this.mark(records[y][right].element, 'highlight-right');
        this.mark(rows[y].element, 'selected');
        this.highlight(cells);
    }

    /** The last selected cell that shows, or null. hideRow and hideColumn can hide the end of the selection. */
    private lastShown() {
        const { highlighted } = this;
        const { rows } = this.worksheet;
        for (let i = highlighted.length - 1; i >= 0; i--) {
            // The record of a covered cell has the element of the first cell of its merged range, but its own row. While a
            // change deletes columns, a selected cell can be out of its row already.
            const { element, y } = highlighted[i];
            if (element.parentElement && rows[y]?.element.style.display !== 'none' && element.style.display !== 'none') {
                return element;
            }
        }
        return null;
    }

    /**
     * Hide the fill handle while the sticky header, the frozen rows, the row numbers or the frozen columns cover the corner
     * of its cell, and show it again when the cell scrolls out from under them. A scroll of the content, of the page or of
     * an element around the worksheet calls it.
     */
    updateCornerCover() {
        const worksheet = this.worksheet;
        if (!worksheet.corner || worksheet.options.selectionCopy === false) {
            return;
        }
        const last = this.lastShown();
        if (!last) {
            return;
        }
        this.showCorner(!this.isCornerCovered(last, last.getBoundingClientRect()));
    }

    /**
     * Give a header, a row or a cell a class of the selection, which reset removes.
     */
    mark(element: HTMLElement | undefined, name: string) {
        if (element) {
            element.classList.add(name);
            this.marked.add(element);
        }
    }

    /**
     * Forget the cells and the rows that the row source mode removed from the table. The headers, which have no data-y,
     * stay, because a column window puts them back.
     */
    forgetRemoved() {
        const tbody = this.worksheet.tbody;
        this.highlighted = this.highlighted.filter((record) => tbody.contains(record.element));
        for (const element of this.marked) {
            if (element.hasAttribute('data-y') && !tbody.contains(element)) {
                this.marked.delete(element);
            }
        }
    }

    /**
     * Remove the classes of the selection from the cells and the rows. The selected range and the headers stay.
     */
    clearCells() {
        this.highlighted = [];
        this.area = null;

        // The elements tell where the classes are, because the rows and the columns can have other numbers now, and the
        // record of a cell that a merged range covers has the element of the first cell
        for (const element of this.marked) {
            if (element.hasAttribute('data-y')) {
                this.unmark(element);
            }
        }

        // The tab stop of the grid stays on the active cell, which is not selected now
        this.activeCell?.setAttribute('aria-selected', 'false');
    }

    private unmark(element: HTMLElement) {
        element.classList.remove('selected', 'highlight', 'highlight-left', 'highlight-right', 'highlight-top', 'highlight-bottom', 'highlight-selected');
        element.removeAttribute('aria-selected');
        this.marked.delete(element);
    }

    /**
     * The cells that Delete and a cut clear: the selected cells of the table. In the row source mode, a part of a merged
     * range whose first cell is outside the windows shows the first cell. When the selection is that range, its first cell
     * scrolls into the windows, as it does for an editor. The part itself is a cell that the range covers, so its value stays.
     */
    cellsToClear() {
        const source = this.worksheet.rowSource;
        // Each cell of a merged range has the element of the first cell, which clears once
        const cells = () => [...new Set(this.highlighted.map((record) => record.element as HTMLTableCellElement))];
        if (!source) {
            return cells();
        }
        function covered(element: HTMLElement) {
            return source!.firstCellOf(parseInt(element.getAttribute('data-x')!), parseInt(element.getAttribute('data-y')!));
        }
        const range = this.range;
        if (range && range[0] === range[2] && range[1] === range[3] && this.highlighted.some((record) => covered(record.element))) {
            source.reveal(range[0], range[1]);
        }
        return cells().filter((element) => !covered(element));
    }

    reset(blur?: boolean) {
        const worksheet = this.worksheet;

        const previousStatus: 0 | 1 = this.highlighted?.length ? 1 : 0;

        this.clearCells();
        for (const element of this.marked) {
            this.unmark(element);
        }

        // Reset
        worksheet.selection.range = null;

        // Hide corner
        worksheet.corner.style.top = '-2000px';
        worksheet.corner.style.left = '-2000px';

        if (blur === true && previousStatus === 1) {
            worksheet.dispatch('onblur', worksheet);
        }

        return previousStatus;
    }

    /**
     * Update selection based on two cells
     */
    update(el1: HTMLElement, el2?: HTMLElement, origin?: Event) {
        const worksheet = this.worksheet;

        // Both elements are cells, which have data-x and data-y
        const x1 = parseInt(el1.getAttribute('data-x'));
        const y1 = parseInt(el1.getAttribute('data-y'));

        let x2, y2;
        if (el2) {
            x2 = parseInt(el2.getAttribute('data-x'));
            y2 = parseInt(el2.getAttribute('data-y'));
        } else {
            x2 = x1;
            y2 = y1;
        }

        this.updateFromCoords(x1, y1, x2, y2, origin);
    }

    // A null x1 selects the rows from y1 to y2, and a null y1 selects the columns from x1 to x2
    updateFromCoords(x1: number | null, y1: number | null, x2?: number | null, y2?: number | null, origin?: Event) {
        const worksheet = this.worksheet;

        // The row source mode reads the merged ranges and the hidden rows from its source
        if (worksheet.rowSource) {
            return this.updateInRowSource(x1, y1, x2, y2, origin);
        }

        // Without cells, there is nothing to select
        if (!worksheet.rows.length || !worksheet.headers.length) {
            return;
        }

        // select column
        if (y1 == null) {
            y1 = 0;
            y2 = worksheet.rows.length - 1;

            if (x1 == null) {
                return;
            }
        } else if (x1 == null) {
            // select row
            x1 = 0;
            x2 = worksheet.options.data[0].length - 1;
        }

        // Same element
        if (x2 == null) {
            x2 = x1;
        }
        if (y2 == null) {
            y2 = y1;
        }

        // The mouse events pass the text of data-x and data-y. Keep the selection as numbers.
        x1 = parseInt(x1);
        y1 = parseInt(y1);
        x2 = parseInt(x2);
        y2 = parseInt(y2);

        // Selection must be within the existing data
        x1 = Math.max(0, Math.min(x1, worksheet.headers.length - 1));
        y1 = Math.max(0, Math.min(y1, worksheet.rows.length - 1));
        x2 = Math.max(0, Math.min(x2, worksheet.headers.length - 1));
        y2 = Math.max(0, Math.min(y2, worksheet.rows.length - 1));

        const { area, bounds } = this.areaOf(x1, y1, x2, y2);
        const [borderLeft, borderTop, borderRight, borderBottom] = bounds;

        const ret = worksheet.dispatch('onbeforeselection', worksheet, borderLeft, borderTop, borderRight, borderBottom, origin);
        if (ret === false) {
            return false;
        }

        // Reset Selection
        const previousState = worksheet.resetSelection();

        // Keep selected cell
        worksheet.selection.range = [x1, y1, x2, y2];

        this.paint(area, bounds);

        // The selected cell is the tab stop of the grid
        this.updateActiveCell(x1, y1, origin);

        // Handle events
        if (previousState === 0) {
            worksheet.dispatch('onfocus', worksheet);

            worksheet.clipboard.clearBorder();
        }

        worksheet.dispatch('onselection', worksheet, borderLeft, borderTop, borderRight, borderBottom, origin);

        // Find corner cell
        this.updateCorner();
    }

    /**
     * The area of a selection between two cells, which grows over the merged ranges that it touches, and its bounds: the
     * first and the last column and row of the area that show. Both are [left, top, right, bottom].
     */
    private areaOf(x1: number, y1: number, x2: number, y2: number): { area: Range; bounds: Range } {
        const worksheet = this.worksheet;

        // Limits
        let borderLeft = null;
        let borderRight = null;
        let borderTop = null;
        let borderBottom = null;

        let px = Math.min(x1, x2);
        let ux = Math.max(x1, x2);
        let py = Math.min(y1, y2);
        let uy = Math.max(y1, y2);

        // Verify merged columns. The cells that a range adds to the area can be in other ranges.
        function scan(left: number, top: number, right: number, bottom: number) {
            for (let i = left; i <= right; i++) {
                for (let j = top; j <= bottom; j++) {
                    if (worksheet.records[j][i]?.element.getAttribute('data-merged')) {
                        const x = parseInt(worksheet.records[j][i].element.getAttribute('data-x'));
                        const y = parseInt(worksheet.records[j][i].element.getAttribute('data-y'));
                        const [colspan, rowspan] = worksheet.merges.spanOf(x, y);

                        px = Math.min(px, x);
                        ux = Math.max(ux, x + colspan - 1);
                        py = Math.min(py, y);
                        uy = Math.max(uy, y + rowspan - 1);
                    }
                }
            }
        }
        let [left, top, right, bottom] = [px, py, ux, uy];
        scan(left, top, right, bottom);
        while (px < left || py < top || ux > right || uy > bottom) {
            // Only the cells that the area got: above, below, on the left and on the right
            const [x1, y1, x2, y2] = [px, py, ux, uy];
            scan(x1, y1, x2, top - 1);
            scan(x1, bottom + 1, x2, y2);
            scan(x1, top, left - 1, bottom);
            scan(right + 1, top, x2, bottom);
            [left, top, right, bottom] = [x1, y1, x2, y2];
        }

        // Vertical limits
        for (let j = py; j <= uy; j++) {
            if (worksheet.rows[j].element.style.display !== 'none') {
                if (borderTop == null) {
                    borderTop = j;
                }
                borderBottom = j;
            }
        }

        for (let i = px; i <= ux; i++) {
            for (let j = py; j <= uy; j++) {
                // Horizontal limits
                if (worksheet.options.columns?.[i]?.type !== 'hidden') {
                    if (borderLeft == null) {
                        borderLeft = i;
                    }
                    borderRight = i;
                }
            }
        }

        // Create borders
        if (!borderLeft) {
            borderLeft = 0;
        }
        if (!borderRight) {
            borderRight = 0;
        }
        // When every selected row is hidden, the top and bottom are the selected rows
        if (borderTop == null || borderBottom == null) {
            borderTop = py;
            borderBottom = uy;
        }

        return { area: [px, py, ux, uy], bounds: [borderLeft, borderTop, borderRight, borderBottom] };
    }

    /** Give the selected cell, the cells of the area that show, their headers and their rows the classes of the selection. */
    private paint(area: Range, bounds: Range) {
        const worksheet = this.worksheet;
        const [px, py, ux, uy] = area;
        const [borderLeft, borderTop, borderRight, borderBottom] = bounds;
        const [x1, y1] = this.range!;

        // Add selected cell
        if (worksheet.records[y1][x1]) {
            this.mark(worksheet.records[y1][x1].element, 'highlight-selected');
        }

        // Redefining styles
        for (let i = px; i <= ux; i++) {
            for (let j = py; j <= uy; j++) {
                if (worksheet.rows[j].element.style.display !== 'none' && worksheet.records[j][i].element.style.display !== 'none') {
                    this.mark(worksheet.records[j][i].element, 'highlight');
                    worksheet.records[j][i].element.setAttribute('aria-selected', 'true');
                    worksheet.selection.highlighted.push(worksheet.records[j][i]);
                }
            }
        }

        for (let i = borderLeft; i <= borderRight; i++) {
            if (
                worksheet.options.columns?.[i]?.type !== 'hidden' &&
                worksheet.cols[i].colElement.style &&
                worksheet.cols[i].colElement.style.display !== 'none'
            ) {
                // Top border
                if (worksheet.records[borderTop]?.[i]) {
                    this.mark(worksheet.records[borderTop][i].element, 'highlight-top');
                }
                // Bottom border
                if (worksheet.records[borderBottom]?.[i]) {
                    this.mark(worksheet.records[borderBottom][i].element, 'highlight-bottom');
                }
                // Add selected from headers
                this.mark(worksheet.headers[i], 'selected');
            }
        }

        for (let j = borderTop; j <= borderBottom; j++) {
            if (worksheet.rows[j] && worksheet.rows[j].element.style.display !== 'none') {
                // Left border
                this.mark(worksheet.records[j][borderLeft].element, 'highlight-left');
                // Right border
                this.mark(worksheet.records[j][borderRight].element, 'highlight-right');
                // Add selected from rows
                this.mark(worksheet.rows[j].element, 'selected');
            }
        }

        this.area = area;
        this.bounds = bounds;
    }

    /** The bounds of a selection between two cells in the row source mode, as areaOf gives them. */
    private sourceBounds(x1: number, y1: number, x2: number, y2: number): Range {
        const worksheet = this.worksheet;
        const source = worksheet.rowSource!;
        const [px, py, ux, uy] = this.sourceArea(x1, y1, x2, y2);

        // The first and the last row that show
        const layout = source.layout;
        let borderTop: number | null = layout.nextShown(py, 1);
        let borderBottom: number | null = layout.nextShown(uy, -1);
        if (borderTop > uy || layout.isHidden(borderTop)) {
            borderTop = null;
            borderBottom = null;
        }
        let borderLeft: number | null = null;
        let borderRight: number | null = null;
        for (let i = px; i <= ux; i++) {
            if (worksheet.options.columns?.[i]?.type !== 'hidden') {
                if (borderLeft == null) {
                    borderLeft = i;
                }
                borderRight = i;
            }
        }
        return [borderLeft ?? 0, borderTop ?? py, borderRight ?? 0, borderBottom ?? uy];
    }

    /**
     * The selection of the row source mode. It can hold rows outside the window. Only the rows with a record get the
     * classes now. A row that the window adds later gets them from the row source.
     */
    private updateInRowSource(x1: number | null, y1: number | null, x2: number | null | undefined, y2: number | null | undefined, origin?: Event) {
        const worksheet = this.worksheet;
        const source = worksheet.rowSource!;
        const lastColumn = worksheet.headers.length - 1;
        const lastRow = source.count - 1;
        // Without cells, there is nothing to select
        if (lastColumn < 0 || lastRow < 0) {
            return;
        }
        if (y1 == null) {
            if (x1 == null) {
                return;
            }
            y1 = 0;
            y2 = lastRow;
        } else if (x1 == null) {
            x1 = 0;
            x2 = lastColumn;
        }
        let a = Math.max(0, Math.min(parseInt(x1), lastColumn));
        let b = Math.max(0, Math.min(parseInt(y1), lastRow));
        let c = Math.max(0, Math.min(parseInt(x2 ?? x1), lastColumn));
        let d = Math.max(0, Math.min(parseInt(y2 ?? y1), lastRow));
        // A selection inside one merged range, from a cell that the range hides, goes to the first cell of the range. With a
        // column window, a part of a range in the window starts with such a cell. A larger selection stays as given.
        const first = source.firstCellOf(a, b);
        if (first && source.firstCellOf(c, d)?.join() === first.join()) {
            a = c = first[0];
            b = d = first[1];
        }
        const bounds = this.sourceBounds(a, b, c, d);
        const [borderLeft, top, borderRight, bottom] = bounds;

        if (worksheet.dispatch('onbeforeselection', worksheet, borderLeft, top, borderRight, bottom, origin) === false) {
            return false;
        }

        const previousState = worksheet.resetSelection();
        worksheet.selection.range = [a, b, c, d];
        worksheet.selection.bounds = bounds;

        for (let i = borderLeft; i <= borderRight; i++) {
            if (worksheet.options.columns?.[i]?.type !== 'hidden' && worksheet.cols[i].colElement.style.display !== 'none') {
                this.mark(worksheet.headers[i], 'selected');
            }
        }

        // The rows with a record: the frozen rows and the window
        for (const y of source.attachedRows()) {
            source.selectRow(y);
        }

        // The selected cell is the tab stop when its row has a record, or the cell that shows it
        const [activeX, activeY] = source.shownCell(a, b);
        if (worksheet.records[activeY]?.[activeX]) {
            this.updateActiveCell(activeX, activeY, origin);
        } else if (worksheet.tbody.contains(this.getActiveElement()) && !worksheet.editor.isOpen()) {
            // The focus leaves the cell of the old selection, for example in a frozen row. It goes to the new cell when its row
            // comes in the window.
            source.focusTable();
        }

        if (previousState === 0) {
            worksheet.dispatch('onfocus', worksheet);
            worksheet.clipboard.clearBorder();
        }

        worksheet.dispatch('onselection', worksheet, borderLeft, top, borderRight, bottom, origin);

        this.updateCorner();
    }

    /**
     * Get the selected columns.
     * @param visibleOnly - Leave out the hidden columns.
     */
    getSelectedColumns(visibleOnly?: boolean) {
        const worksheet = this.worksheet;

        if (!worksheet.selection.range) {
            return [];
        }

        const result = [];

        for (
            let i = Math.min(worksheet.selection.range[0], worksheet.selection.range[2]);
            i <= Math.max(worksheet.selection.range[0], worksheet.selection.range[2]);
            i++
        ) {
            if (!visibleOnly || worksheet.headers[i].style.display !== 'none') {
                result.push(i);
            }
        }

        return result;
    }

    /**
     * Refresh current selection
     */
    refresh() {
        const worksheet = this.worksheet;

        if (worksheet.selection.range) {
            worksheet.updateSelectionFromCoords(
                worksheet.selection.range[0],
                worksheet.selection.range[1],
                worksheet.selection.range[2],
                worksheet.selection.range[3]
            );
            // The selected cell can be in a row outside the table, which cannot be the tab stop
            this.updateTabStop();
        }
    }

    /**
     * The first row number of a selection of whole rows, or null. The row field keeps the row number that a press selected
     * first, and a selection of other cells with the keyboard or updateSelectionFromCoords does not clear it.
     * So it counts only while the selection starts at that row and has all columns.
     */
    rowAnchor(): number | null {
        const range = this.range;
        if (this.row == null || !range || Number(range[1]) !== this.row) {
            return null;
        }
        return this.hasAllColumns() ? this.row : null;
    }

    /** The first header of a selection of whole columns, or null. The same rules as for rowAnchor apply. */
    columnAnchor(): number | null {
        const range = this.range;
        if (this.column == null || !range || Number(range[0]) !== this.column) {
            return null;
        }
        return this.hasAllRows() ? this.column : null;
    }

    /** Whether the selection has all columns of its rows, as a selection of whole rows does. */
    hasAllColumns(): boolean {
        const range = this.range;
        if (!range) {
            return false;
        }
        const x = [Number(range[0]), Number(range[2])];
        return Math.min(...x) === 0 && Math.max(...x) >= this.lastColumn();
    }

    /** Whether the selection has all rows of its columns, as a selection of whole columns does. */
    hasAllRows(): boolean {
        const range = this.range;
        if (!range) {
            return false;
        }
        const y = [Number(range[1]), Number(range[3])];
        return Math.min(...y) === 0 && Math.max(...y) >= this.lastRow();
    }

    /** The last row of a selection of whole columns. */
    private lastRow() {
        const worksheet = this.worksheet;
        return (worksheet.rowSource ? worksheet.rowSource.count : worksheet.rows.length) - 1;
    }

    /** The last column of a selection of whole rows, as updateFromCoords makes it. */
    private lastColumn() {
        const worksheet = this.worksheet;
        const headers = worksheet.headers.length;
        return (worksheet.rowSource ? headers : Math.min(worksheet.options.data[0]?.length ?? 0, headers)) - 1;
    }

    /**
     * After an insert or a delete of rows or columns, the selection stays on its cells. A selection with a deleted cell
     * is removed. Call it before updateTableReferences, which shows the moved selection with refresh.
     * @param axis - 0 for columns, 1 for rows.
     * @param index - The first row or column that was inserted or deleted.
     * @param count - The number of rows or columns that were inserted, or minus the number that were deleted.
     */
    shift(axis: 0 | 1, index: number, count: number) {
        const worksheet = this.worksheet;
        const range = worksheet.selection.range;
        if (!range || !count) {
            return;
        }
        const ends = axis === 0 ? [0, 2] : [1, 3];
        const low = Math.min(range[ends[0]], range[ends[1]]);
        const high = Math.max(range[ends[0]], range[ends[1]]);
        // setData kept the selection of cells that minSpareRows or minSpareCols add only now, after the last ones
        const size = axis === 0 ? worksheet.headers.length : worksheet.records.length;
        if (count > 0 && index + count === size && high >= index && !worksheet.rowSource) {
            return;
        }
        if (count < 0 && low < index - count && high >= index) {
            worksheet.resetSelection();
            this.column = null;
            this.row = null;
            return;
        }
        const next = [...range].map(Number) as [number, number, number, number];
        // A selection of whole rows or columns gets the columns or rows that an insert adds after its last one
        const anchor = axis === 0 ? this.row : this.column;
        const whole = anchor != null && next[axis === 0 ? 1 : 0] === anchor && low === 0 && high === index - 1;
        const last = axis === 0 ? this.lastColumn() : this.lastRow();
        for (const end of ends) {
            if (next[end] >= index) {
                next[end] += count;
            } else if (whole && count > 0 && next[end] === high && index + count - 1 === last) {
                next[end] += count;
            }
        }
        worksheet.selection.range = next;
        // The first header or row number of a selection of whole columns or rows moves with it, and goes if it is deleted
        if (axis === 0) {
            this.column = this.shiftIndex(this.column, index, count);
        } else {
            this.row = this.shiftIndex(this.row, index, count);
        }
    }

    /**
     * After setData, remove a selection with a cell that the new data does not have, as after a delete of its rows.
     * @param rows - The number of rows that come after the last one now.
     * @param columns - The number of columns that come after the last one now.
     */
    dropMissing(rows = 0, columns = 0) {
        const { range, worksheet } = this;
        if (!range) {
            return;
        }
        const [x1, y1, x2, y2] = range.map(Number);
        if (Math.max(x1, x2) >= worksheet.headers.length + columns || Math.max(y1, y2) >= worksheet.records.length + rows) {
            worksheet.resetSelection();
            this.column = null;
            this.row = null;
        }
    }

    /**
     * After a move of one row or column, the ends of the selection, and its first row number or header, stay on their
     * cells. A move inside the selection changes nothing. Call it before updateTableReferences, which shows the moved selection with refresh.
     * @param axis - 0 for columns, 1 for rows.
     * @param from - The row or column that moved.
     * @param to - Its new position.
     */
    move(axis: 0 | 1, from: number, to: number) {
        const range = this.range;
        if (range) {
            const ends = axis === 0 ? [0, 2] : [1, 3];
            const low = Math.min(Number(range[ends[0]]), Number(range[ends[1]]));
            const high = Math.max(Number(range[ends[0]]), Number(range[ends[1]]));
            // A move inside the selection keeps the same rows or columns in it, so the selection keeps its numbers. So a
            // selection of whole rows or columns stays whole after a move on the other axis.
            if (from >= low && from <= high && to >= low && to <= high) {
                return;
            }
            const next = [...range].map(Number) as [number, number, number, number];
            for (const end of ends) {
                next[end] = movedIndex(next[end], from, to);
            }
            this.range = next;
        }
        if (axis === 0 && this.column != null) {
            this.column = movedIndex(this.column, from, to);
        } else if (axis === 1 && this.row != null) {
            this.row = movedIndex(this.row, from, to);
        }
    }

    /** The new position of a row or column after an insert or a delete, or null if it is deleted. */
    private shiftIndex(position: number | null, index: number, count: number) {
        if (position == null || position < index) {
            return position;
        }
        if (count < 0 && position < index - count) {
            return null;
        }
        return position + count;
    }

    /**
     * Get the selected rows.
     * @param visibleOnly - Leave out the hidden rows.
     */
    getSelectedRows(visibleOnly?: boolean) {
        const worksheet = this.worksheet;

        if (!worksheet.selection.range) {
            return [];
        }

        const result = [];

        for (
            let i = Math.min(worksheet.selection.range[1], worksheet.selection.range[3]);
            i <= Math.max(worksheet.selection.range[1], worksheet.selection.range[3]);
            i++
        ) {
            // In the row source mode, a row outside the window has no item, and the layout tells if it is hidden
            const hidden = worksheet.rowSource ? worksheet.rowSource.layout.isHidden(i) : worksheet.rows[i].element.style.display === 'none';
            if (!visibleOnly || !hidden) {
                result.push(i);
            }
        }

        return result;
    }

    selectAll() {
        const worksheet = this.worksheet;

        // updateSelectionFromCoords sets the range, unless onbeforeselection cancels the selection
        const previous = this.range;
        worksheet.updateSelectionFromCoords(0, 0, worksheet.headers.length - 1, worksheet.records.length - 1);
        // All cells are not a selection of whole rows or columns, so Delete clears them
        if (this.range !== previous) {
            this.row = null;
            this.column = null;
        }
    }

    get(): [number, number, number, number] | null {
        const worksheet = this.worksheet;

        if (!worksheet.selection.range) {
            return null;
        }

        return [
            Math.min(worksheet.selection.range[0], worksheet.selection.range[2]),
            Math.min(worksheet.selection.range[1], worksheet.selection.range[3]),
            Math.max(worksheet.selection.range[0], worksheet.selection.range[2]),
            Math.max(worksheet.selection.range[1], worksheet.selection.range[3]),
        ];
    }

    // The names of the cells, or their records. The public typings have an overload for each.
    getSelected(columnNameOnly?: boolean): (string | Worksheet['records'][number][number])[] {
        const worksheet = this.worksheet;

        const selectedRange = this.get();

        if (!selectedRange) {
            return [];
        }

        const cells = [];

        for (let y = selectedRange[1]; y <= selectedRange[3]; y++) {
            // A row outside the window of the row source mode has no record
            if (!columnNameOnly && !worksheet.records[y]) {
                continue;
            }
            for (let x = selectedRange[0]; x <= selectedRange[2]; x++) {
                if (columnNameOnly) {
                    cells.push(getCellNameFromCoords(x, y));
                } else if (worksheet.records[y][x]) {
                    // A column outside the column window has no record
                    cells.push(worksheet.records[y][x]);
                }
            }
        }

        return cells;
    }

    getRange() {
        const worksheet = this.worksheet;

        const selectedRange = this.get();

        if (!selectedRange) {
            return '';
        }

        const start = getCellNameFromCoords(selectedRange[0], selectedRange[1]);
        const end = getCellNameFromCoords(selectedRange[2], selectedRange[3]);

        if (start === end) {
            return `${worksheet.options.worksheetName}!${start}`;
        }

        return `${worksheet.options.worksheetName}!${start}:${end}`;
    }

    isSelected(x: number, y: number) {
        const worksheet = this.worksheet;

        const selection = this.get();

        // No cell is selected
        if (!selection) {
            return false;
        }

        return x >= selection[0] && x <= selection[2] && y >= selection[1] && y <= selection[3];
    }

    getHighlighted(): [number, number, number, number][] {
        const worksheet = this.worksheet;

        const selection = this.get();

        if (selection) {
            return [selection];
        }

        return [];
    }

    /**
     * A cell can be the tab stop when its row is in the table, the cell and its row are not hidden, and its column has a
     * width or it is a merged range that shows in another column
     */
    isVisibleCell(td: HTMLTableCellElement | null | undefined) {
        const worksheet = this.worksheet;

        if (td?.parentNode?.parentNode !== worksheet.tbody || td.style.display === 'none' || (td.parentNode as HTMLElement).style.display === 'none') {
            return false;
        }
        const x = parseInt(td.getAttribute('data-x'));
        return !this.zeroWidth(x) || this.mergeShows(x, parseInt(td.getAttribute('data-y')));
    }

    /**
     * The cell that shows in the column where up and down move from cell (x, y): in row y or the next row of the table
     * that shows, else in the row before it.
     */
    private nextVisibleCell(x: number, y: number) {
        const worksheet = this.worksheet;
        const column = this.stopColumn(x, y);
        let before: HTMLTableCellElement | null = null;
        for (const tr of worksheet.tbody.children) {
            const row = parseInt(tr.getAttribute('data-y')!);
            const td = worksheet.records[row]?.[column]?.element;
            if (this.isVisibleCell(td)) {
                if (row >= y) {
                    return td;
                }
                before = td;
            }
        }
        return before;
    }

    /**
     * First visible cell of the rows in the table
     */
    private getFirstVisibleCell() {
        const worksheet = this.worksheet;

        for (const child of worksheet.tbody.children) {
            const tr = child as HTMLTableRowElement;
            if (tr.style.display !== 'none') {
                // The first child is the row number
                for (let i = 1; i < tr.children.length; i++) {
                    const td = tr.children[i] as HTMLTableCellElement;
                    const x = parseInt(td.getAttribute('data-x'));
                    if (td.style.display !== 'none' && (!this.zeroWidth(x) || this.mergeShows(x, parseInt(td.getAttribute('data-y'))))) {
                        return td;
                    }
                }
            }
        }

        return null;
    }

    /**
     * Roving tabindex: the active cell is the only cell with tabindex 0. The grid is multiselectable, so the active cell
     * gives aria-selected="false" when it is not selected.
     */
    setActiveCell(td: HTMLTableCellElement | null | undefined) {
        const worksheet = this.worksheet;

        // In the row source mode, the table is the tab stop only while the active cell is outside the window
        if (worksheet.rowSource && td) {
            worksheet.table.tabIndex = -1;
        }

        const previous = worksheet.selection.activeCell;
        if (previous && previous !== td) {
            previous.tabIndex = -1;
            previous.removeAttribute('aria-label');
            if (previous.getAttribute('aria-selected') === 'false') {
                previous.removeAttribute('aria-selected');
            }
        }

        worksheet.selection.activeCell = td || null;

        if (td) {
            // The editor of a cell takes the focus, so the cell is not a focus target while the editor is open
            if (!worksheet.editor.isOpen() || worksheet.editor.cell !== td) {
                td.tabIndex = 0;
            }
            worksheet.accessibility.setCellLabel(td);
            if (td.getAttribute('aria-selected') !== 'true') {
                td.setAttribute('aria-selected', 'false');
            }
        }
    }

    /**
     * Run an undo or a redo of the user, which can remove the selected rows or columns. The keys need a selection, so the
     * nearest cell that shows gets it, and the next key works too.
     */
    keep(change: () => void) {
        const worksheet = this.worksheet;
        const before = this.range;
        change();
        // The row source mode inserts and removes no rows and columns
        if (!before || this.range || worksheet.rowSource || libraryBase.jspreadsheet.current !== worksheet) {
            return;
        }
        const { results } = worksheet.view;
        const x = nearest(
            before[0],
            worksheet.headers.length,
            (i) => worksheet.options.columns[i]?.type !== 'hidden' && worksheet.cols[i].colElement.style.display !== 'none'
        );
        const y = nearest(before[1], worksheet.rows.length, (j) => worksheet.rows[j].element.style.display !== 'none' && (!results || results.includes(j)));
        if (x !== null && y !== null) {
            worksheet.updateSelectionFromCoords(x, y);
        }
    }

    /**
     * The focused element in the document or in the shadow root of the worksheet
     */
    getActiveElement() {
        const worksheet = this.worksheet;

        const root = worksheet.table.getRootNode() as Document | ShadowRoot;

        return root.activeElement || null;
    }

    /**
     * After rows or columns were hidden: the editor of a hidden cell detaches, and the tab stop leaves the hidden cells, also
     * when a handler of the editor throws. The tab stop gets the focus when no editor is open.
     */
    leaveHidden() {
        try {
            this.worksheet.editor.settle();
        } finally {
            this.updateTabStop();
        }
    }

    /**
     * The tab stop of the grid is the selected cell. When no cell is selected, or the row of the selected cell is not in
     * the table, for example after lazy loading, pagination, a search or deleteRow, the active cell stays the tab stop if it
     * is still in the table, else the first visible cell is the tab stop. When the focused cell left the table, or the table
     * attached its row again, the focus fell to the body, and the tab stop gets it back. A focused cell that is no longer the
     * tab stop also gives the focus to the tab stop.
     * @param focus - False to move only the tab stop and not the focus.
     */
    updateTabStop(focus = true) {
        const worksheet = this.worksheet;

        let td: HTMLTableCellElement | null | undefined = null;
        if (worksheet.selection.range) {
            const [x1, y1] = worksheet.selection.range;
            // In the row source mode, another cell can show the merged range of the selected cell
            const [x, y] = worksheet.rowSource?.shownCell(x1, y1) ?? [x1, y1];
            td = worksheet.records[y]?.[x] ? worksheet.records[y][x].element : null;
        }

        if (!this.isVisibleCell(td)) {
            td = this.isVisibleCell(worksheet.selection.activeCell) ? worksheet.selection.activeCell : this.getFirstVisibleCell();
        }

        this.setActiveCell(td);

        if (focus && td && !worksheet.editor.isOpen() && libraryBase.jspreadsheet.current === worksheet) {
            const active = this.getActiveElement();
            // The focus was in the grid at the last selection
            const lost = worksheet.selection.focusInGrid === true && isFocusLost();
            const otherCell = !!active && active !== td && active.tagName === 'TD' && worksheet.tbody.contains(active);
            if (lost || otherCell) {
                td.focus({ preventScroll: true });
            }
        }
    }

    /**
     * When the focus goes from the grid to an element outside the spreadsheet, a later change of the grid does not take it back
     */
    setFocusEvents() {
        const worksheet = this.worksheet;

        worksheet.table.addEventListener('focusout', (e) => {
            if (e.relatedTarget && (e.relatedTarget as Node).nodeType === 1 && !worksheet.parent.element.contains(e.relatedTarget as Node)) {
                worksheet.selection.focusInGrid = false;
            }
        });
    }

    /**
     * The selected cell is the tab stop of the grid. It also gets the focus when the focus is in the grid, after a press on
     * the grid, or when the focus fell from the grid to the body, for example after lazy loading removed the focused row.
     * A selection does not take the focus from other parts of the page.
     */
    updateActiveCell(x: number, y: number, origin: Event | undefined) {
        const worksheet = this.worksheet;

        let td = worksheet.records[y]?.[x]?.element;
        if (!td) {
            return;
        }

        // A cell in the table that does not show, in a hidden row or in a column of width 0, is not the tab stop. The next
        // cell that shows takes it, in the column where up and down move. For a row that is not in the table, for example
        // because a filter hides it, the active cell keeps it when it shows, else the first cell that shows takes it, but not
        // the focus: the row can be on a page that shows next.
        const inTable = td.parentNode?.parentNode === worksheet.tbody;
        if (!this.isVisibleCell(td)) {
            const active = this.isVisibleCell(this.activeCell) ? this.activeCell : null;
            td = (inTable && this.nextVisibleCell(x, y)) || (!inTable && active) || this.getFirstVisibleCell() || td;
        }

        this.setActiveCell(td);

        const active = this.getActiveElement();
        const pointer = origin?.target && (origin.target as Node).nodeType === 1 && worksheet.table.contains(origin.target as Node);
        const inGrid =
            pointer || (!!active && (active === worksheet.parent.element || active === worksheet.clipboard.textarea || worksheet.table.contains(active)));
        const dropped = isFocusLost() && libraryBase.jspreadsheet.current === worksheet;
        // The focus was in the grid at the last selection
        worksheet.selection.focusInGrid = inGrid || (dropped && worksheet.selection.focusInGrid === true);

        if (inTable && worksheet.selection.focusInGrid && !worksheet.editor.isOpen() && active !== td) {
            td.focus({ preventScroll: true });
        }
    }

    /**
     * After an editor closes, the tab stop of the grid is a focus target again. It gets the focus when the focus fell to the
     * body with the removed editor.
     */
    restoreActiveCell() {
        const worksheet = this.worksheet;
        const cell = this.activeCell;
        // A handler can have opened the editor of this cell, which takes the focus in its place
        if (worksheet.table.contains(cell) && cell && worksheet.editor.cell !== cell) {
            cell.tabIndex = 0;
            worksheet.accessibility.setCellLabel(cell);
        }

        setTimeout(() => {
            if (isFocusLost() && libraryBase.jspreadsheet.current === worksheet && !worksheet.editor.isOpen()) {
                // Enter and Tab have moved the selection. In the row source mode, the table is the tab stop while the window does
                // not have the active cell.
                if (worksheet.table.contains(this.activeCell)) {
                    this.activeCell?.focus({ preventScroll: true });
                } else {
                    worksheet.rowSource?.focusTable();
                }
                this.focusInGrid = true;
            }
        });
    }

    /**
     * The selected area that a paste fills, as [left, top, right, bottom], or null without a
     * selection. The user can select from the last cell to the first one, and the area grows over the merged ranges that it
     * touches. It starts and ends at a column and a row that show, because a copy and a paste leave out the hidden ones.
     */
    getFilledArea(): Range | null {
        if (!this.range) {
            return null;
        }
        // An insert or a delete moves the range, also when onbeforeselection cancels the selection of the moved cells
        let [x1, y1, x2, y2] = this.growOverMerges(...this.range);
        if (this.worksheet.merges.rangeOf(x1, y1)?.join() === [x1, y1, x2, y2].join()) {
            // One merged range is one cell for the user, so a paste does not repeat the data over it
            const [x, y] = [this.nextColumn(x1 - 1), this.nextRow(y1 - 1)];
            x1 = x2 = x === -1 || x > x2 ? x1 : x;
            y1 = y2 = y === -1 || y > y2 ? y1 : y;
            return [x1, y1, x2, y2];
        }
        const columns = Array.from({ length: x2 - x1 + 1 }, (_, i) => x1 + i).filter((x) => !this.columnHidden(x));
        if (columns.length) {
            [x1, x2] = [columns[0], columns.at(-1)!];
        }
        const first = this.nextRow(y1 - 1);
        if (first !== -1 && first <= y2) {
            y1 = first;
            while (this.nextRow(y2 - 1) !== y2) {
                y2--;
            }
        }
        return [x1, y1, x2, y2];
    }

    /** The selected area that a copy gives to oncopy. One merged range gives its first cell, which has the value. */
    getCopiedArea(): Range | null {
        const area = this.getFilledArea();
        if (area && area[0] === area[2] && area[1] === area[3]) {
            const [x, y] = this.worksheet.merges.rangeOf(area[0], area[1]) ?? area;
            return [x, y, x, y];
        }
        return area;
    }

    /** Whether a cell is in the selection, with the merged ranges that it touches. */
    contains(x: number, y: number) {
        if (!this.range) {
            return false;
        }
        const [x1, y1, x2, y2] = this.growOverMerges(...this.range);
        return x >= x1 && x <= x2 && y >= y1 && y <= y2;
    }

    /** The area between two cells, with the merged ranges that it touches. */
    private growOverMerges(x1: number, y1: number, x2: number, y2: number): Range {
        const { records, rowSource } = this.worksheet;
        if (rowSource) {
            return this.sourceArea(x1, y1, x2, y2);
        }
        if (records[y1]?.[x1] && records[y2]?.[x2]) {
            return this.areaOf(x1, y1, x2, y2).area;
        }
        // The data can have fewer rows since the selection
        return [Math.min(x1, x2), Math.min(y1, y2), Math.max(x1, x2), Math.max(y1, y2)];
    }

    /** In the row source mode: the area between two cells, with the merged ranges that it touches. */
    private sourceArea(x1: number, y1: number, x2: number, y2: number): Range {
        const source = this.worksheet.rowSource!;
        let [left, top, right, bottom] = [Math.min(x1, x2), Math.min(y1, y2), Math.max(x1, x2), Math.max(y1, y2)];
        for (let size = 0; size !== (right - left + 1) * (bottom - top + 1);) {
            size = (right - left + 1) * (bottom - top + 1);
            for (const range of source.mergesIn(top, bottom)) {
                if (range.x1 <= right && range.x2 >= left) {
                    left = Math.min(left, range.x1);
                    top = Math.min(top, range.y1);
                    right = Math.max(right, range.x2);
                    bottom = Math.max(bottom, range.y2);
                }
            }
        }
        return [left, top, right, bottom];
    }

    /** True when column x is hidden. */
    columnHidden(x: number) {
        return this.worksheet.headers[x]?.style.display === 'none';
    }

    /** True when row y is hidden. Not for the row source mode, whose layout has the hidden rows. */
    rowHidden(y: number) {
        return this.worksheet.rows[y]?.element.style.display === 'none';
    }

    /**
     * True when a move of the keyboard can stop in column x of row y: the column is not hidden. A column of width 0 is a stop
     * only in a merged range that shows in another column. Such a column shows no cell, so the focus would not show.
     */
    private columnStop(x: number, y: number) {
        const { records, rowSource } = this.worksheet;
        if (this.columnHidden(x) || (!rowSource && records[y][x].element.style.display === 'none')) {
            return false;
        }
        return !this.zeroWidth(x) || this.mergeShows(x, y);
    }

    /** True when cell (x, y) is in a merged range that has a column that is not hidden and has a width. */
    private mergeShows(x: number, y: number) {
        const worksheet = this.worksheet;
        let first: number;
        let last: number;
        if (worksheet.rowSource) {
            const range = worksheet.rowSource.mergeAt(x, y);
            if (!range) {
                return false;
            }
            [first, , last] = range;
        } else {
            // The record of each cell of a merged range has the element of the first cell
            const td = worksheet.records[y]?.[x]?.element;
            if (!td?.getAttribute('data-merged')) {
                return false;
            }
            first = parseInt(td.getAttribute('data-x')!);
            const merge = worksheet.options.mergeCells?.[getColumnNameFromId([first, parseInt(td.getAttribute('data-y')!)])];
            if (!merge) {
                return false;
            }
            last = first + merge[0] - 1;
        }
        for (let i = first; i <= last; i++) {
            if (!this.columnHidden(i) && !this.zeroWidth(i)) {
                return true;
            }
        }
        return false;
    }

    /** True when column x has the width 0. */
    private zeroWidth(x: number) {
        const width = this.worksheet.cols[x]?.colElement.getAttribute('width');
        return width !== null && width !== undefined && parseFloat(width) === 0;
    }

    /**
     * The column of a vertical move from column x of row y: x when the keyboard can stop in it, else the next column to
     * the right, else to the left, where it can stop. A selection of all cells can start in a column of width 0.
     */
    private stopColumn(x: number, y: number) {
        const columns = this.worksheet.headers.length;
        x = parseInt(x);
        y = parseInt(y);
        if (!this.worksheet.rowSource && !this.worksheet.records[y]?.[x]) {
            return x;
        }
        if (this.columnStop(x, y)) {
            return x;
        }
        for (let i = x + 1; i < columns; i++) {
            if (this.columnStop(i, y)) {
                return i;
            }
        }
        for (let i = x - 1; i >= 0; i--) {
            if (this.columnStop(i, y)) {
                return i;
            }
        }
        return x;
    }

    /** The first column after x that is not hidden, or -1. */
    nextColumn(x: number) {
        const { length } = this.worksheet.headers;
        while (++x < length && this.columnHidden(x));
        return x < length ? x : -1;
    }

    /** The first row after y that is not hidden, or -1. */
    nextRow(y: number) {
        const { rows, rowSource } = this.worksheet;
        if (rowSource) {
            const { layout, count } = rowSource;
            const next = y + 1 < count ? layout.nextShown(y + 1, 1) : y;
            return next > y && !layout.isHidden(next) ? next : -1;
        }
        while (++y < rows.length && this.rowHidden(y));
        return y < rows.length ? y : -1;
    }

    /**
     * In the row source mode: the next cell from (x, y) in the direction (dx, dy) that shows and is not in the merged
     * range of (x, y). The rows outside the window have no record, so the hidden rows come from the layout and the
     * merged ranges from the source.
     */
    private sourceStep(x: number, y: number, dx: number, dy: number): [number, number] {
        const worksheet = this.worksheet;
        const source = worksheet.rowSource!;
        const layout = source.layout;
        if (dy !== 0 && this.columnHidden(x)) {
            return [x, y];
        }
        const current = source.mergeAt(x, y);
        let i = x + dx;
        let j = y + dy;
        while (i >= 0 && i < worksheet.headers.length && j >= 0 && j < source.count) {
            if (dy !== 0 && layout.isHidden(j)) {
                const run = layout.runOf(j)!;
                j = dy > 0 ? run.last + 1 : run.first - 1;
                continue;
            }
            if (dx !== 0 && !this.columnStop(i, j)) {
                i += dx;
                continue;
            }
            const range = source.mergeAt(i, j);
            if (range && range[0] === current?.[0] && range[1] === current[1]) {
                if (dy > 0) {
                    j = range[3] + 1;
                } else if (dy < 0) {
                    j = range[1] - 1;
                } else if (dx > 0) {
                    i = range[2] + 1;
                } else {
                    i = range[0] - 1;
                }
                continue;
            }
            return range ? [range[0], range[1]] : [i, j];
        }
        return [x, y];
    }

    /** In the row source mode: the first (dy = -1) or the last (dy = 1) row that shows, or y when the column is hidden. */
    private sourceEdgeRow(x: number, y: number, dy: -1 | 1) {
        const source = this.worksheet.rowSource!;
        const layout = source.layout;
        if (this.columnHidden(x)) {
            return y;
        }
        const row = dy < 0 ? layout.nextShown(0, 1) : layout.nextShown(source.count - 1, -1);
        if (layout.isHidden(row) || (dy < 0 ? row >= y : row <= y)) {
            return y;
        }
        return row;
    }

    /**
     * A copy of the selected range, where a move of the keys starts. When the selection is one cell that does not show,
     * in a hidden row, in a hidden column or in a column of width 0, the active cell took the tab stop, and a move without Shift starts from
     * the active cell. The selection keeps the cell that the application selected. When a merged range shows in a later row
     * than its first row, a move without Shift starts in that row.
     */
    private moveStart(shiftKey?: boolean): Range {
        const worksheet = this.worksheet;
        const range = [...worksheet.selection.range!] as Range;
        const active = worksheet.selection.activeCell;
        if (!shiftKey && active && range[0] === range[2] && range[1] === range[3]) {
            const td = worksheet.records[range[1]]?.[range[0]]?.element;
            if (
                td &&
                td !== active &&
                td.parentNode?.parentNode === worksheet.tbody &&
                // A merged range hides its other cells with display none. hideColumn hides the cells of its column the same way.
                (td.style.display !== 'none' || this.columnHidden(range[0])) &&
                !this.isVisibleCell(td)
            ) {
                const x = parseInt(active.getAttribute('data-x')!);
                const y = this.shownRow(x, parseInt(active.getAttribute('data-y')!));
                return [x, y, x, y];
            }
            // The cells next to a merged range that shows in a later row are in that row
            range[1] = this.shownRow(range[0], range[1]);
            range[3] = range[1];
        }
        return range;
    }

    /**
     * The row where cell (x, y) shows. The first cell of a merged range is in a later row of the range when row y is hidden
     * or not in the table, for example with lazy loading, pagination or a filter. In the row source mode, another cell can
     * show the range. For all other cells, this is y.
     */
    private shownRow(x: number, y: number) {
        const { records, rows, rowSource, tbody } = this.worksheet;
        const own = rows[y]?.element;
        if (own?.parentNode === tbody && own.style.display !== 'none') {
            return y;
        }
        const [shownX, shownY] = rowSource ? rowSource.shownCell(x, y) : [x, y];
        const row = records[shownY]?.[shownX]?.element.parentNode as HTMLElement | null | undefined;
        return row?.parentNode === tbody ? parseInt(row.getAttribute('data-y')!) : y;
    }

    /**
     * Move the selection from a cell that a merged range hides to the first cell of the range
     */
    private toFirstCell(range: Range) {
        const worksheet = this.worksheet;

        if (worksheet.rowSource) {
            const merged = worksheet.rowSource.mergeAt(range[0], range[1]);
            if (merged) {
                range[0] = merged[0];
                range[1] = merged[1];
            }
            return;
        }

        const element = worksheet.records[range[1]][range[0]].element;

        if (element.getAttribute('data-merged')) {
            range[0] = parseInt(element.getAttribute('data-x'));
            range[1] = parseInt(element.getAttribute('data-y'));
        }
    }

    private upGet(x: number, y: number) {
        const worksheet = this.worksheet;

        if (worksheet.rowSource) {
            return this.sourceStep(parseInt(x), parseInt(y), 0, -1)[1];
        }

        x = parseInt(x);
        y = parseInt(y);
        for (let j = y - 1; j >= 0; j--) {
            if (worksheet.records[j][x].element.style.display !== 'none' && worksheet.rows[j].element.style.display !== 'none') {
                if (worksheet.records[j][x].element.getAttribute('data-merged')) {
                    if (worksheet.records[j][x].element === worksheet.records[y][x].element) {
                        continue;
                    }
                }
                y = j;
                break;
            }
        }

        return y;
    }

    private upVisible(range: Range, group: Corner, direction: Step) {
        const worksheet = this.worksheet;

        let x, y;

        if (group === 0) {
            x = parseInt(range[0]);
            y = parseInt(range[1]);
        } else {
            x = parseInt(range[2]);
            y = parseInt(range[3]);
        }

        if (direction === 0 && worksheet.rowSource) {
            y = this.sourceEdgeRow(x, y, -1);
        } else if (direction === 0) {
            for (let j = 0; j < y; j++) {
                if (worksheet.records[j][x].element.style.display !== 'none' && worksheet.rows[j].element.style.display !== 'none') {
                    y = j;
                    break;
                }
            }
        } else {
            y = this.upGet(x, y);
        }

        if (group === 0) {
            range[0] = x;
            range[1] = y;
        } else {
            range[2] = x;
            range[3] = y;
        }
    }

    up(shiftKey?: boolean, ctrlKey?: boolean) {
        const worksheet = this.worksheet;

        // Without a selection, there is nothing to move
        if (!hasSelection(worksheet)) {
            return;
        }

        // Work out the new range in a copy: the selection changes only when onbeforeselection does not cancel it
        const range = this.moveStart(shiftKey);

        if (shiftKey) {
            if (range[3] > 0) {
                this.upVisible(range, 1, ctrlKey ? 0 : 1);
            }
        } else {
            range[0] = this.stopColumn(range[0], range[1]);
            if (range[1] > 0) {
                this.upVisible(range, 0, ctrlKey ? 0 : 1);
            }
            this.toFirstCell(range);
            range[2] = range[0];
            range[3] = range[1];
        }

        // Nothing moves when onbeforeselection cancels the selection
        if (worksheet.updateSelectionFromCoords(...range) === false) {
            return;
        }

        // Change page
        if (worksheet.options.lazyLoading === true) {
            if (range[1] === 0 || range[3] === 0) {
                worksheet.view.loadPage(0);
                worksheet.updateSelectionFromCoords(...range);
            } else {
                if (worksheet.view.loadValidation()) {
                    worksheet.updateSelectionFromCoords(...range);
                } else {
                    const item = parseInt(worksheet.view.firstScrollRow().getAttribute('data-y'));
                    if (range[1] - item < 30) {
                        worksheet.view.loadUp();
                        worksheet.updateSelectionFromCoords(...range);
                    }
                }
            }
        } else if (worksheet.options.pagination! > 0) {
            const pageNumber = worksheet.whichPage(range[3]);
            if (pageNumber !== worksheet.view.pageNumber) {
                worksheet.page(pageNumber);
            }
        }

        this.updateScroll(1);
    }

    /** The next column to the right of cell (x, y) that a move can stop in. */
    private rightGet(x: number, y: number) {
        const worksheet = this.worksheet;

        if (worksheet.rowSource) {
            return this.sourceStep(parseInt(x), parseInt(y), 1, 0)[0];
        }

        x = parseInt(x);
        y = parseInt(y);

        for (let i = x + 1; i < worksheet.headers.length; i++) {
            if (this.columnStop(i, y)) {
                if (worksheet.records[y][i].element.getAttribute('data-merged')) {
                    if (worksheet.records[y][i].element === worksheet.records[y][x].element) {
                        continue;
                    }
                }
                x = i;
                break;
            }
        }

        return x;
    }

    private rightVisible(range: Range, group: Corner, direction: Step) {
        const worksheet = this.worksheet;

        let x, y;

        if (group === 0) {
            x = parseInt(range[0]);
            y = parseInt(range[1]);
        } else {
            x = parseInt(range[2]);
            y = parseInt(range[3]);
        }

        if (direction === 0) {
            for (let i = worksheet.headers.length - 1; i > x; i--) {
                if (this.columnStop(i, y)) {
                    x = i;
                    break;
                }
            }
        } else {
            x = this.rightGet(x, y);
        }

        if (group === 0) {
            range[0] = x;
            range[1] = y;
        } else {
            range[2] = x;
            range[3] = y;
        }
    }

    right(shiftKey?: boolean, ctrlKey?: boolean) {
        const worksheet = this.worksheet;

        // Without a selection, there is nothing to move
        if (!hasSelection(worksheet)) {
            return;
        }

        // Work out the new range in a copy: the selection changes only when onbeforeselection does not cancel it
        const range = this.moveStart(shiftKey);

        if (shiftKey) {
            if (range[2] < worksheet.headers.length - 1) {
                this.rightVisible(range, 1, ctrlKey ? 0 : 1);
            }
        } else {
            if (range[0] < worksheet.headers.length - 1) {
                this.rightVisible(range, 0, ctrlKey ? 0 : 1);
            }
            this.toFirstCell(range);
            range[2] = range[0];
            range[3] = range[1];
        }

        // Nothing moves when onbeforeselection cancels the selection
        if (worksheet.updateSelectionFromCoords(...range) === false) {
            return;
        }
        this.updateScroll(2);
    }

    private downGet(x: number, y: number) {
        const worksheet = this.worksheet;

        if (worksheet.rowSource) {
            return this.sourceStep(parseInt(x), parseInt(y), 0, 1)[1];
        }

        x = parseInt(x);
        y = parseInt(y);
        for (let j = y + 1; j < worksheet.rows.length; j++) {
            if (worksheet.records[j][x].element.style.display !== 'none' && worksheet.rows[j].element.style.display !== 'none') {
                if (worksheet.records[j][x].element.getAttribute('data-merged')) {
                    if (worksheet.records[j][x].element === worksheet.records[y][x].element) {
                        continue;
                    }
                }
                y = j;
                break;
            }
        }

        return y;
    }

    private downVisible(range: Range, group: Corner, direction: Step) {
        const worksheet = this.worksheet;

        let x, y;

        if (group === 0) {
            x = parseInt(range[0]);
            y = parseInt(range[1]);
        } else {
            x = parseInt(range[2]);
            y = parseInt(range[3]);
        }

        if (direction === 0 && worksheet.rowSource) {
            y = this.sourceEdgeRow(x, y, 1);
        } else if (direction === 0) {
            for (let j = worksheet.rows.length - 1; j > y; j--) {
                if (worksheet.records[j][x].element.style.display !== 'none' && worksheet.rows[j].element.style.display !== 'none') {
                    y = j;
                    break;
                }
            }
        } else {
            y = this.downGet(x, y);
        }

        if (group === 0) {
            range[0] = x;
            range[1] = y;
        } else {
            range[2] = x;
            range[3] = y;
        }
    }

    down(shiftKey?: boolean, ctrlKey?: boolean) {
        const worksheet = this.worksheet;

        // Without a selection, there is nothing to move
        if (!hasSelection(worksheet)) {
            return;
        }

        // Work out the new range in a copy: the selection changes only when onbeforeselection does not cancel it
        const range = this.moveStart(shiftKey);

        if (shiftKey) {
            if (range[3] < worksheet.records.length - 1) {
                this.downVisible(range, 1, ctrlKey ? 0 : 1);
            }
        } else {
            range[0] = this.stopColumn(range[0], range[1]);
            if (range[1] < worksheet.records.length - 1) {
                this.downVisible(range, 0, ctrlKey ? 0 : 1);
            }
            this.toFirstCell(range);
            range[2] = range[0];
            range[3] = range[1];
        }

        // Nothing moves when onbeforeselection cancels the selection
        if (worksheet.updateSelectionFromCoords(...range) === false) {
            return;
        }

        // Change page
        if (worksheet.options.lazyLoading === true) {
            if (range[1] === worksheet.records.length - 1 || range[3] === worksheet.records.length - 1) {
                worksheet.view.loadPage(-1);
                worksheet.updateSelectionFromCoords(...range);
            } else {
                if (worksheet.view.loadValidation()) {
                    worksheet.updateSelectionFromCoords(...range);
                } else {
                    const item = parseInt((worksheet.tbody.lastChild as HTMLElement).getAttribute('data-y'));
                    if (item - range[3] < 30) {
                        worksheet.view.loadDown();
                        worksheet.updateSelectionFromCoords(...range);
                    }
                }
            }
        } else if (worksheet.options.pagination! > 0) {
            const pageNumber = worksheet.whichPage(range[3]);
            if (pageNumber !== worksheet.view.pageNumber) {
                worksheet.page(pageNumber);
            }
        }

        this.updateScroll(3);
    }

    private leftGet(x: number, y: number) {
        const worksheet = this.worksheet;

        if (worksheet.rowSource) {
            return this.sourceStep(parseInt(x), parseInt(y), -1, 0)[0];
        }

        x = parseInt(x);
        y = parseInt(y);
        for (let i = x - 1; i >= 0; i--) {
            if (this.columnStop(i, y)) {
                if (worksheet.records[y][i].element.getAttribute('data-merged')) {
                    if (worksheet.records[y][i].element === worksheet.records[y][x].element) {
                        continue;
                    }
                }
                x = i;
                break;
            }
        }

        return x;
    }

    private leftVisible(range: Range, group: Corner, direction: Step) {
        const worksheet = this.worksheet;

        let x, y;

        if (group === 0) {
            x = parseInt(range[0]);
            y = parseInt(range[1]);
        } else {
            x = parseInt(range[2]);
            y = parseInt(range[3]);
        }

        if (direction === 0) {
            for (let i = 0; i < x; i++) {
                if (this.columnStop(i, y)) {
                    x = i;
                    break;
                }
            }
        } else {
            x = this.leftGet(x, y);
        }

        if (group === 0) {
            range[0] = x;
            range[1] = y;
        } else {
            range[2] = x;
            range[3] = y;
        }
    }

    left(shiftKey?: boolean, ctrlKey?: boolean) {
        const worksheet = this.worksheet;

        // Without a selection, there is nothing to move
        if (!hasSelection(worksheet)) {
            return;
        }

        // Work out the new range in a copy: the selection changes only when onbeforeselection does not cancel it
        const range = this.moveStart(shiftKey);

        if (shiftKey) {
            if (range[2] > 0) {
                this.leftVisible(range, 1, ctrlKey ? 0 : 1);
            }
        } else {
            if (range[0] > 0) {
                this.leftVisible(range, 0, ctrlKey ? 0 : 1);
            }
            this.toFirstCell(range);
            range[2] = range[0];
            range[3] = range[1];
        }

        // Nothing moves when onbeforeselection cancels the selection
        if (worksheet.updateSelectionFromCoords(...range) === false) {
            return;
        }
        this.updateScroll(0);
    }

    first(shiftKey?: boolean, ctrlKey?: boolean) {
        const worksheet = this.worksheet;

        // Without a selection, there is nothing to move
        if (!hasSelection(worksheet)) {
            return;
        }

        // Work out the new range in a copy: the selection changes only when onbeforeselection does not cancel it
        const range = this.moveStart(shiftKey);

        if (shiftKey) {
            if (ctrlKey) {
                range[3] = 0;
            } else {
                this.leftVisible(range, 1, 0);
            }
        } else {
            if (ctrlKey) {
                range[1] = 0;
            } else {
                this.leftVisible(range, 0, 0);
            }
            this.toFirstCell(range);
            range[2] = range[0];
            range[3] = range[1];
        }

        // Change page
        if (worksheet.options.lazyLoading === true && (range[1] === 0 || range[3] === 0)) {
            worksheet.view.loadPage(0);
        } else if (worksheet.options.pagination! > 0) {
            const pageNumber = worksheet.whichPage(range[3]);
            if (pageNumber !== worksheet.view.pageNumber) {
                worksheet.page(pageNumber);
            }
        }

        worksheet.updateSelectionFromCoords(...range);
        this.updateScroll(1);
    }

    last(shiftKey?: boolean, ctrlKey?: boolean) {
        const worksheet = this.worksheet;

        // Without a selection, there is nothing to move
        if (!hasSelection(worksheet)) {
            return;
        }

        // Work out the new range in a copy: the selection changes only when onbeforeselection does not cancel it
        const range = this.moveStart(shiftKey);

        if (shiftKey) {
            if (ctrlKey) {
                range[3] = worksheet.records.length - 1;
            } else {
                this.rightVisible(range, 1, 0);
            }
        } else {
            if (ctrlKey) {
                range[1] = worksheet.records.length - 1;
            } else {
                this.rightVisible(range, 0, 0);
            }
            this.toFirstCell(range);
            range[2] = range[0];
            range[3] = range[1];
        }

        // Change page
        if (worksheet.options.lazyLoading === true && (range[1] === worksheet.records.length - 1 || range[3] === worksheet.records.length - 1)) {
            worksheet.view.loadPage(-1);
        } else if (worksheet.options.pagination! > 0) {
            const pageNumber = worksheet.whichPage(range[3]);
            if (pageNumber !== worksheet.view.pageNumber) {
                worksheet.page(pageNumber);
            }
        }

        worksheet.updateSelectionFromCoords(...range);
        this.updateScroll(3);
    }

    /**
     * Update scroll position based on the selection
     */
    private updateScroll(direction: 0 | 1 | 2 | 3) {
        const worksheet = this.worksheet;

        // The row source mode scrolls by its layout, because the row of the cell can be outside the window
        if (worksheet.rowSource) {
            worksheet.rowSource.scrollToRow(worksheet.selection.range![3], direction !== 0 && direction !== 1);
            // The column window scrolls by its layout, because the column of the cell can be outside the window
            if (worksheet.rowSource.columns) {
                worksheet.rowSource.columns.scrollToColumn(worksheet.selection.range![2]);
                return;
            }
        }
        if (!worksheet.records[worksheet.selection.range![3]]?.[worksheet.selection.range![2]]) {
            return;
        }

        // Jspreadsheet Container information
        const contentRect = worksheet.content.getBoundingClientRect();
        const x1 = contentRect.left;
        const y1 = contentRect.top;
        const w1 = contentRect.width;
        const h1 = contentRect.height;

        // Direction Left or Up
        const reference = worksheet.records[worksheet.selection.range![3]][worksheet.selection.range![2]].element;

        worksheet.columns.showRange(reference);

        // Reference
        const referenceRect = reference.getBoundingClientRect();
        const x2 = referenceRect.left;
        const y2 = referenceRect.top;
        const w2 = referenceRect.width;
        const h2 = referenceRect.height;

        let x, y;

        // Direction
        if (direction === 0 || direction === 1) {
            x = x2 - x1 + worksheet.content.scrollLeft;
            y = y2 - y1 + worksheet.content.scrollTop - 2;
        } else {
            x = x2 - x1 + worksheet.content.scrollLeft + w2;
            y = y2 - y1 + worksheet.content.scrollTop + h2;
        }

        // The header and the frozen rows stick at the top of the content, so a cell shows only below them
        // The heights and the widths are in grid pixels, and the positions here in screen pixels
        const frozenHeight = toScreen(worksheet, worksheet.rowManager.getFreezeHeight());
        const above = toScreen(worksheet, worksheet.rowManager.getHeaderHeight()) + frozenHeight;
        const top = y2 - y1 + worksheet.content.scrollTop;

        // Top position check
        if (worksheet.rowSource || worksheet.selection.range![3] < worksheet.rowManager.getFreezeCount()) {
            // A frozen row is always in the viewport
        } else if (top >= worksheet.content.scrollTop + above && y < worksheet.content.scrollTop + h1) {
            // In the viewport
        } else if (top < worksheet.content.scrollTop + above) {
            // A cell of the first row after the frozen rows scrolls the content to the top, so all the header rows show
            const first = top <= worksheet.tbody.getBoundingClientRect().top - y1 + worksheet.content.scrollTop + frozenHeight;
            worksheet.content.scrollTop = first ? 0 : top - above;
        } else {
            worksheet.content.scrollTop = y - (h1 - 2);
        }

        // The row numbers and the frozen columns stay at the left of the content, so another cell shows only to the right of
        // them. The table has a border of 1 pixel in the grid.
        const covered = toScreen(worksheet, worksheet.columns.getIndexWidth() + worksheet.columns.getFreezeWidth());
        const left = x2 - x1 + worksheet.content.scrollLeft;
        const atLeft = Math.max(0, left - covered - toScreen(worksheet, 1));

        if (parseInt(reference.getAttribute('data-x')) < worksheet.options.freezeColumns!) {
            // A frozen column is always in the viewport, and so is a merged range that starts in one
        } else if (left < worksheet.content.scrollLeft + covered) {
            worksheet.content.scrollLeft = atLeft;
        } else if (x >= worksheet.content.scrollLeft + w1) {
            // A cell that is wider than the viewport shows its left part
            worksheet.content.scrollLeft = Math.min(atLeft, x - (w1 - 20));
        }
    }
}
