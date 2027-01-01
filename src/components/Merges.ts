import { translate } from '../utils/dictionary.js';
import { getColumnNameFromId, getIdFromColumnName, isCellName } from '../utils/internalHelpers.js';
import type jspreadsheet from '../jspreadsheet';
import type { CellRecord, HistoryCellChange, MergeInfo, Worksheet, WorksheetHistoryRecord } from '../types/internal';
import { mergeProblem } from './RowSource.js';
import { showAlert } from '../utils/dialogs.js';

/** A cell that a merged range covers, with the value that it had before. */
type CoveredCell = { cell: CellRecord; value: jspreadsheet.CellValue };

/**
 * The merged cells of a worksheet. The ranges are in options.mergeCells: the colspan, the rowspan and the td elements
 * that the first cell covers.
 *
 * Each worksheet has one, as worksheet.merges. getMerge, setMerge, replaceMerges, removeMerge and destroyMerge call it,
 * and the moves and inserts of rows and columns ask it which ranges a row or a column is in.
 */
export class Merges {
    readonly worksheet: Worksheet;

    /**
     * The first cells that are in another row, because the first row of their range is hidden or not in the table: the covered cell
     * whose place each one took, and the number of rows from the first row of the range to that row. See place.
     */
    private readonly displaced = new WeakMap<HTMLTableCellElement, { covered: HTMLTableCellElement; offset: number }>();

    /** True when the last call of place found rows that were hidden or not in the table. */
    private partial = false;

    /** The covered cells whose values changed since the last call of updateDependents. */
    private readonly changed: CellRecord[] = [];

    /**
     * The cells of ranges that an insert, a delete, a move or a sort split while clear runs. They lose their values too: a
     * redo empties the range first, and then splits it.
     */
    private readonly split = new Set<CellRecord>();

    /** The cells that got a value while clear runs. */
    private readonly written = new Set<CellRecord>();

    /** The number of calls of clear that run. A handler can merge another range. */
    private clearing = 0;

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    /**
     * Is column merged
     */
    // The moves pass 1 or 0 for insertBefore
    isColMerged(x: number, insertBefore?: boolean | 0 | 1 | null) {
        const worksheet = this.worksheet;

        const cols = [];
        // Remove any merged cells
        if (worksheet.options.mergeCells) {
            for (const [key, [colspan]] of Object.entries(worksheet.options.mergeCells)) {
                const info = getIdFromColumnName(key);
                const x1 = info[0];
                const x2 = info[0] + (colspan > 1 ? colspan - 1 : 0);

                if (insertBefore == null) {
                    if (x1 <= x && x2 >= x) {
                        cols.push(key);
                    }
                } else {
                    if (insertBefore) {
                        if (x1 < x && x2 >= x) {
                            cols.push(key);
                        }
                    } else {
                        if (x1 <= x && x2 > x) {
                            cols.push(key);
                        }
                    }
                }
            }
        }

        return cols;
    }

    /**
     * Is rows merged
     */
    // The moves pass 1 or 0 for insertBefore
    isRowMerged(y: number, insertBefore?: boolean | 0 | 1 | null) {
        const worksheet = this.worksheet;

        const rows = [];
        // Remove any merged cells
        if (worksheet.options.mergeCells) {
            for (const [key, [, rowspan]] of Object.entries(worksheet.options.mergeCells)) {
                const info = getIdFromColumnName(key);
                const y1 = info[1];
                const y2 = info[1] + (rowspan > 1 ? rowspan - 1 : 0);

                if (insertBefore == null) {
                    if (y1 <= y && y2 >= y) {
                        rows.push(key);
                    }
                } else {
                    if (insertBefore) {
                        if (y1 < y && y2 >= y) {
                            rows.push(key);
                        }
                    } else {
                        if (y1 <= y && y2 > y) {
                            rows.push(key);
                        }
                    }
                }
            }
        }

        return rows;
    }

    /**
     * The merged ranges that have a cell in the rows first to last.
     */
    inRows(first: number, last: number) {
        return Object.entries(this.worksheet.options.mergeCells || {})
            .filter(([key, [, rowspan]]) => {
                const y = getIdFromColumnName(key)[1];
                return y <= last && y + Math.max(rowspan, 1) - 1 >= first;
            })
            .map(([key]) => key);
    }

    /**
     * The merged ranges that have a cell in the columns first to last.
     */
    inColumns(first: number, last: number) {
        return Object.entries(this.worksheet.options.mergeCells || {})
            .filter(([key, [colspan]]) => {
                const x = getIdFromColumnName(key)[0];
                return x <= last && x + Math.max(colspan, 1) - 1 >= first;
            })
            .map(([key]) => key);
    }

    /**
     * Update the first cell of a merged range for the columns that are hidden.
     * The record of each cell of a merged range points to the element of the first cell.
     * So the first cell is hidden only when each column of the range is hidden,
     * and its colspan is the number of columns of the range that are not hidden.
     */
    private updateFirstCell(cellName: string) {
        const worksheet = this.worksheet;

        const cell = getIdFromColumnName(cellName);
        const colspan = worksheet.options.mergeCells![cellName][0];

        let visible = 0;
        for (let x = cell[0]; x < cell[0] + colspan; x++) {
            if (worksheet.headers[x].style.display !== 'none') {
                visible++;
            }
        }

        const element = worksheet.records[cell[1]][cell[0]].element;
        if (visible === 0) {
            element.style.display = 'none';
        } else {
            element.style.display = '';
            if (colspan > 1) {
                element.setAttribute('colspan', visible);
            }
        }

        // A first cell in a column with the type hidden shows the range with the options of another column
        if (worksheet.options.columns?.[cell[0]]?.type === 'hidden') {
            worksheet.cells.render(cell[0], cell[1]);
        }
    }

    /**
     * Update the first cell of each merged range that covers one of the columns.
     */
    updateColumns(columns: number[]) {
        const worksheet = this.worksheet;

        if (!worksheet.options.mergeCells) {
            return;
        }

        for (const key of Object.keys(worksheet.options.mergeCells)) {
            const cell = getIdFromColumnName(key);
            const colspan = worksheet.options.mergeCells[key][0];

            for (const column of columns) {
                const x = parseInt(column);
                if (x >= cell[0] && x < cell[0] + colspan) {
                    this.updateFirstCell(key);
                    break;
                }
            }
        }
    }

    /**
     * Calculate the formulas again that read covered cells whose values changed. Call it once after all ranges of a change,
     * because each formula can read the cells of many ranges. No event occurs for these formulas.
     */
    updateDependents() {
        const { formulas, options, records } = this.worksheet;
        if (this.changed.length) {
            // A handler can have moved or deleted the cells
            const cells = this.changed.splice(0).filter((cell) => records[cell.y]?.[cell.x] === cell);
            formulas.showDependents(cells.map(({ x, y }) => getColumnNameFromId([x, y])));
            if (options.footers) {
                formulas.setFooter();
            }
        }
    }

    /**
     * The colspan and the rowspan of the merged range whose first cell is at (x, y). The attributes of the cell count
     * only the columns that are not hidden and the rows that are in the table.
     */
    spanOf(x: number, y: number): [number, number] {
        const merge = this.worksheet.options.mergeCells?.[getColumnNameFromId([x, y])];
        return merge ? [Number(merge[0]) || 1, Number(merge[1]) || 1] : [1, 1];
    }

    /**
     * Put the first cell of each merged range in the first row of the range that shows, with the number of rows of the
     * range that show as its rowspan. With lazy loading, pagination or a filter, the first row of a range can be outside
     * the table while other rows of the range are in it, and hideRow can hide rows of a range. The other cells of the range
     * are hidden, so without this, the later cells of these rows would move under other headers. The first cell changes
     * places with the hidden cell of that row, so each row keeps all its cells. Call it after the rows in the table change
     * or after rows are hidden or shown, before updateTabStop, because a cell that moves loses the focus.
     * @param added - The first cells of the ranges to place, when the other ranges cannot change. Without it, all ranges.
     */
    place(added?: string[]) {
        const worksheet = this.worksheet;
        const merges = worksheet.options.mergeCells;
        // The row source mode merges the part of a range in its window, and calls placeWindow
        if (worksheet.rowSource || !merges) {
            return;
        }
        // When all rows show, each range is in its place, unless the last call left it in another place
        const partial = worksheet.tbody.children.length < worksheet.rows.length || worksheet.rowManager.hides;
        if (!partial && !this.partial) {
            return;
        }
        // The ranges that added leaves out keep their place
        this.partial = partial || (!!added && this.partial);
        for (const name of added || Object.keys(merges)) {
            // An editor that closes for a move can change the ranges
            const merge = worksheet.options.mergeCells![name] as MergeInfo | undefined;
            const [x, y1] = getIdFromColumnName(name);
            const cell = worksheet.records[y1]?.[x]?.element;
            if (!merge?.[2] || merge[1] < 2 || !cell) {
                continue;
            }
            const { offset, count } = this.shownRows(y1, merge[1]);
            this.placeCell(cell, merge, offset, count);
        }
    }

    /**
     * As place, for a range that mergeWindow merged in the row source mode, when rows of the range are hidden.
     * @returns True when the first cell of the range is in another row now.
     */
    placeWindow(cellName: string) {
        const worksheet = this.worksheet;
        const merge = worksheet.options.mergeCells![cellName] as MergeInfo;
        const [x, y1] = getIdFromColumnName(cellName);
        const { offset, count } = this.shownRows(y1, merge[1]);
        if (merge[1] > 1 && count < merge[1]) {
            this.placeCell(worksheet.records[y1][x].element, merge, offset, count);
        }
        return offset > 0;
    }

    /**
     * Place the merged ranges that have one of the rows, after these rows were hidden or shown. The other ranges stay.
     */
    placeRows(rows: number[]) {
        const sorted = [...rows].sort((a, b) => a - b);
        const added = Object.entries(this.worksheet.options.mergeCells || {})
            .filter(([name, [, rowspan]]) => {
                if (!(rowspan > 1)) {
                    return false;
                }
                // The first of the rows from the first row of the range on
                const y = getIdFromColumnName(name)[1];
                let low = 0;
                let high = sorted.length;
                while (low < high) {
                    const middle = (low + high) >> 1;
                    if (sorted[middle] < y) {
                        low = middle + 1;
                    } else {
                        high = middle;
                    }
                }
                return sorted[low] < y + rowspan;
            })
            .map(([name]) => name);
        if (added.length) {
            this.place(added);
        }
    }

    /**
     * The rows from y to y + rowspan - 1 that are in the table and not hidden: their count, and the offset of the first
     * one, or 0 when there is none.
     */
    private shownRows(y: number, rowspan: number) {
        const { rows, tbody } = this.worksheet;
        let offset = 0;
        let count = 0;
        for (let k = 0; k < rowspan; k++) {
            const row = rows[y + k]?.element;
            if (row && row.style.display !== 'none' && (this.worksheet.rowSource || row.parentNode === tbody)) {
                offset = count ? offset : k;
                count++;
            }
        }
        return { offset, count };
    }

    /** Is the first cell of a range in another row than the first row of the range. */
    isDisplaced(cell: HTMLTableCellElement) {
        return this.displaced.has(cell);
    }

    /**
     * Put the first cell of a range offset rows below the first row of the range, with count rows as its rowspan. When no
     * row of the range shows, count is 0, and the cell gets all rows of the range.
     */
    private placeCell(cell: HTMLTableCellElement, merge: MergeInfo, offset: number, count: number) {
        const { editor } = this.worksheet;
        // The editor would lose the focus with its cell, so it closes as when its row leaves the table
        if (offset !== (this.displaced.get(cell)?.offset ?? 0) && editor.isOpen() && editor.cell === cell) {
            try {
                editor.detach();
            } finally {
                // A handler of the save can change the rows and the ranges, or throw an error, which can keep the editor open
                this.placeAgain(cell);
            }
            return;
        }
        this.putCell(cell, merge, offset, count);
    }

    /** Place the ranges as they are now, first the one of a cell, whose editor then does not have to close. */
    private placeAgain(cell: HTMLTableCellElement) {
        const { options, records } = this.worksheet;
        const [x, y] = [Number(cell.getAttribute('data-x')), Number(cell.getAttribute('data-y'))];
        const merge = options.mergeCells?.[getColumnNameFromId([x, y])] as MergeInfo | undefined;
        if (merge?.[2] && merge[1] > 1 && records[y]?.[x]?.element === cell) {
            const { offset, count } = this.shownRows(y, merge[1]);
            this.putCell(cell, merge, offset, count);
        }
        this.place();
    }

    /** As placeCell, when no editor has to close. */
    private putCell(cell: HTMLTableCellElement, merge: MergeInfo, offset: number, count: number) {
        if (offset !== (this.displaced.get(cell)?.offset ?? 0)) {
            this.toFirstRow(cell);
            if (offset > 0) {
                this.toRow(cell, merge, offset);
            }
        }
        cell.setAttribute('rowspan', count || merge[1]);
    }

    /** Put the first cell of a range in the place of the cell that it covers, offset rows below the first row of the range. */
    private toRow(cell: HTMLTableCellElement, merge: MergeInfo, offset: number) {
        // The list of the covered cells leaves out the first cell
        const covered = merge[2]![offset * merge[0] - 1];
        this.swap(cell, covered);
        this.displaced.set(cell, { covered, offset });
    }

    /** Put the first cell of a range back in the first row of the range. */
    private toFirstRow(cell: HTMLTableCellElement) {
        const place = this.displaced.get(cell);
        if (place) {
            this.swap(cell, place.covered);
            this.displaced.delete(cell);
        }
    }

    /** Two cells of different rows change places. */
    private swap(a: HTMLTableCellElement, b: HTMLTableCellElement) {
        const row = a.parentNode!;
        const next = a.nextSibling;
        b.replaceWith(a);
        row.insertBefore(b, next);
    }

    /**
     * Get a merged range, or all of them.
     * @param cellName - The first cell of the range. Without it, the ranges by first cell.
     */
    get(cellName?: string) {
        const worksheet = this.worksheet;

        // The row source mode keeps the merged ranges of the sheet
        if (worksheet.rowSource) {
            const merges = worksheet.rowSource.merges;
            if (cellName) {
                return merges[cellName] ? ([...merges[cellName]] as [number, number]) : null;
            }
            return Object.fromEntries(Object.entries(merges).map(([key, span]) => [key, [...span] as [number, number]]));
        }

        let data: Record<string, [number, number]> | [number, number] | null = {};
        if (cellName) {
            if (worksheet.options.mergeCells?.[cellName]) {
                data = [worksheet.options.mergeCells[cellName][0], worksheet.options.mergeCells[cellName][1]];
            } else {
                data = null;
            }
        } else {
            if (worksheet.options.mergeCells) {
                for (const [key, [colspan, rowspan]] of Object.entries(worksheet.options.mergeCells)) {
                    data[key] = [colspan, rowspan];
                }
            }
        }

        return data;
    }

    /**
     * Merge cells.
     * @param cellName - The first cell of the range. Without it, the highlighted cells.
     * @param colspan - The number of columns.
     * @param rowspan - The number of rows.
     * @param ignoreHistoryAndEvents - Add no history and trigger no event.
     * @param redone - For a redo, the values that the merge wrote before. The other cells keep their values again.
     */
    set(cellName?: string, colspan?: number, rowspan?: number, ignoreHistoryAndEvents?: boolean | 1, redone?: jspreadsheet.CellValue[]): null | undefined {
        const worksheet = this.worksheet;

        // The row source mode keeps the merged ranges of the sheet, with no history entry
        if (worksheet.rowSource) {
            return this.setInRowSource(cellName, colspan, rowspan, ignoreHistoryAndEvents);
        }

        if (!cellName) {
            if (!worksheet.selection.highlighted.length) {
                showAlert(worksheet.parent.config, translate('No cells selected'));
                return null;
            } else {
                // The highlighted items are cell records, not td elements
                const first = worksheet.selection.highlighted[0].element;
                const last = worksheet.selection.highlighted[worksheet.selection.highlighted.length - 1].element;
                const x1 = parseInt(first.getAttribute('data-x'));
                const y1 = parseInt(first.getAttribute('data-y'));
                const x2 = parseInt(last.getAttribute('data-x'));
                const y2 = parseInt(last.getAttribute('data-y'));
                cellName = getColumnNameFromId([x1, y1]);
                colspan = x2 - x1 + 1;
                rowspan = y2 - y1 + 1;
            }
        } else if (typeof cellName !== 'string') {
            return null;
        }

        const test = this.check(cellName, colspan, rowspan);

        if (test) {
            showAlert(worksheet.parent.config, translate(test));
        } else {
            const [x, y] = getIdFromColumnName(cellName);
            const first = worksheet.records[y][x];
            // A missing span becomes 1
            colspan = colspan! > 1 ? colspan! : 1;
            rowspan = rowspan! > 1 ? rowspan! : 1;
            const covered = this.merge(cellName, colspan, rowspan);
            this.place([cellName]);

            // The record comes before the events of the cells that lose their values, because their handlers can change the
            // worksheet
            const emptied: jspreadsheet.CellValue[] = [];
            if (!ignoreHistoryAndEvents) {
                worksheet.history.add({
                    action: 'setMerge',
                    column: cellName,
                    colspan,
                    rowspan,
                    data: covered.map(({ value }) => value),
                    emptied,
                });
            }
            this.clear(covered, emptied, redone);
            const merged = this.getMerged([first]);

            this.updateDependents();
            if (Object.keys(merged).length) {
                worksheet.selection.update(first.element);
            }

            if (!ignoreHistoryAndEvents && Object.keys(merged).length) {
                worksheet.dispatch('onmerge', worksheet, merged);
            }
        }
    }

    /**
     * setMerge in the row source mode: the range of the selection, or of the arguments, goes into the merged ranges of the
     * source. The same checks as in the other modes refuse a range of one cell and a range that crosses another range.
     */
    private setInRowSource(cellName: string | undefined, colspan: number | undefined, rowspan: number | undefined, ignoreEvents?: boolean | 1) {
        const worksheet = this.worksheet;
        const source = worksheet.rowSource!;
        let x1: number, y1: number, x2: number, y2: number;
        if (!cellName) {
            const bounds = worksheet.selection.bounds;
            if (!worksheet.selection.range || !bounds) {
                showAlert(worksheet.parent.config, translate('No cells selected'));
                return null;
            }
            [x1, y1, x2, y2] = bounds;
            cellName = getColumnNameFromId([x1, y1]);
        } else if (typeof cellName !== 'string') {
            return null;
        } else {
            // A missing span, or a span below 1, is one cell, as in the other modes
            colspan = Number.isInteger(colspan) && colspan! > 1 ? colspan! : 1;
            rowspan = Number.isInteger(rowspan) && rowspan! > 1 ? rowspan! : 1;
            [x1, y1] = getIdFromColumnName(cellName);
            x2 = x1 + colspan - 1;
            y2 = y1 + rowspan - 1;
        }
        if (source.merges[cellName]) {
            showAlert(worksheet.parent.config, translate('Cell already merged'));
            return;
        }
        // A name that is not a cell name, one cell, or a range outside the sheet
        const problem = mergeProblem(cellName, [x2 - x1 + 1, y2 - y1 + 1], worksheet.headers.length, source.count);
        if (problem) {
            showAlert(worksheet.parent.config, translate(problem));
            return;
        }
        if (source.mergesIn(y1, y2).some((range) => range.x1 <= x2 && range.x2 >= x1)) {
            showAlert(worksheet.parent.config, translate('There is a conflict with another merged cell'));
            return;
        }
        const span: [number, number] = [x2 - x1 + 1, y2 - y1 + 1];
        source.replaceMerges({ ...source.merges, [cellName]: span });
        // The first cell of the new range is selected, as in the other modes
        this.settleSelection({ [cellName]: span }, {}, [x1, y1]);
        if (!ignoreEvents) {
            worksheet.dispatch('onmerge', worksheet, { [cellName]: span });
        }
    }

    /**
     * After a change of the merged ranges in the row source mode, or after an undo merges ranges again: an editor in a
     * cell that a new range hides closes without a save, and the selection and the tab stop leave the hidden cells, as in
     * replace for the other modes.
     * @param select - A cell to select in all cases, as setMerge does.
     */
    private settleSelection(added: Record<string, [number, number]>, removed: Record<string, [number, number]>, select?: [number, number]) {
        const worksheet = this.worksheet;
        function hides(ranges: Record<string, [number, number]>, x: number, y: number, first: boolean) {
            return Object.entries(ranges).find(([name, [colspan, rowspan]]) => {
                const [left, top] = getIdFromColumnName(name);
                return x >= left && x < left + colspan && y >= top && y < top + rowspan && (first || x !== left || y !== top);
            });
        }
        const editor = worksheet.editor;
        if (editor.isOpen() && hides(added, editor.x, editor.y, false)) {
            worksheet.closeEditor(editor.cell, false);
        }
        const range = worksheet.selection.range;
        if (!range && !select) {
            this.settleTabStop(added);
            return;
        }
        const [x, y] = select || [Number(range![0]), Number(range![1])];
        const hiding = select ? [getColumnNameFromId(select)] : hides(added, x, y, false);
        let selected = false;
        if (hiding) {
            const [left, top] = getIdFromColumnName(hiding[0]);
            selected = worksheet.selection.updateFromCoords(left, top, left, top) !== false;
        } else if (hides(removed, x, y, true)) {
            // A removed range shows its cells again, so the selection is set again on the cells that show
            selected = worksheet.selection.updateFromCoords(range![0], range![1], range![2], range![3]) !== false;
        }
        // A handler can cancel the selection. The tab stop then leaves the hidden cell. A row outside the window gets it later.
        if (!selected && (hiding || Object.keys(removed).length) && worksheet.rows[range ? Number(range[1]) : y]) {
            worksheet.selection.updateTabStop();
        } else {
            // A selected cell outside the window does not take the tab stop, so the active cell can still be hidden
            this.settleTabStop(added);
        }
    }

    /**
     * The active cell can differ from the selected cell, for example after resetSelection, or when the selected row is
     * outside the window. A new range that hides it gives the tab stop to a visible cell.
     */
    private settleTabStop(added: Record<string, [number, number]>) {
        const active = this.worksheet.selection.activeCell;
        if (Object.keys(added).length && active?.style.display === 'none') {
            this.worksheet.selection.updateTabStop();
        }
    }

    /**
     * Why a range cannot be merged, or false when it can. The first cell of a range of the options can be merged once.
     */
    private check(cellName: string, colspan: number | undefined, rowspan: number | undefined) {
        const worksheet = this.worksheet;

        const cell = getIdFromColumnName(cellName);

        // A range that goes past the last row or column
        const [lastColumn, lastRow] = [cell[0] + Math.max(Number(colspan) || 1, 1) - 1, cell[1] + Math.max(Number(rowspan) || 1, 1) - 1];
        if (!worksheet.records[lastRow]?.[lastColumn]) {
            return 'Invalid merged properties';
        }

        if (worksheet.options.mergeCells?.[cellName]) {
            if (worksheet.records[cell[1]][cell[0]].element.getAttribute('data-merged')) {
                return 'Cell already merged';
            }
        } else if ((!colspan || colspan < 2) && (!rowspan || rowspan < 2)) {
            return 'Invalid merged properties';
        } else {
            // A missing span is one cell
            for (let j = cell[1]; j < cell[1] + (rowspan || 1); j++) {
                for (let i = cell[0]; i < cell[0] + (colspan || 1); i++) {
                    if (worksheet.records[j][i].element.getAttribute('data-merged')) {
                        return 'There is a conflict with another merged cell';
                    }
                }
            }
        }

        return false;
    }

    /**
     * Merge a range that check accepted, without a history entry, an event or a change of the selection. The other cells
     * of the range keep their values, which clear removes.
     * @returns The other cells of the range with their values.
     */
    private merge(cellName: string, colspan: number, rowspan: number) {
        const worksheet = this.worksheet;

        const cell = getIdFromColumnName(cellName);

        // The editor of a cell that the range hides loses its cell, so it closes without a save. The row source mode closes
        // it for its own ranges, because a window has only a part of them.
        const editor = worksheet.editor;
        if (
            !worksheet.rowSource &&
            editor?.isOpen() &&
            editor.x >= cell[0] &&
            editor.x < cell[0] + colspan &&
            editor.y >= cell[1] &&
            editor.y < cell[1] + rowspan &&
            (editor.x !== cell[0] || editor.y !== cell[1])
        ) {
            worksheet.closeEditor(editor.cell, false);
        }

        // Add property
        if (colspan > 1) {
            worksheet.records[cell[1]][cell[0]].element.setAttribute('colspan', colspan);
        }
        if (rowspan > 1) {
            worksheet.records[cell[1]][cell[0]].element.setAttribute('rowspan', rowspan);
        }
        // Keep links to the existing nodes
        if (!worksheet.options.mergeCells) {
            worksheet.options.mergeCells = {};
        }

        // The public typings have only colspan and rowspan
        (worksheet.options.mergeCells as Record<string, MergeInfo>)[cellName] = [colspan, rowspan, []];
        // Mark cell as merged
        worksheet.records[cell[1]][cell[0]].element.setAttribute('data-merged', 'true');
        // Overflow
        worksheet.records[cell[1]][cell[0]].element.style.overflow = 'hidden';
        const covered: CoveredCell[] = [];
        // Adjust the nodes
        for (let y = cell[1]; y < cell[1] + rowspan; y++) {
            for (let x = cell[0]; x < cell[0] + colspan; x++) {
                if (!(cell[0] === x && cell[1] === y)) {
                    covered.push({ cell: worksheet.records[y][x], value: worksheet.options.data[y][x] });
                    this.split.delete(worksheet.records[y][x]);
                    (worksheet.options.mergeCells[cellName] as MergeInfo)[2]!.push(worksheet.records[y][x].element);
                    worksheet.records[y][x].element.style.display = 'none';
                    worksheet.records[y][x].element = worksheet.records[cell[1]][cell[0]].element;
                }
            }
        }
        // A column of the range can be hidden
        this.updateFirstCell(cellName);

        // The row source mode places the parts of a range with its window
        const freezeColumns = worksheet.options.freezeColumns!;
        if (cell[0] < freezeColumns && cell[0] + colspan > freezeColumns && !worksheet.rowSource) {
            worksheet.columns.schedulePlace('all');
        }

        return covered;
    }

    /**
     * Remove the values of the cells that merge covered. A handler of their events can change the worksheet: a value that it
     * changed stays, and so does the value of a cell that no range covers any more, for example after an undo of the merge.
     * @param covered - The cells.
     * @param emptied - Gets the new value of each cell, at the index of the cell: an empty text, or false in a checkbox column.
     * @param redone - For a redo, the values that the cells get. A cell without one keeps its value.
     */
    private clear(covered: CoveredCell[], emptied: jspreadsheet.CellValue[] = [], redone?: jspreadsheet.CellValue[]) {
        const { worksheet } = this;
        this.clearing++;
        try {
            for (const [i, { cell, value }] of covered.entries()) {
                const isCovered = () => this.isCovered(cell, value);
                if (isCovered() && (!redone || i in redone)) {
                    // After onbeforechange, whose handler can calculate the formulas
                    const keep = (record: HistoryCellChange) => {
                        emptied[i] = worksheet.options.data[record.y][record.x];
                        if (value != null && value !== '') {
                            this.changed.push(cell);
                        }
                    };
                    // The cell on the left can be in another new range, which hides the text that is too long
                    const left = worksheet.records[cell.y][cell.x - 1]?.element;
                    const overflow = left !== cell.element && left?.hasAttribute('data-merged') ? left.style.overflow : null;
                    worksheet.cells.update(cell.x, cell.y, redone?.[i] ?? '', true, keep, isCovered);
                    if (overflow !== null) {
                        left.style.overflow = overflow;
                    }
                }
            }
        } finally {
            this.clearing--;
            if (!this.clearing) {
                this.split.clear();
                this.written.clear();
            }
        }
    }

    /** Whether clear still has to remove the value of a cell. */
    private isCovered(cell: CellRecord, value: jspreadsheet.CellValue) {
        const { options, records } = this.worksheet;
        const { x, y } = cell;
        if (records[y]?.[x] !== cell || (!this.split.has(cell) && this.ownElement(x, y) === null)) {
            return false;
        }
        // Without a write, only the references of its formula can have changed
        return !this.written.has(cell) || Object.is(options.data[y][x], value);
    }

    /** Keep that a cell got another value, which clear must not remove. */
    noteWrite(cell: CellRecord) {
        if (this.clearing) {
            this.written.add(cell);
        }
    }

    /**
     * Merge the ranges of new data, which checkMerges accepted, without a history entry or a change of the selection. All
     * ranges are merged before the first event, because a handler can insert or delete rows.
     */
    build(merges: Record<string, [number, number]>) {
        const covered: CoveredCell[] = [];
        for (const [cellName, [colspan, rowspan]] of Object.entries(merges)) {
            for (const cell of this.merge(cellName, colspan, rowspan)) {
                covered.push(cell);
            }
        }
        // The rows of a page can hold only the later rows of a range
        this.place();
        this.clear(covered);
        this.updateDependents();
    }

    /**
     * Undo a setMerge. An action without a history record, such as removeMerge, can have removed or replaced the range since. Then
     * the cells get their values back that still have the value of the merge.
     */
    undoMerge({ column: cellName, colspan, rowspan, data, emptied }: Extract<WorksheetHistoryRecord, { action: 'setMerge' }>) {
        const { worksheet } = this;
        const range = worksheet.options.mergeCells?.[cellName];
        if (range?.[0] === colspan && range?.[1] === rowspan) {
            worksheet.removeMerge(cellName, data);
            return;
        }
        if (range) {
            worksheet.removeMerge(cellName);
        }
        const [x1, y1] = getIdFromColumnName(cellName);
        for (const [i, value] of data.entries()) {
            const x = x1 + ((i + 1) % colspan);
            const y = y1 + Math.floor((i + 1) / colspan);
            const cell = worksheet.records[y]?.[x];
            const isSame = i in emptied && !Object.is(value, emptied[i]) && Object.is(worksheet.options.data[y]?.[x], emptied[i]);
            if (cell && isSame && !this.ownElement(x, y)) {
                this.changed.push(cell);
                worksheet.cells.update(x, y, value, true);
            }
        }
        this.updateDependents();
    }

    /** The merged ranges that have one of the cells as their first cell, for the events. */
    private getMerged(cells: CellRecord[]) {
        const merged: Record<string, [number, number]> = {};
        for (const cell of cells) {
            const { x, y } = cell;
            const name = getColumnNameFromId([x, y]);
            const range = this.worksheet.records[y]?.[x] === cell && this.worksheet.options.mergeCells?.[name];
            if (range) {
                merged[name] = [range[0], range[1]];
            }
        }
        return merged;
    }

    /**
     * Merge a range of the rows that the row source mode shows, as the table shows it: no value, history, event or
     * selection changes. A range that crosses another range of the table does not merge.
     * @returns True when the range merged.
     */
    mergeWindow(cellName: string, colspan: number, rowspan: number) {
        const worksheet = this.worksheet;
        const [x1, y1] = getIdFromColumnName(cellName);
        for (let y = y1; y < y1 + rowspan; y++) {
            for (let x = x1; x < x1 + colspan; x++) {
                if (!worksheet.records[y]?.[x] || worksheet.records[y][x].element.getAttribute('data-merged')) {
                    return false;
                }
            }
        }
        this.merge(cellName, colspan, rowspan);
        return true;
    }

    /**
     * Split a range that mergeWindow merged, and remove it from the merged ranges of the table, with no event.
     */
    unmergeWindow(cellName: string) {
        if (this.worksheet.options.mergeCells?.[cellName]) {
            this.unmerge(cellName);
            this.forget(cellName);
        }
    }

    /**
     * Split a merged range.
     * @param cellName - The first cell of the range.
     * @param data - The values of the other cells of the range, which the history kept.
     * @param keepOptions - Keep the range in the options.
     * @param keepSelection - Do not select the former range. An insert, a delete, a move or a sort that crosses the range
     * keeps the selection of the user: an insert, a delete or a move moves it with the cells, a sort keeps its position.
     */
    remove(cellName: string, data?: jspreadsheet.CellValue[] | null, keepOptions?: boolean, keepSelection?: boolean) {
        const worksheet = this.worksheet;

        if (worksheet.rowSource) {
            const merges = { ...worksheet.rowSource.merges };
            if (merges[cellName]) {
                const beforeMerges = { [cellName]: merges[cellName] };
                const [x, y] = getIdFromColumnName(cellName);
                const [colspan, rowspan] = merges[cellName];
                delete merges[cellName];
                worksheet.rowSource.replaceMerges(merges);
                // As in the other modes, the selection holds the former range. The actions that keep the selection do
                // not run in this mode.
                worksheet.selection.updateFromCoords(x, y, x + colspan - 1, y + rowspan - 1);
                worksheet.dispatch('onunmerge', worksheet, cellName, beforeMerges);
            }
            return;
        }

        if (worksheet.options.mergeCells?.[cellName]) {
            const beforeMerges = { [cellName]: worksheet.options.mergeCells[cellName] };
            const cell = getIdFromColumnName(cellName);
            const [colspan, rowspan] = worksheet.options.mergeCells[cellName];

            this.unmerge(cellName, data);
            this.updateDependents();

            // Update selection. The selection events still see the range.
            if (!keepSelection) {
                worksheet.selection.update(
                    worksheet.records[cell[1]][cell[0]].element,
                    worksheet.records[cell[1] + rowspan - 1][cell[0] + colspan - 1].element
                );
            }

            this.forget(cellName, keepOptions);

            // The first cell goes back to its first row, which can be outside the table, so it loses the focus
            worksheet.selection.updateTabStop();

            worksheet.dispatch('onunmerge', worksheet, cellName, beforeMerges);
        }
    }

    /**
     * Split the merged ranges that an insert, a delete or a move crosses, as removeMerge does, but keep the selection.
     * @returns The spans of the ranges by first cell, for the history, or undefined when there are none.
     */
    removeCrossed(cellNames: string[]) {
        const mergeCells = this.worksheet.options.mergeCells;
        if (!cellNames.length || !mergeCells) {
            return undefined;
        }
        const removed: Record<string, [number, number]> = {};
        for (const cellName of cellNames) {
            const [colspan, rowspan] = mergeCells[cellName];
            removed[cellName] = [colspan, rowspan];
            this.noteSplit(cellName);
            this.remove(cellName, undefined, false, true);
        }
        return removed;
    }

    /** While clear runs, keep the cells of a range that an action or its redo splits. */
    private noteSplit(cellName: string) {
        if (!this.clearing) {
            return;
        }
        const [x, y] = getIdFromColumnName(cellName);
        const [colspan, rowspan] = this.worksheet.options.mergeCells![cellName];
        for (const row of this.worksheet.records.slice(y, y + rowspan)) {
            for (const cell of row.slice(x, x + colspan)) {
                this.split.add(cell);
            }
        }
    }

    /**
     * Split again the ranges that removeCrossed gave, before a redo of the action. No event, history entry or change of
     * the selection.
     */
    dropCrossed(removed: Record<string, [number, number]>) {
        for (const cellName of Object.keys(removed)) {
            if (this.worksheet.options.mergeCells?.[cellName]) {
                this.noteSplit(cellName);
                this.unmerge(cellName);
                this.forget(cellName);
            }
        }
    }

    /**
     * Merge again the ranges that removeCrossed gave, after an undo of the action. The other cells keep their values, as
     * the split left them. No event or history entry. An editor in a hidden cell closes without a save, and a selection
     * that starts in a hidden cell goes to the first cell of its range.
     */
    restoreCrossed(removed: Record<string, [number, number]>) {
        // replaceMerges has no history entry, so a range that it made can have the place of one of these ranges now
        const free: Record<string, [number, number]> = {};
        for (const [cellName, [colspan, rowspan]] of Object.entries(removed)) {
            // One after the other, because a handler can have merged a part of a range that waited for the end of the undo
            if (!this.check(cellName, colspan, rowspan)) {
                this.merge(cellName, colspan, rowspan);
                free[cellName] = [colspan, rowspan];
            }
        }
        this.place(Object.keys(free));
        this.settleSelection(free, {});
    }

    /**
     * Split a merged range in the table, without an event or a change of the selection. The range stays in the options
     * until forget removes it.
     * @param cellName - The first cell of the range.
     * @param data - The values of the other cells of the range, which the history kept.
     */
    private unmerge(cellName: string, data?: jspreadsheet.CellValue[] | null) {
        const worksheet = this.worksheet;

        const cell = getIdFromColumnName(cellName);
        this.toFirstRow(worksheet.records[cell[1]][cell[0]].element);
        worksheet.records[cell[1]][cell[0]].element.removeAttribute('colspan');
        worksheet.records[cell[1]][cell[0]].element.removeAttribute('rowspan');
        worksheet.records[cell[1]][cell[0]].element.removeAttribute('data-merged');
        worksheet.columns.clip(worksheet.records[cell[1]][cell[0]].element, 0);
        // Each cell is visible when its column is visible
        worksheet.records[cell[1]][cell[0]].element.style.display = worksheet.headers[cell[0]].style.display === 'none' ? 'none' : '';
        // A range that ended at the last frozen column had its line
        const frozenLast = worksheet.headers[cell[0]].classList.contains('jss_freezed_last');
        worksheet.records[cell[1]][cell[0]].element.classList.toggle('jss_freezed_last', frozenLast);
        const info = worksheet.options.mergeCells![cellName] as MergeInfo;
        const freezeColumns = worksheet.options.freezeColumns!;

        let index = 0;

        for (let j = 0; j < info[1]; j++) {
            for (let i = 0; i < info[0]; i++) {
                if (j > 0 || i > 0) {
                    const covered = info[2]![index];
                    const header = worksheet.headers[cell[0] + i];
                    worksheet.records[cell[1] + j][cell[0] + i].element = covered;
                    covered.style.display = header.style.display === 'none' ? 'none' : '';
                    // The number of frozen columns can have changed since the merge
                    covered.classList.toggle('jss_freezed_last', header.classList.contains('jss_freezed_last'));
                    if (cell[0] + i >= freezeColumns) {
                        covered.classList.remove('jss_freezed');
                        covered.style.left = '';
                    }
                    // Recover data
                    const value = data?.[index];
                    if (value != null && value !== '') {
                        this.changed.push(worksheet.records[cell[1] + j][cell[0] + i]);
                        // Also in a read-only cell, which the merge emptied too
                        worksheet.cells.update(cell[0] + i, cell[1] + j, value, true);
                    }
                    index++;
                }
            }
        }

        // The cells that the range covered get the place of their frozen columns again. The row source mode places them with
        // its window.
        if (cell[0] < freezeColumns && !worksheet.rowSource) {
            worksheet.columns.schedulePlace('all');
        }
    }

    /** The merged range that holds cell (x, y), as its first and its last column and row: [x1, y1, x2, y2]. Or null. */
    rangeOf(x: number, y: number): [number, number, number, number] | null {
        const { options, records, rowSource } = this.worksheet;
        if (rowSource) {
            return rowSource.mergeAt(x, y);
        }
        // The record of a covered cell has the element of the first cell of its range
        const element = records[y]?.[x]?.element;
        if (!element?.getAttribute('data-merged')) {
            return null;
        }
        const x1 = Number(element.getAttribute('data-x'));
        const y1 = Number(element.getAttribute('data-y'));
        const merge = options.mergeCells?.[getColumnNameFromId([x1, y1])];
        return merge ? [x1, y1, x1 + merge[0] - 1, y1 + merge[1] - 1] : null;
    }

    /**
     * Whether a merged range covers the cells of column x, as a function of the row. Before the cells of new data are created
     * too, when only the options have the ranges.
     */
    coveredRows(x: number): (y: number) => boolean {
        const { options, rowSource } = this.worksheet;
        if (rowSource) {
            return (y) => {
                const range = rowSource.mergeAt(x, y);
                return !!range && (range[0] !== x || range[1] !== y);
            };
        }
        const covered = new Set<number>();
        for (const [name, [colspan, rowspan]] of Object.entries((options.mergeCells || {}) as Record<string, MergeInfo>)) {
            const [x1, y1] = getIdFromColumnName(name);
            if (x >= x1 && x < x1 + colspan) {
                const end = Math.min(y1 + rowspan, options.data.length);
                for (let y = x === x1 ? y1 + 1 : y1; y < end; y++) {
                    covered.add(y);
                }
            }
        }
        return (y) => covered.has(y);
    }

    /**
     * The own element of a cell that a merged range covers, which shows again when the range splits. The record of the cell
     * has the first cell of the range. Null for all other cells.
     */
    ownElement(x: number, y: number) {
        // The record of a covered cell has the element of the first cell of its range
        const shown = this.worksheet.records[y][x].element;
        const x1 = Number(shown.getAttribute('data-x'));
        const y1 = Number(shown.getAttribute('data-y'));
        if (x1 === x && y1 === y) {
            return null;
        }
        const merge = (this.worksheet.options.mergeCells as Record<string, MergeInfo> | undefined)?.[getColumnNameFromId([x1, y1])];
        return merge?.[2]?.[(y - y1) * merge[0] + x - x1 - 1] ?? null;
    }

    /**
     * After a split: remove the range from the options, and show a first cell in a column with the type hidden with the
     * options of its own column again.
     */
    private forget(cellName: string, keepOptions?: boolean) {
        const worksheet = this.worksheet;

        const cell = getIdFromColumnName(cellName);

        if (!keepOptions) {
            delete worksheet.options.mergeCells![cellName];
        }

        if (worksheet.options.columns?.[cell[0]]?.type === 'hidden') {
            worksheet.cells.render(cell[0], cell[1]);
        }
    }

    /**
     * Make the merged ranges equal to merges. The ranges that do not change stay. No dialog or history entry. A new range
     * that hides the selected cell selects its first cell. The method checks the form of each entry before it changes a
     * range, because the entries can come from a server.
     * @returns The first cells of the ranges that cannot be merged.
     */
    replace(merges: Record<string, [number, number]>) {
        const worksheet = this.worksheet;

        // The row source mode keeps the merged ranges of the sheet, and merges the part in its window
        if (worksheet.rowSource && merges && typeof merges === 'object' && !Array.isArray(merges)) {
            const source = worksheet.rowSource;
            const before = source.merges;
            const refused = source.replaceMerges(merges);
            const after = source.merges;
            const added = Object.fromEntries(Object.entries(after).filter(([name, span]) => before[name]?.[0] !== span[0] || before[name]?.[1] !== span[1]));
            const removed = Object.fromEntries(Object.entries(before).filter(([name, span]) => after[name]?.[0] !== span[0] || after[name]?.[1] !== span[1]));
            // The order of the other modes: the selection moves, then onunmerge for each range that goes, and onmerge once for the new ranges
            this.settleSelection(added, removed);
            for (const [name, span] of Object.entries(removed)) {
                worksheet.dispatch('onunmerge', worksheet, name, { [name]: span });
            }
            if (Object.keys(added).length) {
                worksheet.dispatch('onmerge', worksheet, added);
            }
            return refused;
        }

        if (!merges || typeof merges !== 'object' || Array.isArray(merges)) {
            throw new TypeError('replaceMerges needs an object of ranges');
        }

        // A range of the options that the build did not merge has no list of cells: it is not merged
        const current = (worksheet.options.mergeCells || {}) as Record<string, MergeInfo>;
        for (const cellName of Object.keys(current)) {
            if (!Array.isArray(current[cellName][2])) {
                delete current[cellName];
            }
        }

        const refused: string[] = [];
        const wanted: [string, number, number][] = [];
        for (const [cellName, spans] of Object.entries(merges as Record<string, unknown>)) {
            const valid =
                isCellName(cellName) &&
                Array.isArray(spans) &&
                spans.length === 2 &&
                spans.every((span) => Number.isInteger(span) && span > 0) &&
                spans[0] * spans[1] > 1;
            if (valid) {
                wanted.push([cellName, spans[0], spans[1]]);
            } else {
                refused.push(cellName);
            }
        }

        const spans = new Map(wanted.map(([cellName, colspan, rowspan]) => [cellName, [colspan, rowspan]]));
        const removed: string[] = [];
        for (const cellName of Object.keys(current)) {
            const target = spans.get(cellName);
            if (target?.[0] !== current[cellName][0] || target[1] !== current[cellName][1]) {
                removed.push(cellName);
            }
        }
        const beforeMerges = removed.map((cellName) => ({ [cellName]: [current[cellName][0], current[cellName][1]] as [number, number] }));
        for (const cellName of removed) {
            this.unmerge(cellName);
            this.forget(cellName);
        }

        const firsts: CellRecord[] = [];
        const covered: CoveredCell[] = [];
        for (const [cellName, colspan, rowspan] of wanted) {
            if (Object.hasOwn(current, cellName)) {
                continue;
            }
            const cell = getIdFromColumnName(cellName);
            if (cell[1] + rowspan > worksheet.records.length || cell[0] + colspan > worksheet.headers.length || this.check(cellName, colspan, rowspan)) {
                refused.push(cellName);
                continue;
            }

            // A call with all cells as arguments would be too large
            for (const item of this.merge(cellName, colspan, rowspan)) {
                covered.push(item);
            }
            firsts.push(worksheet.records[cell[1]][cell[0]]);
        }
        this.place(Object.keys(this.getMerged(firsts)));
        this.clear(covered);
        this.updateDependents();
        const added = this.getMerged(firsts);

        // The selection starts in its first selected cell, also when the user selected from the bottom right
        const range = worksheet.selection.range;
        function contains(cellName: string, colspan: number, rowspan: number, x: number, y: number) {
            const [left, top] = getIdFromColumnName(cellName);
            return x >= left && x < left + colspan && y >= top && y < top + rowspan;
        }
        if (range) {
            const [x, y] = [Number(range[0]), Number(range[1])];
            const hiding = Object.entries(added).find(
                ([cellName, [colspan, rowspan]]) => contains(cellName, colspan, rowspan, x, y) && cellName !== getColumnNameFromId([x, y])
            );
            if (hiding) {
                // A new range that hides the selected cell selects its first cell, as setMerge does
                const [left, top] = getIdFromColumnName(hiding[0]);
                worksheet.selection.updateFromCoords(left, top, left, top);
            } else if (
                beforeMerges.some((before) => Object.entries(before).some(([cellName, [colspan, rowspan]]) => contains(cellName, colspan, rowspan, x, y)))
            ) {
                // A removed range shows its cells again, so the selection is set again on the cells that show
                worksheet.selection.updateFromCoords(range[0], range[1], range[2], range[3]);
            }
        }
        // The tab stop can be in a cell that a new range hides, also when a handler cancels the selection, or in a row outside
        // the table
        if (removed.length || Object.keys(added).length) {
            worksheet.selection.updateTabStop();
        }

        removed.forEach((cellName, k) => {
            worksheet.dispatch('onunmerge', worksheet, cellName, beforeMerges[k]);
        });
        if (Object.keys(added).length) {
            worksheet.dispatch('onmerge', worksheet, added);
        }

        return refused;
    }

    /**
     * Remove all merged cells
     * @param keepOptions - Keep the ranges in the options.
     */
    destroy(keepOptions?: boolean) {
        const worksheet = this.worksheet;

        // The row source mode removes the merged ranges of the sheet
        if (worksheet.rowSource) {
            const before = worksheet.rowSource.merges;
            worksheet.rowSource.replaceMerges({});
            this.settleSelection({}, before);
            for (const [key, span] of Object.entries(before)) {
                worksheet.dispatch('onunmerge', worksheet, key, { [key]: span });
            }
            return;
        }

        // Remove any merged cells
        if (worksheet.options.mergeCells) {
            for (const key of Object.keys(worksheet.options.mergeCells)) {
                this.remove(key, null, keepOptions);
            }
        }
    }
}
