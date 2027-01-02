import { translate } from '../utils/dictionary.js';
import { getColumnName } from '../utils/helpers.js';
import { findLeft, getIdFromColumnName, injectArray, toNumber } from '../utils/internalHelpers.js';
import { setHeaderRole } from './Accessibility.js';
import type jspreadsheet from '../jspreadsheet';
import type { ColumnFilter, NestedColumn, Worksheet, WorksheetHistoryRecord } from '../types/internal';
import type { DropdownElement } from '../utils/dropdown.js';
import { clippedWidth, isRendered, markClippedLines } from '../utils/position.js';
import { toGrid, toScreen } from '../utils/zoom.js';
import { forEachRecordRow } from './RowSource.js';
import { askConfirm } from '../utils/dialogs.js';
import { applyQuietly } from '../utils/quiet.js';
import { getCellHtml, keepOwnName } from '../utils/inputNames.js';

/** Check if a merged range starts in the frozen columns and ends in the others. */
function hasCrossing(ranges: Worksheet['options']['mergeCells'], freezeColumns: number) {
    return Object.entries(ranges ?? {}).some(([name, [colspan]]) => {
        const x = getIdFromColumnName(name)[0];
        return x < freezeColumns && x + Number(colspan) > freezeColumns;
    });
}

/**
 * A width is given when it is not undefined, null, empty or NaN. A width of 0 is given.
 */
function given<T>(width: T | undefined | null | ''): width is T {
    return width !== undefined && width !== null && width !== '' && !Number.isNaN(width);
}

/** The number of columns that the colspan of a nested header counts. */
function countShown(columns: jspreadsheet.Column[]) {
    return columns.filter(({ type }) => type !== 'hidden').length;
}

/** A nested header in the table: its row, its first column and the column after its last column. */
type NestedPlace = Omit<NestedColumn, 'later'> & { first: number; end: number };

/**
 * The columns of a worksheet: it counts them, creates their headers, inserts, moves, deletes, hides and shows them, gets
 * and sets their widths, their titles and their data, and places the frozen columns.
 *
 * Each worksheet has one, as worksheet.columns. insertColumn, moveColumn, deleteColumn, getWidth, setWidth, showColumn,
 * hideColumn, getColumnData, setColumnData, getHeader, getHeaders and setHeader call it.
 */
export class Columns {
    readonly worksheet: Worksheet;

    /** The cells of the nested headers, the filters and the footers that placeHeadAndFoot placed. */
    private placed = new Set<HTMLElement>();

    /** What schedulePlace places at the end of the task: the nested headers, or also all cells of the frozen columns. */
    private scheduled: 'nested' | 'all' | null = null;

    /** The scroll position to the side of the last placement of the frozen columns, in screen pixels. */
    private placedAt = 0;

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    count() {
        const worksheet = this.worksheet;

        let numberOfColumns = worksheet.options.columns?.length || 0;

        if (typeof worksheet.options.data?.[0] !== 'undefined') {
            // Data keys
            const keys = Object.keys(worksheet.options.data[0]);

            if (keys.length > numberOfColumns) {
                numberOfColumns = keys.length;
            }
        }

        if (worksheet.options.minDimensions && worksheet.options.minDimensions[0] > numberOfColumns) {
            numberOfColumns = worksheet.options.minDimensions[0];
        }

        return numberOfColumns;
    }

    createHeader(colNumber: number) {
        const worksheet = this.worksheet;

        // Create col global control
        const colWidth = this.givenWidth(colNumber);
        const colAlign = worksheet.options.columns?.[colNumber]?.align || worksheet.options.defaultColAlign || 'center';

        // Create header cell
        worksheet.headers[colNumber] = document.createElement('td');
        worksheet.headers[colNumber].textContent = worksheet.options.columns?.[colNumber]?.title || getColumnName(colNumber);

        worksheet.headers[colNumber].setAttribute('data-x', colNumber);
        setHeaderRole(worksheet.headers[colNumber], colNumber);
        worksheet.headers[colNumber].style.textAlign = colAlign;
        if (worksheet.options.columns?.[colNumber]?.title) {
            worksheet.headers[colNumber].setAttribute('title', worksheet.headers[colNumber].innerText);
        }
        // id is not in the public typings of a column
        if (worksheet.options.columns?.[colNumber]?.id) {
            worksheet.headers[colNumber].setAttribute('id', worksheet.options.columns[colNumber].id);
        }

        // Width control
        const colElement = document.createElement('col');
        colElement.setAttribute('width', colWidth);

        worksheet.cols[colNumber] = {
            colElement,
            x: colNumber,
        };

        // Hidden column
        if (worksheet.options.columns?.[colNumber]?.type === 'hidden') {
            worksheet.headers[colNumber].style.display = 'none';
            colElement.style.display = 'none';
        }
    }

    /** Make the cell of the filter row for a column. */
    createFilter(x: number) {
        const td = document.createElement('td');
        td.innerHTML = '&nbsp;';
        td.setAttribute('data-x', x);
        td.className = 'jss_column_filter';
        td.style.display = this.worksheet.headers[x]?.style.display ?? '';
        return td;
    }

    /**
     * Remove and add cells in the row of the filters, so that each filter stays with its column. With moveTo, the removed
     * cells go to that place. The rows that show stay as they are until refreshFiltered.
     * @param index - The first column that is removed or added.
     * @param removed - The number of removed columns.
     * @param added - The number of added columns.
     * @param moveTo - The new place of the removed columns.
     * @returns The filters of the removed columns, for the history and for refreshFiltered.
     */
    spliceFilters(index: number, removed: number, added: number, moveTo?: number): ColumnFilter[] {
        const { filter, headers, view } = this.worksheet;
        if (!filter) {
            return [];
        }
        const cells = Array.from(filter.children).slice(1) as HTMLTableCellElement[];
        // The list of the filters is empty before the first filter, and can be shorter than the columns
        const values = cells.map((_, x) => view.filters[x] ?? null);
        const removedCells = cells.slice(index, index + removed);
        for (const cell of removedCells) {
            // The open list of a removed or moved cell closes without a change of its filter
            const { dropdown } = cell.querySelector<DropdownElement>('.jdropdown') ?? {};
            if (dropdown) {
                // The list goes, so the tab stop of the grid gets the focus with the next change of the selection
                if (cell.contains(document.activeElement)) {
                    this.worksheet.selection.focusInGrid = true;
                }
                dropdown.close(true);
                dropdown.options.oncancel?.(dropdown.element, dropdown);
            }
        }
        const removedFilters = removedCells.map((cell, k) => ({ value: values[index + k], text: cell.textContent }));

        // Only the cells that change leave the table, so an open list in another cell keeps the focus
        const created = Array.from({ length: added }, (_, k) => this.createFilter(index + k));
        const row: HTMLElement = filter;
        function insert(at: number, list: HTMLTableCellElement[], filters: (string[] | null)[]) {
            for (const [k, cell] of list.entries()) {
                row.insertBefore(cell, row.children[at + 1 + k] ?? null);
            }
            values.splice(at, 0, ...filters);
        }
        for (const cell of removedCells) {
            cell.remove();
        }
        values.splice(index, removed);
        insert(
            index,
            created,
            created.map(() => null)
        );
        if (moveTo !== undefined) {
            insert(
                moveTo,
                removedCells,
                removedFilters.map(({ value }) => value)
            );
        }
        view.filters = values;
        for (const [x, cell] of (Array.from(filter.children).slice(1) as HTMLElement[]).entries()) {
            cell.setAttribute('data-x', x);
            if (headers[x]) {
                cell.style.display = headers[x].style.display;
            }
        }
        // The new cells have a position
        this.worksheet.accessibility.updateGridSize();
        return removedFilters;
    }

    /**
     * Show the rows for a filter that left or came back with its column. When the column of the active filter is deleted, all
     * rows show. A restored filter hides rows again. Call it at the end of the change: it places the selection, and it
     * dispatches onupdateresult, so the selection, the references and the frozen columns are those of the new columns.
     * @param index - The first column that was removed or added.
     * @param removed - The filters of the deleted columns, from spliceFilters.
     * @param restored - The filters that a delete of the added columns gave.
     */
    refreshFiltered(index: number, removed: ColumnFilter[], restored: ColumnFilter[] = []) {
        const { filter, view } = this.worksheet;
        if (!filter) {
            return;
        }
        // A list that closed without a choice gives an empty filter
        const active = restored.findIndex(({ value }) => value?.length);
        // A search removes all filters, so with a filter, the rows that show are those of the filter, also when the input of
        // the search still has its text
        if (removed.some(({ value }) => value?.length)) {
            view.results = null;
            view.updateResult();
        } else if (active >= 0 && !view.results && !view.filters.some((value) => value?.length)) {
            // The rows of a search or of another filter since the delete stay. A filter that matches no row has no results.
            view.filters[index + active] = restored[active].value;
            filter.children[index + active + 1].textContent = restored[active].text;
            view.closeFilter(index + active);
        }
    }

    /**
     * The columns that insertColumn inserts, with their position, their options and their data, for the events.
     */
    private getInserted(
        mixed: number | string | jspreadsheet.CellValue[] | undefined,
        columnNumber: number,
        numOfColumns: number,
        insertBefore: boolean,
        properties: jspreadsheet.Column[]
    ) {
        const worksheet = this.worksheet;

        const columns = [];

        if (!Array.isArray(mixed)) {
            for (let i = 0; i < numOfColumns; i++) {
                const column = {
                    column: columnNumber + i + (insertBefore ? 0 : 1),
                    options: Object.assign({}, properties[i]),
                };

                columns.push(column);
            }
        } else {
            const data = [];

            for (let i = 0; i < worksheet.options.data.length; i++) {
                data.push(i < mixed.length ? mixed[i] : '');
            }

            const column = {
                column: columnNumber + (insertBefore ? 0 : 1),
                options: Object.assign({}, properties[0]),
                data,
            };

            columns.push(column);
        }

        return columns;
    }

    /**
     * Create the headers and the columns of the new columns, and put them in the head of the table.
     */
    private addHeaders(columnIndex: number, numOfColumns: number) {
        const worksheet = this.worksheet;

        const historyHeaders = [];
        const historyColgroup = [];

        for (let col = columnIndex; col < numOfColumns + columnIndex; col++) {
            this.createHeader(col);
            worksheet.headerContainer.insertBefore(worksheet.headers[col], worksheet.headerContainer.children[col + 1]);
            worksheet.colgroupContainer.insertBefore(worksheet.cols[col].colElement, worksheet.colgroupContainer.children[col + 1]);

            historyHeaders.push(worksheet.headers[col]);
            historyColgroup.push(worksheet.cols[col]);
        }

        return { historyHeaders, historyColgroup };
    }

    /**
     * Add an empty cell for each new column to the footers.
     */
    private addFooters(columnIndex: number, numOfColumns: number) {
        const worksheet = this.worksheet;

        const historyFooters: string[][] = [];

        if (worksheet.options.footers) {
            for (let j = 0; j < worksheet.options.footers.length; j++) {
                historyFooters[j] = [];
                for (let i = 0; i < numOfColumns; i++) {
                    historyFooters[j].push('');
                }
                worksheet.options.footers[j].splice(columnIndex, 0, ...historyFooters[j]);
            }
        }

        return historyFooters;
    }

    /**
     * Create the cells of the new columns in each row, with the data or empty.
     */
    private addCells(columnIndex: number, numOfColumns: number, data: jspreadsheet.CellValue[]) {
        const worksheet = this.worksheet;

        const historyRecords: { element: HTMLTableCellElement; x: number; y: number }[][] = [];
        const historyData: jspreadsheet.CellValue[][] = [];
        const values = Array.from({ length: numOfColumns }, (_, i) =>
            worksheet.cells.toColumnData(
                columnIndex + i,
                Array.from(worksheet.options.data, (_, row) => data[row] || '')
            )
        );

        for (let row = 0; row < worksheet.options.data.length; row++) {
            // Keep the current data
            const currentData = worksheet.options.data[row].splice(columnIndex);
            const currentRecord = worksheet.records[row].splice(columnIndex);

            // History
            historyData[row] = [];
            historyRecords[row] = [];

            for (let col = columnIndex; col < numOfColumns + columnIndex; col++) {
                // New value
                const value = values[col - columnIndex][row];
                worksheet.options.data[row][col] = value;
                // New cell
                const td = worksheet.cells.create(col, row, worksheet.options.data[row][col]);
                // updateTableReferences adds x
                worksheet.records[row][col] = {
                    element: td,
                    y: row,
                } as Worksheet['records'][number][number];
                // Add cell to the row
                if (worksheet.rows[row]) {
                    worksheet.rows[row].element.insertBefore(td, worksheet.rows[row].element.children[col + 1]);
                }

                const column = worksheet.options.columns?.[col];
                if (typeof column?.render === 'function') {
                    worksheet.rowManager.runRender(() => {
                        column.render!(td, value, parseInt(col), parseInt(row), worksheet, column);
                        keepOwnName(td);
                    });
                }

                // Record History
                historyData[row].push(value);
                historyRecords[row].push({ element: td, x: col, y: row });
            }

            // Copy the data back to the main data
            worksheet.options.data[row].push(...currentData);
            worksheet.records[row].push(...currentRecord);
        }

        return { historyRecords, historyData };
    }

    /**
     * Take columns from their nested headers, before the worksheet removes the columns. A nested header without columns goes.
     * @param index - The first column.
     * @param count - The number of columns.
     * @param filled - For the undo of an insert, the number of columns in each row that widened no nested header.
     * @returns The nested headers of the columns, for addNested.
     */
    removeNested(index: number, count: number, filled: number[] = []): NestedColumn[] {
        const { options } = this.worksheet;
        const removed: NestedColumn[] = [];
        const keep = [...filled];
        const all = [...this.nestedHeaders()];
        for (const [i, { row, header, cell, first, end }] of all.entries()) {
            let own = 0;
            for (let x = Math.max(first, index); x < Math.min(end, index + count); x++) {
                // The colspan does not count the columns with the type hidden
                if (options.columns[x]?.type === 'hidden') {
                    continue;
                }
                if (keep[row]) {
                    keep[row]--;
                } else {
                    own++;
                }
            }
            if (!own) {
                continue;
            }
            const later = all.slice(i + 1).flatMap((other) => (other.row === row ? [other.cell] : []));
            removed.push(...new Array<NestedColumn>(own).fill({ row, header, cell, later }));
            header.colspan = (Number(header.colspan) || 1) - own;
            if (!header.colspan) {
                const headers = options.nestedHeaders![row];
                headers.splice(headers.indexOf(header), 1);
                cell.remove();
            }
        }
        return removed;
    }

    /**
     * Give columns to their nested headers, before the worksheet adds the columns.
     * @param added - The nested headers of the columns. Those that the worksheet does not have any more come back.
     */
    addNested(added: NestedColumn[]) {
        for (const { row, header, cell, later } of added) {
            const headers = this.worksheet.options.nestedHeaders?.[row];
            const tr = this.worksheet.thead.children[row];
            if (!headers || !tr) {
                continue;
            }
            // By the cells, because the application can have replaced the options
            const cells = Array.from(tr.children).slice(1);
            const own = headers[cells.indexOf(cell)];
            if (own) {
                own.colspan = (Number(own.colspan) || 1) + 1;
            } else if (!cells.includes(cell)) {
                const next = later.find((other) => cells.includes(other)) ?? null;
                header.colspan = 1;
                headers.splice(next ? cells.indexOf(next) : cells.length, 0, header);
                tr.insertBefore(cell, next);
            }
        }
    }

    /**
     * Give new columns to nested headers, before the worksheet adds them: to those of the column next to which they go.
     * New columns at the end first fill the places that the nested headers have after the last column.
     * @param next - The column next to which the columns go.
     * @param index - The place of the first new column.
     * @param properties - The options of the new columns.
     * @returns For each row, the number of new columns that fill such a place.
     */
    private insertNested(next: number, index: number, properties: jspreadsheet.Column[]) {
        const { headers, options } = this.worksheet;
        const count = countShown(properties);
        const rows: NestedPlace[][] = [];
        for (const place of this.nestedHeaders()) {
            (rows[place.row] ??= []).push(place);
        }
        const filled: number[] = [];
        for (const [row, places = []] of rows.entries()) {
            let free = 0;
            if (index === headers.length) {
                for (const { header, first, end } of places) {
                    free += (Number(header.colspan) || 1) - countShown(options.columns.slice(first, end));
                }
            }
            // Hidden columns after the last nested header have none
            let x = next;
            while (x > 0 && options.columns[x]?.type === 'hidden' && !places.some(({ end }) => x < end)) {
                x--;
            }
            const owner = free > 0 ? places.at(-1) : places.find(({ first, end }) => x >= first && x < end);
            filled[row] = Math.min(free, count);
            if (owner) {
                owner.header.colspan = (Number(owner.header.colspan) || 1) + count - filled[row];
            }
        }
        return filled;
    }

    /**
     * Insert columns.
     * @param mixed - The number of columns, or the data of one new column.
     * @param columnNumber - The column next to which the columns go. The last column by default.
     * @param insertBefore - Put the columns before that column instead of after it.
     * @param properties - The options of the new columns.
     * @param spare - The columns are for minSpareCols: their record belongs to the change that needs them.
     */
    insert(
        mixed?: number | string | jspreadsheet.CellValue[],
        columnNumber?: number | string,
        insertBefore?: boolean | number,
        properties?: jspreadsheet.Column[],
        spare = false
    ): false | undefined {
        return this.worksheet.rowManager.complete(() => this.insertColumns(mixed, columnNumber, insertBefore, properties, spare));
    }

    /** insert, without the errors of the render functions. */
    private insertColumns(
        mixed: number | string | jspreadsheet.CellValue[] | undefined,
        columnNumber: number | string | undefined,
        insertBefore: boolean | number | undefined,
        properties: jspreadsheet.Column[] | undefined,
        spare: boolean
    ): false | undefined {
        const worksheet = this.worksheet;

        // The row source mode keeps the columns of the build
        if (worksheet.rowSource) {
            return false;
        }

        // Configuration
        if (worksheet.options.allowInsertColumn !== false || worksheet.quiet) {
            // Data to be insert
            let data: jspreadsheet.CellValue[] = [];

            // The insert could be lead by number of rows or the array of data
            let numOfColumns;
            if (!Array.isArray(mixed)) {
                // A number of columns that is not a number inserts one column, as no number does
                numOfColumns = toNumber(mixed) ?? NaN;
                if (Number.isNaN(numOfColumns)) {
                    numOfColumns = 1;
                }
            } else {
                numOfColumns = 1;

                if (mixed) {
                    data = mixed;
                }
            }

            // Direction
            insertBefore = insertBefore ? true : false;

            // Current column number
            const currentNumOfColumns = Math.max(
                worksheet.options.columns.length,
                ...worksheet.options.data.map((row) => {
                    return row.length;
                })
            );

            const lastColumn = currentNumOfColumns - 1;

            // Confirm position
            columnNumber = toNumber(columnNumber);
            if (Number.isNaN(columnNumber)) {
                return false;
            }
            if (columnNumber == null || columnNumber >= lastColumn || columnNumber < 0) {
                columnNumber = lastColumn;
            }
            // The first column of a table without columns
            if (columnNumber < 0) {
                columnNumber = 0;
                insertBefore = true;
            }

            // Create default properties
            if (!properties) {
                properties = [];
            }

            for (let i = 0; i < numOfColumns; i++) {
                if (!properties[i]) {
                    properties[i] = {};
                }
            }

            properties = properties.slice(0, numOfColumns);

            const columns = this.getInserted(mixed, columnNumber, numOfColumns, insertBefore, properties);

            // Onbeforeinsertcolumn
            if (worksheet.dispatch('onbeforeinsertcolumn', worksheet, columns) === false) {
                return false;
            }

            // The merged ranges that the new columns split are removed. The other ranges stay and move with their cells.
            const crossed = worksheet.merges.isColMerged(columnNumber, insertBefore);
            if (
                crossed.length &&
                !worksheet.quiet &&
                !askConfirm(worksheet.parent.config, translate('This action will destroy any existing merged cells. Are you sure?'))
            ) {
                return false;
            }
            const merges = worksheet.merges.removeCrossed(crossed);

            // Insert before
            const columnIndex = !insertBefore ? columnNumber + 1 : columnNumber;
            const filled = this.insertNested(columnNumber, columnIndex, properties);
            worksheet.options.columns = injectArray(worksheet.options.columns, columnIndex, properties);

            // Open space in the containers
            const currentHeaders = worksheet.headers.splice(columnIndex);
            const currentColgroup = worksheet.cols.splice(columnIndex);

            // Add new headers
            const { historyHeaders, historyColgroup } = this.addHeaders(columnIndex, numOfColumns);

            // Add new footer cells
            const historyFooters = this.addFooters(columnIndex, numOfColumns);

            // Adding visual columns
            const { historyRecords, historyData } = worksheet.formulas.keepChain(() => this.addCells(columnIndex, numOfColumns, data));

            worksheet.headers.push(...currentHeaders);
            worksheet.cols.push(...currentColgroup);

            for (let i = columnIndex; i < worksheet.cols.length; i++) {
                worksheet.cols[i].x = i;
            }

            for (const record of worksheet.records) {
                for (let i = 0; i < record.length; i++) {
                    record[i].x = i;
                }
            }

            this.updateNestedSpans();

            // Keep history
            worksheet.history.add({
                action: 'insertColumn',
                columnNumber,
                numOfColumns,
                insertBefore,
                columns: properties,
                headers: historyHeaders,
                cols: historyColgroup,
                records: historyRecords,
                footers: historyFooters,
                data: historyData,
                ...(filled.some(Boolean) && { filled }),
                ...(merges && { merges }),
                ...(spare && { spare }),
            });

            this.spliceFilters(columnIndex, 0, numOfColumns);

            // The selection and the editor stay on their cells
            worksheet.editor.shift(0, columnIndex, numOfColumns);
            worksheet.selection.shift(0, columnIndex, numOfColumns);

            // Remove table references
            worksheet.formulas.updateTableReferences({ column: Number(columnNumber), inserted: { axis: 0, index: columnIndex, count: numOfColumns } });

            // The frozen columns can be other columns now
            this.updateFrozenColumns();

            // Events
            worksheet.dispatch('oninsertcolumn', worksheet, columns);
        }
    }

    /**
     * Move a column.
     * @param o - The column to move.
     * @param d - The position it goes to.
     */
    move(o: number, d: number): false | undefined {
        const worksheet = this.worksheet;

        // The row source mode keeps the columns of the build
        if (worksheet.rowSource) {
            return false;
        }

        // A column outside the table moves nothing
        o = parseInt(o);
        d = parseInt(d);
        if (!worksheet.headers[o] || !worksheet.headers[d]) {
            return false;
        }

        // The merged ranges that have the column, or that the column goes into, are removed. The other ranges stay and move
        // with their cells.
        const crossed = [...new Set([...worksheet.merges.isColMerged(o), ...worksheet.merges.isColMerged(d, Number(o) > Number(d) ? 1 : 0)])];
        if (crossed.length && !askConfirm(worksheet.parent.config, translate('This action will destroy any existing merged cells. Are you sure?'))) {
            return false;
        }
        const merges = worksheet.merges.removeCrossed(crossed);

        // The td of each column by its place in the row: the record of a cell that a merged range hides that stays has the td
        // of the first cell of the range, in another row
        if (o > d) {
            worksheet.headerContainer.insertBefore(worksheet.headers[o], worksheet.headers[d]);
            worksheet.colgroupContainer.insertBefore(worksheet.cols[o].colElement, worksheet.cols[d].colElement);

            for (const { element } of worksheet.rows) {
                worksheet.editor.moveNode(element, element.children[o + 1], element.children[d + 1]);
            }
        } else {
            worksheet.headerContainer.insertBefore(worksheet.headers[o], worksheet.headers[d].nextSibling);
            worksheet.colgroupContainer.insertBefore(worksheet.cols[o].colElement, worksheet.cols[d].colElement.nextSibling);

            for (const { element } of worksheet.rows) {
                worksheet.editor.moveNode(element, element.children[o + 1], element.children[d + 1].nextElementSibling);
            }
        }

        worksheet.options.columns.splice(d, 0, worksheet.options.columns.splice(o, 1)[0]);
        worksheet.headers.splice(d, 0, worksheet.headers.splice(o, 1)[0]);
        worksheet.cols.splice(d, 0, worksheet.cols.splice(o, 1)[0]);

        const firstAffectedIndex = Math.min(o, d);
        const lastAffectedIndex = Math.max(o, d);

        for (let j = 0; j < worksheet.rows.length; j++) {
            worksheet.options.data[j].splice(d, 0, worksheet.options.data[j].splice(o, 1)[0]);
            worksheet.records[j].splice(d, 0, worksheet.records[j].splice(o, 1)[0]);
        }

        for (let i = firstAffectedIndex; i <= lastAffectedIndex; i++) {
            worksheet.cols[i].x = i;
        }

        for (const record of worksheet.records) {
            for (let i = firstAffectedIndex; i <= lastAffectedIndex; i++) {
                record[i].x = i;
            }
        }

        // Update footers position
        if (worksheet.options.footers) {
            for (const footer of worksheet.options.footers) {
                footer.splice(d, 0, footer.splice(o, 1)[0]);
            }
        }

        // Keeping history of changes
        worksheet.history.add({
            action: 'moveColumn',
            oldValue: o,
            newValue: d,
            ...(merges && { merges }),
        });
        this.spliceFilters(Number(o), 1, 0, Number(d));

        // The selection and the editor stay on their cells
        worksheet.editor.move(0, Number(o), Number(d));
        worksheet.selection.move(0, Number(o), Number(d));

        // A column with the type hidden can move to another nested header
        this.updateNestedSpans();

        // Update table references
        worksheet.formulas.updateTableReferences({ column: Math.min(Number(o), Number(d)) });

        // The frozen columns can be other columns now
        this.updateFrozenColumns();

        // Events
        worksheet.dispatch('onmovecolumn', worksheet, o, d, 1);
    }

    /**
     * Insert empty columns before a column, or delete columns from a column, as another source changed them. The change
     * writes no history record, dispatches no event, asks no question, ignores allowInsertColumn and allowDeleteColumn, and
     * keeps the formula texts. Otherwise it works as insert and delete.
     * @param at - The first new column, or the first deleted column. For an insert, the number of columns adds columns at
     * the end.
     * @param count - The number of columns.
     * @param insert - True to insert columns, false to delete them.
     */
    shift(at: number, count: number, insert: boolean): false | undefined {
        const worksheet = this.worksheet;
        const length = worksheet.headers.length;

        // The row source mode keeps the columns of the build
        if (worksheet.rowSource || !Number.isInteger(at) || !Number.isInteger(count) || count < 1 || at < 0 || at > (insert ? length : length - 1)) {
            return false;
        }

        // After the last column, the columns go after it
        const change = () => (!insert ? this.delete(at, count) : at < length ? this.insert(count, at, true) : this.insert(count, length - 1, false));
        return applyQuietly(worksheet, () => worksheet.history.note(change));
    }

    /**
     * Delete columns.
     * @param columnNumber - The first column to delete. Without it, the selected columns, or the last column.
     * @param numOfColumns - The number of columns to delete.
     */
    delete(columnNumber?: number | string, numOfColumns?: number | string): false | undefined {
        const worksheet = this.worksheet;

        // The row source mode keeps the columns of the build
        if (worksheet.rowSource) {
            return false;
        }

        // Global Configuration
        if (worksheet.options.allowDeleteColumn !== false || worksheet.quiet) {
            if (worksheet.headers.length > 1) {
                // Delete column definitions
                if (columnNumber == null) {
                    const number = worksheet.getSelectedColumns(true);

                    if (!number.length) {
                        // Remove last column
                        columnNumber = worksheet.headers.length - 1;
                        numOfColumns = 1;
                    } else {
                        // Remove selected
                        columnNumber = parseInt(number[0]);
                        numOfColumns = parseInt(number.length);
                    }
                }

                // Lasat column
                // Without rows, the headers have the number of columns
                const count = worksheet.options.data[0]?.length ?? worksheet.headers.length;
                const lastColumn = count - 1;

                // A column number that is not a number deletes nothing. A number of columns that is not a number
                // deletes one, as no number does.
                columnNumber = toNumber(columnNumber);
                numOfColumns = toNumber(numOfColumns);
                if (Number.isNaN(columnNumber)) {
                    return false;
                }
                if (columnNumber == null || columnNumber > lastColumn || columnNumber < 0) {
                    columnNumber = lastColumn;
                }

                // Minimum of columns to be delete is 1
                if (!numOfColumns) {
                    numOfColumns = 1;
                }

                // Can't delete more than the limit of the table
                if (numOfColumns > count - columnNumber) {
                    numOfColumns = count - columnNumber;
                }

                // One column stays
                let keepsLast = numOfColumns === count;
                if (keepsLast) {
                    numOfColumns--;
                }

                let removedColumns = [];
                for (let i = 0; i < numOfColumns; i++) {
                    removedColumns.push(i + columnNumber);
                }

                // onbeforedeletecolumn
                if (worksheet.dispatch('onbeforedeletecolumn', worksheet, removedColumns) === false) {
                    return false;
                }

                // Can't remove the last column
                if (parseInt(columnNumber) > -1) {
                    // The merged ranges that have a cell in the deleted columns are removed. The other ranges stay and move with their cells.
                    const crossed = worksheet.merges.inColumns(columnNumber, columnNumber + numOfColumns - 1);
                    if (
                        crossed.length &&
                        !worksheet.quiet &&
                        !askConfirm(worksheet.parent.config, translate('This action will destroy any existing merged cells. Are you sure?'))
                    ) {
                        return false;
                    }

                    // An editor in a deleted column closes without a save. A handler of this can change the columns and the ranges.
                    const cols = worksheet.cols.slice(columnNumber, columnNumber + numOfColumns);
                    worksheet.editor.closeIn(0, columnNumber, columnNumber + numOfColumns - 1);
                    const [first, found] = findLeft(cols, worksheet.cols, (col) => col.x);
                    if (!found) {
                        return false;
                    }
                    keepsLast ||= worksheet.cols.length === found;
                    const left = worksheet.cols.length === found ? found - 1 : found;
                    // After the questions, so that a cancel logs nothing
                    if (keepsLast && worksheet.cols.length - left === 1) {
                        console.error('Jspreadsheet: It is not possible to delete the last column');
                    }
                    if (!left) {
                        return false;
                    }
                    if (first !== columnNumber || left !== numOfColumns) {
                        columnNumber = first;
                        numOfColumns = left;
                        removedColumns = Array.from({ length: left }, (_, i) => first + i);
                    }
                    const merges = worksheet.merges.removeCrossed(worksheet.merges.inColumns(columnNumber, columnNumber + numOfColumns - 1));

                    const nested = this.removeNested(columnNumber, numOfColumns);

                    // Delete the column properties
                    const columns = worksheet.options.columns ? worksheet.options.columns.splice(columnNumber, numOfColumns) : undefined;

                    for (let col = columnNumber; col < columnNumber + numOfColumns; col++) {
                        worksheet.cols[col].colElement.parentNode!.removeChild(worksheet.cols[col].colElement);
                        worksheet.headers[col].parentNode!.removeChild(worksheet.headers[col]);
                    }

                    const historyHeaders = worksheet.headers.splice(columnNumber, numOfColumns);
                    const historyColgroup = worksheet.cols.splice(columnNumber, numOfColumns);
                    const historyRecords = [];
                    const historyData = [];
                    const historyFooters = [];

                    for (let row = 0; row < worksheet.options.data.length; row++) {
                        for (let col = columnNumber; col < columnNumber + numOfColumns; col++) {
                            worksheet.records[row][col].element.parentNode!.removeChild(worksheet.records[row][col].element);
                        }
                    }

                    // Delete headers
                    for (let row = 0; row < worksheet.options.data.length; row++) {
                        // History
                        historyData[row] = worksheet.options.data[row].splice(columnNumber, numOfColumns);
                        historyRecords[row] = worksheet.records[row].splice(columnNumber, numOfColumns);
                    }

                    for (let i = columnNumber; i < worksheet.cols.length; i++) {
                        worksheet.cols[i].x = i;
                    }

                    for (const record of worksheet.records) {
                        for (let i = columnNumber; i < record.length; i++) {
                            record[i].x = i;
                        }
                    }

                    // Delete footers
                    if (worksheet.options.footers) {
                        for (let row = 0; row < worksheet.options.footers.length; row++) {
                            historyFooters[row] = worksheet.options.footers[row].splice(columnNumber, numOfColumns);
                        }
                    }

                    this.updateNestedSpans();

                    // Keeping history of changes
                    const historyRecord: WorksheetHistoryRecord = {
                        action: 'deleteColumn',
                        columnNumber,
                        numOfColumns,
                        insertBefore: 1,
                        columns,
                        headers: historyHeaders,
                        cols: historyColgroup,
                        records: historyRecords,
                        footers: historyFooters,
                        data: historyData,
                        nested,
                        ...(merges && { merges }),
                    };
                    worksheet.history.add(historyRecord);

                    historyRecord.filters = this.spliceFilters(Number(columnNumber), numOfColumns, 0);

                    // The selection and the editor stay on their cells. A selection with a deleted cell is removed.
                    worksheet.editor.shift(0, columnNumber, -numOfColumns);
                    worksheet.selection.shift(0, columnNumber, -numOfColumns);

                    // Update table references. The references to the deleted cells become #REF!, and the undo gives the
                    // formulas their texts again.
                    const formulas = worksheet.formulas.updateTableReferences({
                        column: Number(columnNumber),
                        removed: { axis: 0, index: Number(columnNumber), count: numOfColumns, refErrors: true },
                    });
                    if (formulas.length) {
                        historyRecord.formulas = formulas;
                    }

                    // The frozen columns can be other columns now
                    this.updateFrozenColumns();
                    this.refreshFiltered(Number(columnNumber), historyRecord.filters);

                    // Delete
                    worksheet.dispatch('ondeletecolumn', worksheet, removedColumns);
                }
            } else {
                console.error('Jspreadsheet: It is not possible to delete the last column');
            }
        }
    }

    /**
     * The width of a column in the options, else the default width. A width of 0 stays 0, so that a column can have no
     * width.
     */
    private givenWidth(column: number): number | string {
        const width = this.worksheet.options.columns?.[column]?.width;
        if (given(width)) {
            return width;
        }
        const defaultWidth = this.worksheet.options.defaultColWidth;
        return given(defaultWidth) ? defaultWidth : 100;
    }

    /**
     * Get the width of a column.
     * @param column - The column, from 0. Without it, the widths of all columns.
     */
    getWidth(column?: number): number | (number | string)[] {
        const worksheet = this.worksheet;

        let data;

        if (typeof column === 'undefined') {
            // Get all headers
            data = [];
            for (let i = 0; i < worksheet.headers.length; i++) {
                data.push(this.givenWidth(i));
            }
        } else {
            data = worksheet.cols[column] ? parseInt(worksheet.cols[column].colElement.getAttribute('width')) : 0;
        }

        return data;
    }

    /**
     * Set the width of columns.
     * @param column - The column, from 0, or the columns.
     * @param width - The new width, or the widths of the columns.
     * @param oldWidth - The width before the change, for the history. Read from the column by default.
     */
    setWidth(column: number | number[], width: number | number[], oldWidth?: number | number[]) {
        const worksheet = this.worksheet;

        // Leave out the columns that the table does not have
        if (Array.isArray(column)) {
            const columns = column;
            const widths = width;
            const oldWidths = oldWidth;
            const kept = [...columns.keys()].filter((i) => worksheet.cols[columns[i]]);
            column = kept.map((i) => columns[i]);
            width = Array.isArray(widths) ? kept.map((i) => widths[i]) : widths;
            oldWidth = Array.isArray(oldWidths) ? kept.map((i) => oldWidths[i]) : oldWidths;
        }
        if (Array.isArray(column) ? !column.length || (Array.isArray(width) && !width.some(given)) : !worksheet.cols[column]) {
            return;
        }

        if (given(width)) {
            if (Array.isArray(column)) {
                // Oldwidth
                if (!oldWidth) {
                    oldWidth = [];
                }
                // A list can have the same column twice, so read the widths before the first change
                const before = column.map((x) => parseInt(worksheet.cols[x].colElement.getAttribute('width')));
                // Set width. An array of columns has an array of old widths.
                for (let i = 0; i < column.length; i++) {
                    if (!given((oldWidth as number[])[i])) {
                        (oldWidth as number[])[i] = before[i];
                    }
                    // A column without a width in the array of widths keeps its width
                    const w = Array.isArray(width) ? width[i] : width;
                    if (!given(w)) {
                        continue;
                    }
                    worksheet.cols[column[i]].colElement.setAttribute('width', w);

                    if (!worksheet.options.columns) {
                        worksheet.options.columns = [];
                    }

                    if (!worksheet.options.columns[column[i]]) {
                        worksheet.options.columns[column[i]] = {};
                    }

                    worksheet.options.columns[column[i]].width = w;
                }
            } else {
                // Oldwidth
                if (!given(oldWidth)) {
                    oldWidth = parseInt(worksheet.cols[column].colElement.getAttribute('width'));
                }
                // Set width. One column has one width.
                worksheet.cols[column].colElement.setAttribute('width', width as number);

                if (!worksheet.options.columns) {
                    worksheet.options.columns = [];
                }

                if (!worksheet.options.columns[column]) {
                    worksheet.options.columns[column] = {};
                }

                worksheet.options.columns[column].width = width as number;
            }

            // Keeping history of changes
            worksheet.history.add({
                action: 'setWidth',
                column,
                oldValue: oldWidth,
                newValue: width,
            });

            // The column window reads the widths again
            worksheet.rowSource?.columns?.refresh();

            // The columns after a frozen column move
            this.schedulePlace([column].flat().some((x) => x < worksheet.options.freezeColumns!) ? 'all' : 'nested');

            // On resize column
            worksheet.dispatch('onresizecolumn', worksheet, column, width, oldWidth);

            // Update corner position
            worksheet.selection.updateCorner();
            worksheet.editor.placeSoon();

            // A column of width 0 shows no cell, so the tab stop leaves it, as after hideColumn
            if ((Array.isArray(width) ? width : [width]).some((w) => Number(w) === 0)) {
                // An editor in such a column detaches, as after hideColumn
                worksheet.selection.leaveHidden();
            }
        }
    }

    /**
     * Show column
     */
    show(colNumber: number | number[]) {
        const worksheet = this.worksheet;

        // A later call for other columns does not replace this one
        if (worksheet.rowSource?.defers(`showColumn ${colNumber}`, [colNumber], (columns) => this.show(columns))) {
            return;
        }

        colNumber = [colNumber].flat().filter((columnIndex) => worksheet.cols[columnIndex]);
        if (!colNumber.length) {
            return;
        }

        for (const columnIndex of colNumber) {
            worksheet.headers[columnIndex].style.display = '';
            worksheet.cols[columnIndex].colElement.style.display = '';
            if (worksheet.filter && worksheet.filter.children.length > Number(columnIndex) + 1) {
                (worksheet.filter.children[Number(columnIndex) + 1] as HTMLElement).style.display = '';
            }
            forEachRecordRow(worksheet, (j) => {
                // A column outside the column window has no cells
                const record = worksheet.records[j][columnIndex];
                if (record) {
                    record.element.style.display = '';
                }
            });
        }

        worksheet.merges.updateColumns(colNumber);

        // The column window reads the widths again
        worksheet.rowSource?.columns?.refresh();

        // Update footers
        if (worksheet.options.footers) {
            worksheet.formulas.setFooter();
        }

        // The frozen columns, and the nested headers over them, get other places
        this.updateFrozenColumns(colNumber);

        worksheet.resetSelection();
        worksheet.editor.placeSoon();
    }

    /**
     * Hide column
     */
    hide(colNumber: number | number[]) {
        const worksheet = this.worksheet;

        // A later call for other columns does not replace this one
        if (worksheet.rowSource?.defers(`hideColumn ${colNumber}`, [colNumber], (columns) => this.hide(columns))) {
            return;
        }

        colNumber = [colNumber].flat().filter((columnIndex) => worksheet.cols[columnIndex]);
        if (!colNumber.length) {
            return;
        }

        for (const columnIndex of colNumber) {
            worksheet.headers[columnIndex].style.display = 'none';
            worksheet.cols[columnIndex].colElement.style.display = 'none';
            if (worksheet.filter && worksheet.filter.children.length > Number(columnIndex) + 1) {
                (worksheet.filter.children[Number(columnIndex) + 1] as HTMLElement).style.display = 'none';
            }
            forEachRecordRow(worksheet, (j) => {
                // A column outside the column window has no cells
                const record = worksheet.records[j][columnIndex];
                if (record) {
                    record.element.style.display = 'none';
                }
            });
        }

        worksheet.merges.updateColumns(colNumber);

        // The column window reads the widths again
        worksheet.rowSource?.columns?.refresh();

        // Update footers
        if (worksheet.options.footers) {
            worksheet.formulas.setFooter();
        }

        // The frozen columns, and the nested headers over them, get other places
        this.updateFrozenColumns(colNumber);

        worksheet.resetSelection();

        // The editor of a hidden cell detaches, and the tab stop of the grid can be in a hidden column. The tab stop gets
        // the focus when no editor is open.
        worksheet.selection.leaveHidden();
    }

    /**
     * Get a column data by columnNumber
     */
    getData(columnNumber: number, processed?: boolean): jspreadsheet.CellValue[] {
        const worksheet = this.worksheet;

        const dataset: jspreadsheet.CellValue[] = [];
        // Go through the rows to get the data
        forEachRecordRow(worksheet, (j) => {
            // A column outside the column window has no cells, and is empty
            if (!worksheet.records[j][columnNumber]) {
                dataset.push('');
            } else if (processed) {
                dataset.push(getCellHtml(worksheet.records[j][columnNumber].element));
            } else {
                dataset.push(worksheet.options.data[j][columnNumber]);
            }
        });
        return dataset;
    }

    /**
     * Set a column data by colNumber
     */
    setData(colNumber: number, data: (jspreadsheet.CellValue | null)[], force?: boolean) {
        const worksheet = this.worksheet;

        worksheet.cells.setLine(data, worksheet.rows.length, (j) => [colNumber, j], force);
    }

    /**
     * Get the column title
     * @param column - column number (first column is: 0)
     */
    getHeader(column: number): string {
        const worksheet = this.worksheet;

        return worksheet.headers[column]?.textContent ?? '';
    }

    /**
     * Get the headers
     * @param asArray - Return an array instead of a text with the CSV delimiter.
     */
    getHeaders(asArray?: boolean): string | string[] {
        const worksheet = this.worksheet;

        const title = [];

        for (let i = 0; i < worksheet.headers.length; i++) {
            title.push(worksheet.getHeader(i));
        }

        return asArray ? title : title.join(worksheet.options.csvDelimiter);
    }

    /**
     * Set the column title
     * @param column - column number (first column is: 0)
     * @param newValue - new column title. Without it, the title is the column name, for example "B".
     */
    setHeader(column: number, newValue?: string) {
        const worksheet = this.worksheet;

        if (worksheet.headers[column]) {
            const oldValue = worksheet.headers[column].textContent;
            const onchangeheaderOldValue = worksheet.options.columns?.[column]?.title || '';

            if (!newValue) {
                newValue = getColumnName(column);
            }

            worksheet.headers[column].textContent = newValue;
            // Keep the title property
            worksheet.headers[column].setAttribute('title', newValue);
            // Update title
            if (!worksheet.options.columns) {
                worksheet.options.columns = [];
            }
            if (!worksheet.options.columns[column]) {
                worksheet.options.columns[column] = {};
            }
            worksheet.options.columns[column].title = newValue;

            worksheet.history.add({
                action: 'setHeader',
                column,
                oldValue,
                newValue,
            });

            // On onchange header
            worksheet.dispatch('onchangeheader', worksheet, parseInt(column), newValue, onchangeheaderOldValue);
        }
    }

    /**
     * Ask the user for the title of a column, and set it. A cancelled prompt keeps the title. An empty title is the
     * column name, as with setHeader.
     * @param column - The column, from 0.
     */
    rename(column: number) {
        const worksheet = this.worksheet;

        const newValue = prompt(translate('Column name'), worksheet.getHeader(column));

        if (newValue !== null) {
            worksheet.setHeader(column, newValue);
        }
    }

    /**
     * Create a nested header object
     */
    // The row of nested headers keeps its element
    createNestedHeader(nestedInformation: jspreadsheet.NestedHeaderCell[] & { element?: HTMLTableRowElement }) {
        const worksheet = this.worksheet;

        const tr = document.createElement('tr');
        tr.classList.add('jss_nested');
        const td = document.createElement('td');
        td.classList.add('jss_selectall');

        tr.appendChild(td);
        // Element
        nestedInformation.element = tr;

        let headerIndex = 0;
        for (const header of nestedInformation) {
            // Default values
            if (!header.colspan) {
                header.colspan = 1;
            }
            if (!header.title) {
                header.title = '';
            }
            if (!header.id) {
                header.id = '';
            }

            // Number of columns. colspan, title and id have default values above.
            let numberOfColumns = header.colspan!;

            // Classes container
            const column = [];
            // Header classes for this cell
            for (let x = 0; x < numberOfColumns; x++) {
                if (worksheet.options.columns[headerIndex]?.type === 'hidden') {
                    numberOfColumns++;
                }
                column.push(headerIndex);
                headerIndex++;
            }

            // Created the nested cell
            const td = document.createElement('td');
            td.setAttribute('data-column', column.join(','));
            td.setAttribute('colspan', header.colspan!);
            td.setAttribute('align', header.align || 'center');
            td.setAttribute('id', header.id!);
            td.textContent = header.title!;
            tr.appendChild(td);
        }

        return tr;
    }

    // Get the width of the index column. It stays at the left of the content, and the frozen columns stay to the right of it.
    getIndexWidth() {
        return this.worksheet.table.classList.contains('jss_hidden_index') ? 0 : 50;
    }

    // Get width of all freezed cells together
    getFreezeWidth() {
        const worksheet = this.worksheet;

        let width = 0;
        if (worksheet.options.freezeColumns! > 0) {
            const freezeColumns = Math.min(worksheet.options.freezeColumns!, worksheet.headers.length);
            for (let i = 0; i < freezeColumns; i++) {
                width += this.shownWidth(i);
            }
        }
        return width;
    }

    /** The width of a column in the options, or 0 when the column is hidden. During a resize, the width of the col. */
    private shownWidth(i: number) {
        const { cols, headers, options, pointer } = this.worksheet;
        if (headers[i].style.display === 'none') {
            return 0;
        }
        if (pointer.resizing?.column != null && Number(pointer.resizing.column) === i) {
            return parseInt(cols[i].colElement.getAttribute('width')!);
        }
        return parseInt(options.columns?.[i]?.width ?? options.defaultColWidth ?? 100);
    }

    /**
     * Place the frozen columns to the right of the row numbers after a scroll or a change of the columns.
     */
    updateFreezePosition() {
        const worksheet = this.worksheet;

        const scrollLeft = this.readScroll();
        this.placedAt = scrollLeft;
        // The worksheet can have fewer columns than freezeColumns, for example after deleteColumn
        const freezeColumns = Math.min(worksheet.options.freezeColumns!, worksheet.headers.length);
        // The left of the frozen headers and of the cells of the frozen rows
        let width = this.getIndexWidth();
        // The scroll position is in screen pixels, and the widths and the left of a cell in grid pixels
        // The last frozen column that is not hidden shows the line of the frozen pane, also without a scroll
        const last = this.lastFrozenColumn(freezeColumns);
        this.placeHeadAndFoot(freezeColumns, last);
        // The cells that get a clip now
        const clipped: HTMLElement[] = [];
        if (scrollLeft > 0) {
            for (let i = 0; i < freezeColumns; i++) {
                if (i > 0) {
                    width += this.shownWidth(i - 1);
                }
                // Only the cells of the last column, or of a column that was the last before, get a change of the line
                const isLast = i === last;
                const wasLast = worksheet.headers[i].classList.contains('jss_freezed_last');
                worksheet.headers[i].classList.add('jss_freezed');
                worksheet.headers[i].classList.toggle('jss_freezed_last', isLast);
                worksheet.headers[i].style.left = `${width}px`;
                // The cells are relative, so all the frozen cells move by the same distance as the scroll, without the
                // left border of the table. A cell of a frozen row is sticky, as a header is, so it gets the same distance
                // from the left as the header.
                const shifted = Math.max(0, toGrid(worksheet, scrollLeft) - 1);
                const frozenRows = worksheet.rowManager.getFreezeCount();
                forEachRecordRow(worksheet, (j) => {
                    const cell = worksheet.rows[j] && worksheet.records[j][i]?.element;
                    if (cell) {
                        cell.classList.add('jss_freezed');
                        if (isLast || wasLast) {
                            cell.classList.toggle('jss_freezed_last', isLast);
                        }
                        // The record of each cell of a merged range has the element of the first cell, which is in one row
                        // and starts in one column
                        if (cell.parentNode === worksheet.rows[j].element && parseInt(cell.getAttribute('data-x')!) === i) {
                            const hidden = this.scrolledPart(cell, i, freezeColumns, shifted);
                            if (hidden > 0 && !clippedWidth(cell)) {
                                clipped.push(cell);
                            }
                            this.clip(cell, hidden);
                            const left = `${(j < frozenRows ? width : shifted) - hidden}px`;
                            // A write of the same value costs a layout too, for example after an insert of one row
                            if (cell.style.left !== left) {
                                cell.style.left = left;
                            }
                        }
                    }
                });
            }
        } else {
            for (let i = 0; i < freezeColumns; i++) {
                this.unfreeze(i, i === last);
            }
        }

        // A column that an insert, a move or a delete took out of the frozen columns is not frozen any more, and has no
        // line. Its header and its cells moved together, so the header tells.
        for (let i = freezeColumns; i < worksheet.headers.length; i++) {
            if (worksheet.headers[i].classList.contains('jss_freezed') || worksheet.headers[i].classList.contains('jss_freezed_last')) {
                this.unfreeze(i);
            }
        }

        markClippedLines(clipped);

        // Place the corner in the correct place
        worksheet.selection.updateCorner();
    }

    /**
     * Place the cells of the nested headers, the filters and the footers of the frozen columns, as updateFreezePosition
     * places the headers.
     * @param freezeColumns - The number of frozen columns.
     * @param last - The last frozen column that shows.
     */
    private placeHeadAndFoot(freezeColumns: number, last: number) {
        const worksheet = this.worksheet;
        const placed = new Set<HTMLElement>();
        const scrollLeft = this.readScroll();
        const scrolled = scrollLeft > 0;
        function place(cell: HTMLElement, left: number, isLast: boolean) {
            placed.add(cell);
            cell.classList.toggle('jss_freezed', scrolled);
            cell.classList.toggle('jss_freezed_last', isLast);
            cell.style.left = scrolled ? `${left}px` : '';
        }

        if (freezeColumns > 0) {
            // The left of each frozen column
            const lefts = [this.getIndexWidth()];
            for (let i = 1; i < freezeColumns; i++) {
                lefts.push(lefts[i - 1] + this.shownWidth(i - 1));
            }
            // The cells of the filters and the footers, after the row number
            for (const row of [worksheet.filter, ...(worksheet.tfoot?.children ?? [])]) {
                for (let i = 0; i < freezeColumns && row?.children[i + 1]; i++) {
                    place(row.children[i + 1] as HTMLElement, lefts[i], i === last);
                }
            }
            const shifted = Math.max(0, toGrid(worksheet, scrollLeft) - 1);
            for (const { cell, first, end } of this.nestedHeaders()) {
                if (first >= freezeColumns) {
                    continue;
                }
                // The columns of a nested header that are not frozen scroll under the frozen columns. The left part of the
                // header, as wide as the columns that scrolled away, does not show, so the header shows over its other
                // columns, with its title in the middle of them. A sticky cell cannot go past the end of the table, so a
                // header of the last columns cannot stay in its place and lose its right part.
                let rest = 0;
                for (let i = freezeColumns; i < end; i++) {
                    rest += this.shownWidth(i);
                }
                const hidden = Math.min(shifted, rest);
                place(cell, lefts[first] - hidden, first <= last && end > last && end <= freezeColumns);
                cell.style.clipPath = hidden ? `inset(0px 0px 0px ${hidden}px)` : '';
                // The cells of the header have a padding of 2 pixels
                cell.style.paddingLeft = hidden ? `${hidden + 2}px` : '';
            }
        }

        // The cells of the columns that are not frozen any more
        for (const cell of this.placed) {
            if (!placed.has(cell)) {
                cell.classList.remove('jss_freezed', 'jss_freezed_last');
                cell.style.left = '';
                cell.style.clipPath = '';
                cell.style.paddingLeft = '';
            }
        }
        this.placed = placed;
    }

    /**
     * The cells of the nested headers, each with its first column and the column after its last column. The colspan of a
     * nested header in the options does not count the columns with the type hidden.
     */
    private *nestedHeaders(): Generator<NestedPlace> {
        const worksheet = this.worksheet;
        for (const [j, headers] of (worksheet.options.nestedHeaders ?? []).entries()) {
            const row = worksheet.thead.children[j];
            if (!row?.classList.contains('jss_nested')) {
                return;
            }
            let end = 0;
            for (const [k, header] of headers.entries()) {
                const first = end;
                for (let count = Number(header.colspan) || 1; count > 0 && end < worksheet.headers.length; end++) {
                    if (worksheet.options.columns?.[end]?.type !== 'hidden') {
                        count--;
                    }
                }
                // The application can have replaced the options, and then a header can have no cell
                const cell = row.children[k + 1] as HTMLElement | undefined;
                if (cell) {
                    yield { row: j, header, cell, first, end };
                }
            }
        }
    }

    /**
     * Give each nested header its columns, and a colspan of those that are not hidden. A nested header without such a column
     * hides.
     */
    updateNestedSpans() {
        const headers = this.worksheet.headers;
        for (const { cell, first, end } of this.nestedHeaders()) {
            const count = headers.slice(first, end).filter((header) => header.style.display !== 'none').length;
            cell.style.display = count ? '' : 'none';
            cell.setAttribute('colspan', count || 1);
            const columns = Array.from({ length: end - first }, (_, i) => first + i).join(',');
            if (columns && cell.getAttribute('data-column') !== columns) {
                cell.setAttribute('data-column', columns);
            }
        }
    }

    /**
     * The last frozen column that is not hidden, or the first column when all frozen columns are hidden.
     * @param freezeColumns - The number of frozen columns.
     */
    private lastFrozenColumn(freezeColumns: number) {
        let last = freezeColumns - 1;
        while (last > 0 && this.worksheet.headers[last].style.display === 'none') {
            last--;
        }
        return last;
    }

    /**
     * Place a column back in the table, where the frozen columns are not.
     * @param i - The column.
     * @param line - True for the last frozen column, which keeps the line of the frozen pane without a scroll.
     */
    private unfreeze(i: number, line = false) {
        const worksheet = this.worksheet;

        worksheet.headers[i].classList.remove('jss_freezed');
        worksheet.headers[i].classList.toggle('jss_freezed_last', line);
        worksheet.headers[i].style.left = '';
        forEachRecordRow(worksheet, (j) => {
            if (worksheet.records[j][i]) {
                worksheet.records[j][i].element.classList.remove('jss_freezed');
                worksheet.records[j][i].element.classList.toggle('jss_freezed_last', line);
                worksheet.records[j][i].element.style.left = '';
                this.clip(worksheet.records[j][i].element, 0);
            }
        });
    }

    /**
     * The width of the left part of a merged range that does not show, in grid pixels. The columns of the range that are not
     * frozen scroll under its frozen columns, as those of a nested header do. So the range is over its other columns, and it
     * does not go past the end of the table, where it would make the content wider with each scroll.
     * @param cell - The first cell of the range.
     * @param x - The column of the cell, which is frozen.
     * @param freezeColumns - The number of frozen columns.
     * @param shifted - The width of the columns that scrolled away.
     */
    private scrolledPart(cell: HTMLTableCellElement, x: number, freezeColumns: number, shifted: number) {
        const { headers } = this.worksheet;
        if (!cell.hasAttribute('data-merged')) {
            return 0;
        }
        // The colspan counts the columns that are not hidden. With a column window, it is that of the part in the table.
        let rest = 0;
        for (let count = cell.colSpan; count > 0 && x < headers.length; x++) {
            if (headers[x].style.display !== 'none') {
                count--;
                rest += x < freezeColumns ? 0 : this.shownWidth(x);
            }
        }
        return Math.min(shifted, rest);
    }

    /**
     * Hide the left part of a cell. The style sheet clips it and moves the text and the editor to the right of it.
     * @param cell - The cell of a frozen column.
     * @param hidden - The width of the part in grid pixels, or 0 to show the whole cell.
     */
    clip(cell: HTMLElement, hidden: number) {
        const before = clippedWidth(cell);
        if (before === hidden && (hidden > 0 || !cell.classList.contains('jss_clipped'))) {
            return;
        }
        if (hidden > 0) {
            cell.style.setProperty('--jss-clipped', `${hidden}px`);
            cell.classList.add('jss_clipped');
        } else {
            cell.style.removeProperty('--jss-clipped');
            cell.classList.remove('jss_clipped', 'jss_clipped_lines');
        }
        // An open editor keeps its right edge
        const editor = cell === this.worksheet.editor.cell ? (cell.firstElementChild as HTMLElement | null) : null;
        if (editor?.style.width) {
            editor.style.width = `${parseFloat(editor.style.width) + before - hidden}px`;
        }
    }

    /**
     * Scroll to the start when a merged range starts in the frozen columns, but they are all hidden. Its other columns can
     * have scrolled away then. They are the first columns after the frozen ones.
     * @param cell - The first cell of the range. Other cells change nothing.
     */
    showRange(cell: HTMLElement) {
        const { content, headers, options } = this.worksheet;
        // The scroll event comes with the next frame
        this.placeScrolled();
        if (
            clippedWidth(cell) &&
            headers.slice(parseInt(cell.getAttribute('data-x')), options.freezeColumns).every((header) => header.style.display === 'none')
        ) {
            content.scrollLeft = 0;
            this.placeScrolled();
        }
    }

    /**
     * Mark the clipped cells of the rows that come into the table, for example with a page or after a search. A cell outside
     * the document has no computed style, which tells whether its text wraps. This runs before the browser paints.
     */
    observeRows() {
        const observer = new MutationObserver((mutations) => {
            if (!this.placedAt) {
                return;
            }
            const cells: HTMLElement[] = [];
            for (const { addedNodes } of mutations) {
                for (const row of addedNodes as NodeListOf<HTMLElement>) {
                    cells.push(...row.querySelectorAll<HTMLElement>('.jss_clipped'));
                }
            }
            markClippedLines(cells);
        });
        observer.observe(this.worksheet.tbody, { childList: true });
    }

    /**
     * The scroll position to the side, in screen pixels. A hidden worksheet, for example in another tab, reads as 0 but gets
     * its position back when it shows, so the frozen columns keep the position of the last placement.
     */
    private readScroll() {
        const { content } = this.worksheet;
        return isRendered(content) ? content.scrollLeft : this.placedAt;
    }

    /**
     * Place the frozen columns when the scroll position is not that of the last placement, after a scroll or when a hidden
     * worksheet shows.
     */
    placeScrolled() {
        const { content, options } = this.worksheet;
        if (options.freezeColumns! > 0 && isRendered(content) && content.scrollLeft !== this.placedAt) {
            this.updateFreezePosition();
        }
    }

    /**
     * Place the nested headers after the columns changed, and the frozen columns when the worksheet has them.
     * @param changed - The columns that were hidden or shown. Without it, all columns. When none of
     * them is frozen, the frozen columns keep their place, and only a nested header over frozen and other columns moves.
     */
    updateFrozenColumns(changed?: number[]) {
        const freezeColumns = this.worksheet.options.freezeColumns!;
        this.updateNestedSpans();
        if (!(freezeColumns > 0)) {
            return;
        }
        if (!changed || changed.some((x) => x < freezeColumns)) {
            this.updateFreezePosition();
        } else {
            this.schedulePlace('nested');
        }
    }

    /**
     * Place the frozen columns at the end of the current task. The placement reads the layout and goes through the rows, so
     * a loop of calls, for example of setWidth or removeMerge, needs one placement, not one for each call.
     * @param what - The nested headers, with the filters and the footers, or also all cells of the frozen columns.
     */
    schedulePlace(what: 'nested' | 'all') {
        const { freezeColumns, nestedHeaders, mergeCells } = this.worksheet.options;
        if (!(freezeColumns! > 0)) {
            return;
        }
        if (what === 'nested' && !nestedHeaders?.length && !mergeCells) {
            return;
        }
        const waits = this.scheduled !== null;
        this.scheduled = what === 'all' ? what : (this.scheduled ?? what);
        if (waits) {
            return;
        }
        queueMicrotask(() => {
            const all = this.scheduled === 'all';
            this.scheduled = null;
            const { columns, headers, options } = this.worksheet;
            // The worksheet can be built again, or lose its frozen columns, before the placement
            if (columns !== this || !(options.freezeColumns! > 0)) {
                return;
            }
            // The place of a merged range over frozen and other columns depends on its other columns too
            if (all || hasCrossing(options.mergeCells, options.freezeColumns!)) {
                this.updateFreezePosition();
            } else if (options.nestedHeaders?.length) {
                const freezeColumns = Math.min(options.freezeColumns!, headers.length);
                this.placeHeadAndFoot(freezeColumns, this.lastFrozenColumn(freezeColumns));
            }
            // The popup of an editor in a frozen column
            this.worksheet.editor.placeNow();
        });
    }
}
