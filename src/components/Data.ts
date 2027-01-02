import { getIdFromColumnName, isCellName } from '../utils/internalHelpers.js';
import { getCoordsFromRange } from '../utils/helpers.js';
import type { CellRecord, HistoryCellChange, Worksheet } from '../types/internal';
import { RowSource, checkMerges, forEachRecordRow, optionSpans, reportRefusedMerges } from './RowSource.js';
import { applyQuietly } from '../utils/quiet.js';
import { getCellHtml } from '../utils/inputNames.js';
import type { CellValue, WorksheetInstance } from '../jspreadsheet';

/**
 * The data of a worksheet: it gets and sets all the data, the data of a range, and the value of a cell by its name or
 * its coordinates, and updates the table after the cells change.
 *
 * Each worksheet has one, as worksheet.data. The data itself stays in worksheet.options.data.
 */
export class Data {
    readonly worksheet: Worksheet;

    /** How many times the worksheet got new data, which makes all its cells again. */
    loads = 0;

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    // data can be rows of objects. They are changed to arrays.
    set(data?: CellValue[][] | Record<string, CellValue>[]): void {
        this.worksheet.rowManager.complete(() => this.load(data));
    }

    /** set, without the errors of the render functions. */
    private load(data?: CellValue[][] | Record<string, CellValue>[]): void {
        const worksheet = this.worksheet;
        if (worksheet.rowSource?.defers('setData', [data], (given) => this.set(given))) {
            return;
        }

        // The cells of the open editor go, so the editor closes without a save, as for a delete
        if (worksheet.editor.isOpen()) {
            worksheet.closeEditor(worksheet.editor.cell, false);
        }

        // In the row source mode, the application gives the rows when the window shows them
        worksheet.rowSource?.stop();
        worksheet.rowSource = null;
        if (worksheet.options.rowSource) {
            worksheet.view.results = null;
            worksheet.history.clear();
            worksheet.rowSource = new RowSource(worksheet, worksheet.options.rowSource);
            worksheet.rowSource.start();
            worksheet.accessibility.updateGridSize();
            worksheet.selection.updateTabStop();
            worksheet.rowManager.updateFreeze();
            // The last frozen column shows the line of the frozen pane, also before a scroll
            worksheet.columns.updateFrozenColumns();
            return;
        }

        // Update data. Rows of objects are changed to arrays below.
        if (data) {
            worksheet.options.data = data as CellValue[][];
        }

        // Data
        if (!worksheet.options.data) {
            worksheet.options.data = [];
        }

        // Prepare data
        if (worksheet.options.data?.[0]) {
            if (!Array.isArray(worksheet.options.data[0])) {
                const rows: CellValue[][] = [];
                for (const record of worksheet.options.data) {
                    const row: CellValue[] = [];
                    for (let i = 0; i < worksheet.options.columns.length; i++) {
                        // The rows are objects here
                        row[i] = (record as unknown as Record<string, CellValue>)[worksheet.options.columns[i].name!];
                    }
                    rows.push(row);
                }

                worksheet.options.data = rows;
            }
        }

        // Adjust minimal dimensions
        // The first row gives the number of columns, as in the build of the worksheet
        const size_i = Math.max(worksheet.options.columns?.length || 0, worksheet.options.data[0]?.length || 0);
        const size_j = worksheet.options.data.length;
        const min_i = worksheet.options.minDimensions[0];
        const min_j = worksheet.options.minDimensions[1];
        const max_i = min_i > size_i ? min_i : size_i;
        const max_j = min_j > size_j ? min_j : size_j;

        for (let j = 0; j < max_j; j++) {
            for (let i = 0; i < max_i; i++) {
                if (worksheet.options.data[j] == null) {
                    worksheet.options.data[j] = [];
                }

                if (worksheet.options.data[j][i] == null) {
                    worksheet.options.data[j][i] = '';
                }
            }
        }

        // The new data can have more columns than the worksheet. The old rows get the new columns too, because the selection is
        // still on them. They get other arrays, because the new data can be the old arrays with more values.
        const added = max_i - worksheet.headers.length;
        if (added > 0) {
            const rows = worksheet.options.data;
            // The application can have added the options of the new columns already
            const properties = worksheet.options.columns.splice(worksheet.headers.length);
            worksheet.options.data = worksheet.records.map((record, y) => record.map((_, x) => rows[y]?.[x] ?? ''));
            try {
                applyQuietly(worksheet, () => worksheet.columns.insert(added, undefined, undefined, properties));
            } finally {
                worksheet.options.data = rows;
            }
        }

        // Reset containers
        worksheet.rows = [];
        worksheet.view.results = null;
        // All the new rows show, without the filters and the search. The build of the worksheet has neither yet.
        if (worksheet.filter) {
            worksheet.view.clearFilters();
        }
        if (worksheet.searchInput) {
            worksheet.searchInput.value = '';
        }
        worksheet.records = [];
        this.loads++;
        // The new cells add their formulas again
        worksheet.formulas.chain = {};
        worksheet.history.clear();

        // Reset data
        worksheet.tbody.innerHTML = '';

        let startNumber;
        let finalNumber;

        // Lazy loading
        if (worksheet.options.lazyLoading === true) {
            // Load only 100 records
            startNumber = 0;
            finalNumber = worksheet.options.data.length < 100 ? worksheet.options.data.length : 100;

            if (worksheet.options.pagination) {
                // pagination is declared as a number, and false turns it off as 0 does
                (worksheet.options as { pagination?: number | false }).pagination = false;
                console.error('Jspreadsheet: Pagination will be disable due the lazyLoading');
            }
        } else if (worksheet.options.pagination) {
            // Pagination
            if (!worksheet.view.pageNumber) {
                worksheet.view.pageNumber = 0;
            }
            // The new data can have fewer pages. updateTable adds the spare rows.
            const rows = worksheet.options.data.length + this.missingSpareRows();
            const lastPage = Math.max(0, Math.ceil(rows / worksheet.options.pagination) - 1);
            worksheet.view.pageNumber = Math.min(worksheet.view.pageNumber, lastPage);
            startNumber = worksheet.options.pagination * worksheet.view.pageNumber;
            finalNumber = worksheet.options.pagination * worksheet.view.pageNumber + worksheet.options.pagination;

            if (worksheet.options.data.length < finalNumber) {
                finalNumber = worksheet.options.data.length;
            }
        } else {
            startNumber = 0;
            finalNumber = worksheet.options.data.length;
        }

        // The cell names of the formulas are in upper case, and the checkboxes and radios have booleans, before the first formula
        // calculates. Each radio column has one checked radio.
        for (const row of worksheet.options.data) {
            for (const [x, value] of row.entries()) {
                const text = worksheet.formulas.toText(value);
                if (text !== value) {
                    row[x] = text;
                }
            }
        }
        for (const [x, { type }] of worksheet.options.columns.entries()) {
            if (type === 'checkbox' || type === 'radio') {
                for (const row of worksheet.options.data) {
                    row[x] = worksheet.cells.toData(x, row[x]);
                }
            }
        }
        // A merged range that is not valid, that goes past the last row or column, or that crosses an earlier range, is left out, as
        // in the row source mode
        const mergeCells = worksheet.options.mergeCells;
        const checked = mergeCells ? checkMerges(optionSpans(mergeCells), worksheet.headers.length, worksheet.options.data.length) : null;
        for (const key of checked?.refused ?? []) {
            delete mergeCells![key];
        }
        worksheet.cells.keepOneRadio([...worksheet.options.data.keys()]);

        // Append nodes to the HTML
        for (let j = 0; j < worksheet.options.data.length; j++) {
            // Create row
            const row = worksheet.rowManager.create(j, worksheet.options.data[j]);
            // Append line to the table
            if (j >= startNumber && j < finalNumber) {
                worksheet.tbody.appendChild(row.element);
            }
        }

        if (worksheet.options.lazyLoading === true) {
            // Do not create pagination with lazyloading activated
        } else if (worksheet.options.pagination) {
            worksheet.view.updatePagination();
        }

        // Merge cells
        if (checked) {
            worksheet.merges.build(checked.merges);
            reportRefusedMerges(checked.refused);
        }

        // Update the size of the grid
        worksheet.accessibility.updateGridSize();

        // The rows are new, so the tab stop of the grid is new. updateTable adds the spare rows and columns.
        worksheet.selection.dropMissing(this.missingSpareRows(), this.missingSpareColumns());
        worksheet.selection.updateTabStop();

        // The frozen rows are new, and the last frozen column shows the line of the frozen pane, also before a scroll
        worksheet.rowManager.updateFreeze();
        worksheet.columns.updateFrozenColumns();

        // Updata table with custom configurations if applicable
        worksheet.rowManager.keepError(() => this.updateTable());

        // A handler or the options can refuse the spare rows and columns
        worksheet.selection.dropMissing();
        if (worksheet.options.pagination) {
            const lastPage = Math.max(0, Math.ceil(worksheet.rows.length / worksheet.options.pagination) - 1);
            if (worksheet.view.pageNumber > lastPage) {
                worksheet.view.page(lastPage);
            }
        }
    }

    /** The number of empty rows that the end of the data needs for minSpareRows. */
    private missingSpareRows() {
        const { data, minSpareRows } = this.worksheet.options;
        if (!(minSpareRows! > 0)) {
            return 0;
        }
        const { length } = this.worksheet.headers;
        let blank = 0;
        while (blank < data.length && !data[data.length - 1 - blank]?.slice(0, length).some(Boolean)) {
            blank++;
        }
        return Math.max(0, minSpareRows! - blank);
    }

    /** The number of empty columns that the end of the data needs for minSpareCols. */
    private missingSpareColumns() {
        const { data, minSpareCols } = this.worksheet.options;
        if (!(minSpareCols! > 0)) {
            return 0;
        }
        const { length } = this.worksheet.headers;
        let blank = 0;
        while (blank < length && !data.some((row) => row?.[length - 1 - blank])) {
            blank++;
        }
        return Math.max(0, minSpareCols! - blank);
    }

    /**
     * Get the value of a cell.
     * @param cell - The cell name, for example "B3".
     * @param processedValue - Get the value that the cell shows instead of the data.
     */
    getValue(cell: string, processedValue?: boolean): CellValue | null {
        const worksheet = this.worksheet;

        if (typeof cell !== 'string') {
            return null;
        }

        const coords = getIdFromColumnName(cell);
        const x = coords[0];
        const y = coords[1];

        let value = null;

        if (x != null && y != null) {
            if (worksheet.records[y]?.[x] && processedValue) {
                value = getCellHtml(worksheet.records[y][x].element);
            } else {
                if (typeof worksheet.options.data[y]?.[x] !== 'undefined') {
                    value = worksheet.options.data[y][x];
                }
            }
        }

        return value;
    }

    /**
     * Get the value of a cell from its coordinates.
     * @param x - The column.
     * @param y - The row.
     * @param processedValue - Get the value that the cell shows instead of the data.
     */
    getValueFromCoords(x: number, y: number, processedValue?: boolean): CellValue | null {
        const worksheet = this.worksheet;

        let value = null;

        if (x != null && y != null) {
            if (worksheet.records[y]?.[x] && processedValue) {
                value = getCellHtml(worksheet.records[y][x].element);
            } else {
                if (typeof worksheet.options.data[y]?.[x] !== 'undefined') {
                    value = worksheet.options.data[y][x];
                }
            }
        }

        return value;
    }

    /**
     * Set the value of cells.
     * @param cell - The cell name, the td of the cell, or a list of cell names, tds or { x, y, value } objects.
     * @param value - The new value.
     * @param force - Also change read-only cells.
     */
    setValue(cell: Parameters<WorksheetInstance['setValue']>[0], value?: CellValue, force?: boolean): void {
        // The cells to change, with their coordinates as numbers, as for a cell name. A list can also be a NodeList.
        const cells: [number, number, CellValue | undefined][] = [];
        for (const item of typeof cell === 'string' || 'getAttribute' in cell ? [cell] : Object.values(cell)) {
            if (typeof item === 'string') {
                if (isCellName(item)) {
                    const columnId = getIdFromColumnName(item);
                    cells.push([columnId[0], columnId[1], value]);
                }
            } else if ('getAttribute' in item) {
                const x = item.getAttribute('data-x');
                const y = item.getAttribute('data-y');
                if (x != null && y != null) {
                    cells.push([parseInt(x), parseInt(y), value]);
                }
            } else if (item.x != null && item.y != null) {
                // An item without its own value gets the value argument
                cells.push([item.x, item.y, item.value != null ? item.value : value]);
            }
        }
        this.change(
            cells.map(([x, y, cellValue]) => ({ x, y, value: cellValue, force })),
            force
        );
    }

    /**
     * Change the values of cells in one step of the history.
     * @param cells - The cells. With force, a read-only cell changes too.
     * @param force - Whether the undo and the redo of the step change read-only cells too.
     */
    change(cells: { x: number; y: number; value: CellValue | undefined; force?: boolean }[], force?: boolean): void {
        this.worksheet.rowManager.complete(() => this.changeCells(cells, force));
    }

    /** change, without the errors of the render functions. */
    private changeCells(cells: { x: number; y: number; value: CellValue | undefined; force?: boolean }[], force?: boolean): void {
        const worksheet = this.worksheet;

        const records: HistoryCellChange[] = [];
        const changed: CellRecord[] = [];
        const step = { records, ...(force && { force }) };
        worksheet.history.collect(step, () => {
            const errors: unknown[] = [];
            try {
                for (const { x, y, value, force } of cells) {
                    worksheet.cells.change(x, y, value, records, changed, force);
                }
            } catch (error) {
                errors.push(error);
            }
            // Update all formulas in the chain, once after all changes, also when a handler throws
            worksheet.formulas.updateChain(changed, records, errors);
        });

        // Nothing changed, for example in a read-only cell
        if (!records.length) {
            return;
        }

        // Update history
        worksheet.history.addStep(step);

        // Update table with custom configurations if applicable
        this.updateTable();

        // On after changes
        const onafterchangesRecords = records.map((record) => {
            return {
                x: record.x,
                y: record.y,
                value: record.value,
                oldValue: record.oldValue,
            };
        });

        worksheet.dispatch('onafterchanges', worksheet, onafterchangesRecords);
    }

    /**
     * Set the value of a cell from its coordinates.
     * @param x - The column.
     * @param y - The row.
     * @param value - The new value.
     * @param force - Also change a read-only cell.
     */
    setValueFromCoords(x: number, y: number, value: CellValue, force?: boolean): void {
        this.change([{ x, y, value, force }], force);
    }

    /**
     * Get the data of the worksheet.
     * @param highlighted - Get only the highlighted cells.
     * @param processed - Get the values that the cells show instead of the data.
     * @param delimiter - Return text, with this delimiter between the columns.
     * @param asJson - Return the rows as objects, by column name.
     */
    // The public typings have one overload for each kind of result: rows of values, text with a delimiter, or objects with asJson
    get(highlighted?: boolean, processed?: boolean, delimiter?: string | null, asJson?: boolean) {
        const worksheet = this.worksheet;

        // Control vars
        const dataset: CellValue[][] = [];
        let py = 0;

        // Column length, from the rows with a record: in the row source mode, the frozen rows and the window
        let x = 0;
        forEachRecordRow(worksheet, (j) => {
            x = Math.max(x, worksheet.options.data[j].length);
        });

        // A column outside the column window has no cell. It is selected when the selection holds it, and it is empty.
        const bounds = worksheet.selection.bounds;
        function selectedOutside(i: number, j: number) {
            return !!bounds && i >= bounds[0] && i <= bounds[2] && j >= bounds[1] && j <= bounds[3];
        }

        // Go through the columns to get the data
        forEachRecordRow(worksheet, (j) => {
            let px = 0;
            for (let i = 0; i < x; i++) {
                const record = worksheet.records[j][i];
                // Cell selected or fullset
                if (!highlighted || (record ? record.element.classList.contains('highlight') : selectedOutside(i, j))) {
                    // Get value
                    if (!dataset[py]) {
                        dataset[py] = [];
                    }
                    if (!record) {
                        dataset[py][px] = '';
                    } else if (processed) {
                        dataset[py][px] = getCellHtml(record.element);
                    } else {
                        dataset[py][px] = worksheet.options.data[j][i];
                    }
                    px++;
                }
            }
            if (px > 0) {
                py++;
            }
        });

        if (delimiter) {
            return `${dataset
                .map((row) => {
                    return row.join(delimiter);
                })
                .join('\r\n')}\r\n`;
        }

        if (asJson) {
            return dataset.map((row) => {
                const resultRow: Record<number, CellValue> = {};

                row.forEach((item, index) => {
                    resultRow[index] = item;
                });

                return resultRow;
            });
        }

        return dataset;
    }

    getFromRange(range: string, processed?: boolean): CellValue[][] {
        const worksheet = this.worksheet;

        const coords = getCoordsFromRange(range);

        const dataset: CellValue[][] = [];

        for (let y = coords[1]; y <= coords[3]; y++) {
            dataset.push([]);

            for (let x = coords[0]; x <= coords[2]; x++) {
                // In the row source mode, a cell outside the window has no record, and is empty
                if (worksheet.rowSource && !worksheet.records[y]?.[x]) {
                    dataset[dataset.length - 1].push('');
                } else if (processed) {
                    dataset[dataset.length - 1].push(getCellHtml(worksheet.records[y][x].element));
                } else {
                    dataset[dataset.length - 1].push(worksheet.options.data[y][x]);
                }
            }
        }

        return dataset;
    }

    /**
     * Run after the cells change: add the spare rows and columns that minSpareRows and minSpareCols ask for, update the
     * footers and place the selection corner again.
     */
    updateTable() {
        const worksheet = this.worksheet;

        // Check for spare. An undo and a redo of a change also undo and redo the spare rows and columns that it added.
        const holds = worksheet.history.holdsSpare();
        const rows = holds ? 0 : this.missingSpareRows();
        if (rows) {
            worksheet.rowManager.insert(rows, undefined, undefined, true);
        }
        const columns = holds ? 0 : this.missingSpareColumns();
        if (columns) {
            worksheet.columns.insert(columns, undefined, undefined, undefined, true);
        }

        // Update footers
        if (worksheet.options.footers) {
            worksheet.formulas.setFooter();
        }

        if (worksheet.options.columns.length < worksheet.options.minDimensions[0]) {
            worksheet.options.minDimensions[0] = worksheet.options.columns.length;
        }

        // Update corner position
        setTimeout(() => {
            worksheet.selection.updateCorner();
        }, 0);
    }
}
