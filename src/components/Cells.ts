import { getCoordsFromCellName } from '../utils/helpers.js';
import { getIdFromColumnName, getColumnNameFromId } from '../utils/internalHelpers.js';
import { getMask, isFormula, isChecked } from '../utils/values.js';
import { formatDate, parseDate } from '../utils/dates.js';
import { markClippedLines } from '../utils/position.js';
import { render } from '../utils/mask.js';
import { getCellHtml, getShownInput, keepOwnName, nameInput } from '../utils/inputNames.js';
import type { CellRecord, HistoryCellChange, Worksheet } from '../types/internal';
import { forEachRecordRow } from './RowSource.js';
import type jspreadsheet from '../jspreadsheet';

// The date, then the date as text, then its parts
function validDate(date: jspreadsheet.CellValue | string[] | undefined) {
    date = `${date}`;
    if (date.substr(4, 1) === '-' && date.substr(7, 1) === '-') {
        return true;
    } else {
        date = date.split('-');
        // A text without a dash, such as a year, has one part. A part with only digits equals its number.
        // eslint-disable-next-line eqeqeq -- a text with only digits equals its number
        if (date[0].length === 4 && (date[0] as unknown) == Number(date[0]) && date[1]?.length === 2 && (date[1] as unknown) == Number(date[1])) {
            return true;
        }
    }
    return false;
}

// A document that no page shows, so the images in it do not load, and their handlers do not run
let inert: Document | undefined;

/**
 * Remove the scripts from HTML. The DOM converts a number or a boolean to text.
 */
function stripScript(html: jspreadsheet.CellValue | undefined) {
    inert ??= document.implementation.createHTMLDocument('');
    const element = inert.createElement('option');
    element.innerHTML = (html ?? '') as string;
    for (const script of element.querySelectorAll('script')) {
        script.remove();
    }
    return element.innerHTML;
}

/**
 * Secure formula
 */
function secureFormula(oldValue: string) {
    let newValue = '';
    let inside = 0;

    // for...of would read the string by code points, and this loop reads its UTF-16 code units
    // eslint-disable-next-line @typescript-eslint/prefer-for-of
    for (let i = 0; i < oldValue.length; i++) {
        if (oldValue[i] === '"') {
            if (inside === 0) {
                inside = 1;
            } else {
                inside = 0;
            }
        }

        if (inside === 1) {
            newValue += oldValue[i];
        } else {
            newValue += oldValue[i].toUpperCase();
        }
    }

    return newValue;
}

/** A radio cell that another one unchecked, and its change. */
interface Unchecked {
    cell: CellRecord;
    change: HistoryCellChange;
}

// The offset from the column of a cell to the column whose options the cell uses, when it is not 0. See getColumnIndex.
// An offset stays valid when a column outside a merged range is inserted, deleted or moved.
const cellColumns = new WeakMap();

// The start of the names of the radio columns, and their number. See getRadioName. A page can load the library twice, so the
// start has a random part.
const radioPrefix = `jss_radio_${Math.random().toString(36).slice(2, 10)}_`;
let radioNames = 0;

/**
 * The cells of a worksheet: creating and rendering them, the value that a cell shows, finding the td of a cell and its
 * label, and whether it is read-only.
 *
 * Each worksheet has one, as worksheet.cells. getCell, getCellFromCoords, getLabel, setReadOnly and isReadOnly call it.
 */
export class Cells {
    readonly worksheet: Worksheet;

    /** The radio cells that the last update unchecked, because it checked another cell of their column. */
    private readonly unchecked: Unchecked[] = [];

    /** The name of the radio inputs of each column, by its header, which moves with the column. */
    private readonly radioNames = new WeakMap<HTMLTableCellElement, string>();

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    /**
     * Make a cell read-only, or editable again.
     * @param cell - The cell name, for example "B3", or the td of the cell.
     * @param state - Whether the cell is read-only.
     */
    setReadOnly(cell: string | HTMLElement, state: boolean) {
        const worksheet = this.worksheet;

        let record;

        if (typeof cell === 'string') {
            const coords = getCoordsFromCellName(cell);

            record = worksheet.records[coords![1]!]?.[coords![0]];
        } else {
            const x = parseInt(cell.getAttribute('data-x'));
            const y = parseInt(cell.getAttribute('data-y'));

            record = worksheet.records[y][x];
        }

        // In the row source mode, a cell outside the window has no record
        if (!record) {
            return;
        }

        if (state) {
            record.element.classList.add('readonly');
        } else {
            record.element.classList.remove('readonly');
        }
    }

    /**
     * Check if a cell is read-only.
     * @param x - The column, or the cell name, for example "B3".
     * @param y - The row.
     */
    isReadOnly(x: number | string, y?: number): boolean {
        const worksheet = this.worksheet;

        if (typeof x === 'string' && typeof y === 'undefined') {
            const coords = getCoordsFromCellName(x);

            [x, y] = coords as [number, number];
        }

        return !!worksheet.records[y!]?.[x as number]?.element.classList.contains('readonly');
    }

    /**
     * Get the td of a cell.
     * @param x - The column, or the cell name, for example "B3".
     * @param y - The row.
     */
    // A cell name, or the coordinates of the cell
    get(x: number | string, y?: number) {
        if (typeof x === 'string') {
            // Convert in case name is excel liked ex. A10, BB92
            const cell = getIdFromColumnName(x);

            return this.find(cell[0], cell[1], x);
        }

        // y is set with the coordinates
        return this.find(x, y!);
    }

    /**
     * Get the td of a cell from its coordinates.
     * @param x - The column.
     * @param y - The row.
     */
    getFromCoords(x: number, y: number) {
        return this.find(x, y);
    }

    /** Get the td of a cell, or throw an error that names the cell when the table does not have it. */
    private find(x: number, y: number, name = `${x},${y}`) {
        const record = this.worksheet.records[y]?.[x];
        if (!record) {
            throw new Error(`Jspreadsheet: The table has no cell ${name}`);
        }
        return record.element;
    }

    /**
     * Get the text that a cell shows.
     * @param x - The column, or the cell name, for example "B3".
     * @param y - The row.
     */
    // A cell name, or the coordinates of the cell
    getLabel(x: number | string, y?: number) {
        const worksheet = this.worksheet;

        if (typeof x === 'string') {
            // Convert in case name is excel liked ex. A10, BB92
            const cell = getIdFromColumnName(x);

            x = cell[0];
            y = cell[1];
        }

        // y is set with the coordinates, and from the name
        const record = worksheet.records[y!]?.[x];
        return record ? getCellHtml(record.element) : '';
    }

    /**
     * Show the value of a cell again, for example the new result of its formula, as update shows it. It writes no data
     * and dispatches no event.
     */
    showValue(x: number, y: number) {
        const worksheet = this.worksheet;
        let value = worksheet.options.data[y][x];
        // The cell shows the secured formula, as create and update show it
        if (`${value}`.substr(0, 1) === '=' && worksheet.options.secureFormulas === true) {
            value = secureFormula(value as string);
        }
        const c = this.getColumnIndex(x, y);
        this.display(x, y, value, false, c, worksheet.options.columns?.[c]);
    }

    /** Show the value of a cell again after its data changed without the cell, also in a custom column. No event. */
    refreshValue(x: number, y: number) {
        const worksheet = this.worksheet;
        const column = worksheet.options.columns?.[this.getColumnIndex(x, y)];
        const editor = column && typeof column.type === 'object' ? (column.type as jspreadsheet.CustomEditor) : null;
        if (column && typeof editor?.updateCell === 'function') {
            this.inOwnElement(x, y, () =>
                worksheet.rowManager.leave(() => editor.updateCell!(worksheet.records[y][x].element, worksheet.options.data[y][x], x, y, worksheet, column))
            );
        }
        this.showValue(x, y);
    }

    /**
     * Show a value in a cell, as show does. A cell that a merged range covers shows the value in its own element, so the
     * range keeps the value of its first cell.
     */
    private display(
        x: number,
        y: number,
        value: jspreadsheet.CellValue | undefined,
        write: boolean,
        c: number,
        column: Worksheet['options']['columns'][number] | undefined
    ) {
        return this.inOwnElement(x, y, () => this.show(x, y, value, write, c, column));
    }

    /** Call an action on the cell (x, y). For a cell that a merged range covers, the record has the cell's own element meanwhile. */
    private inOwnElement<T>(x: number, y: number, action: () => T) {
        const own = this.worksheet.merges.ownElement(Number(x), Number(y));
        if (!own) {
            return action();
        }
        const record = this.worksheet.records[y][x];
        const shown = record.element;
        record.element = own;
        try {
            return action();
        } finally {
            record.element = shown;
        }
    }

    /**
     * Show a value in a cell, as its column type shows it, and call the render of the column. c is the column whose
     * options the cell uses, and column its options. With write, the data of the cell gets the value too. It returns the
     * value that the cell shows, which an image column changes to text.
     */
    private show(
        x: number,
        y: number,
        value: jspreadsheet.CellValue | undefined,
        write: boolean,
        c: number,
        column: Worksheet['options']['columns'][number] | undefined
    ) {
        const worksheet = this.worksheet;

        // The cell of an open editor shows the value when the editor closes
        if (worksheet.editor.defers(worksheet.records[y][x].element)) {
            if (column?.type === 'image') {
                value = `${value ?? ''}`;
            }
            if (write) {
                worksheet.options.data[y][x] = value as jspreadsheet.CellValue;
            }
            return value;
        }

        // A part of a merged range in the windows of the row source mode gets its own content before the change
        worksheet.rowSource?.texts.ownContent(x, y);

        // A custom editor can have setValue, which is not in the public typings
        const editor = (column && typeof column.type === 'object' ? column.type : null) as
            (jspreadsheet.CustomEditor & { setValue?: (cell: HTMLTableCellElement, value: jspreadsheet.CellValue | undefined) => void }) | null;
        if (editor) {
            // Update data and cell
            if (write) {
                worksheet.options.data[y][x] = value as jspreadsheet.CellValue;
            }
            if (typeof editor.setValue === 'function') {
                editor.setValue(worksheet.records[y][x].element, value);
            }
        } else {
            // Native functions
            if (column && (column.type === 'checkbox' || column.type === 'radio')) {
                const checked = isChecked(value);

                // Update data and cell
                const input = getShownInput(worksheet.records[y][x].element);
                // The application can show a text in place of the input
                if (input) {
                    input.checked = checked;
                }

                // A checked radio unchecks the other cells of its column
                if (column.type === 'radio' && write && checked) {
                    const others: number[] = [];
                    // The row source mode has values only for the rows of the window
                    forEachRecordRow(worksheet, (row) => {
                        const oldValue = worksheet.options.data[row][c];
                        // The formulas that name the other radios keep their results, because no change calculates them again
                        if (isChecked(oldValue)) {
                            worksheet.formulas.forget(c, row);
                        }
                        worksheet.options.data[row][c] = false;
                        const cell = worksheet.records[row][c];
                        if (row !== Number(y) && isChecked(oldValue) && cell) {
                            others.push(row);
                            this.unchecked.push({ cell, change: { x: c, y: row, col: c, row, value: false, oldValue, unchecked: true } });
                        }
                    });
                    worksheet.rowSource?.texts.uncheck(c);
                    // A render function can throw an error, so the data comes first
                    worksheet.options.data[y][x] = checked;
                    for (const row of others) {
                        // Also a cell outside the table, for example on another page, which is not in the group of the radio
                        this.showValue(c, row);
                    }
                }
                if (write) {
                    worksheet.options.data[y][x] = checked;
                }
            } else if (column?.type === 'dropdown') {
                // Update data and cell
                if (write) {
                    worksheet.options.data[y][x] = value as jspreadsheet.CellValue;
                }
                worksheet.records[y][x].element.textContent = this.getDropDownValue(c, value);
            } else if (column?.type === 'calendar') {
                // Update data and cell
                if (write) {
                    worksheet.options.data[y][x] = value as jspreadsheet.CellValue;
                }
                worksheet.records[y][x].element.textContent = this.formatCalendarValue(value, column.options?.format);
            } else if (column?.type === 'color') {
                // Update color
                if (write) {
                    worksheet.options.data[y][x] = value as jspreadsheet.CellValue;
                }
                // Render
                if (column.render === 'square') {
                    const color = document.createElement('div');
                    color.className = 'color';
                    color.style.backgroundColor = value as string;
                    worksheet.records[y][x].element.textContent = '';
                    worksheet.records[y][x].element.appendChild(color);
                } else {
                    worksheet.records[y][x].element.style.color = value as string;
                    worksheet.records[y][x].element.textContent = value as string;
                }
            } else if (column?.type === 'image') {
                // setValue without a value, or with null, clears the cell
                value = `${value ?? ''}`;
                if (write) {
                    worksheet.options.data[y][x] = value;
                }
                worksheet.records[y][x].element.innerHTML = '';
                if (value?.substr(0, 10) === 'data:image') {
                    const img = document.createElement('img');
                    img.src = value;
                    worksheet.records[y][x].element.appendChild(img);
                }
            } else {
                // Update data and cell
                if (write) {
                    worksheet.options.data[y][x] = value as jspreadsheet.CellValue;
                }
                // Label
                if (column?.type === 'html') {
                    worksheet.records[y][x].element.innerHTML = stripScript(this.parseValue(x, y, value, worksheet.records[y][x].element));
                } else {
                    if (worksheet.parent.config.parseHTML === true) {
                        worksheet.records[y][x].element.innerHTML = stripScript(this.parseValue(x, y, value, worksheet.records[y][x].element));
                    } else {
                        worksheet.records[y][x].element.textContent = this.parseValue(x, y, value, worksheet.records[y][x].element) as string;
                    }
                }
                // Handle big text inside a cell
                if (this.wraps(column, worksheet.records[y][x].element)) {
                    worksheet.records[y][x].element.style.whiteSpace = 'pre-wrap';
                } else {
                    worksheet.records[y][x].element.style.whiteSpace = '';
                }
            }
        }

        // Overflow
        // The column window can leave out the column on the left
        if (x > 0 && worksheet.records[y][x - 1]) {
            // A checkbox or a radio shows for each value
            const isShown = value || column?.type === 'checkbox' || column?.type === 'radio';
            worksheet.records[y][x - 1].element.style.overflow = isShown ? 'hidden' : '';
        }

        if (column && typeof column.render === 'function') {
            worksheet.rowManager.runRender(() => {
                // updateCell has read worksheet.records[y][x] already, so the cell is there
                column.render!(
                    (worksheet.records[y]?.[x] ? worksheet.records[y][x].element : null) as HTMLTableCellElement,
                    value,
                    parseInt(x),
                    parseInt(y),
                    worksheet,
                    column
                );
            });
        }

        // A part of a merged range in the windows shows the text of its range, or no text, after the render
        worksheet.rowSource?.texts.keep(x, y);
        // Another cell can show the text of the range of this cell
        worksheet.rowSource?.texts.refresh(x, y);

        const shown = worksheet.records[y]?.[x]?.element;
        if (shown) {
            keepOwnName(shown);
            markClippedLines([shown]);
        }

        // Accessible name of the active cell
        if (worksheet.selection.activeCell && shown === worksheet.selection.activeCell) {
            worksheet.accessibility.setCellLabel(worksheet.selection.activeCell);
        }

        return value;
    }

    /**
     * The name of the radio inputs of a column. The browser unchecks the other radios with the same name, so each column of
     * each worksheet in the document has its own.
     */
    private getRadioName(c: number) {
        const header = this.worksheet.headers[c];
        let name = this.radioNames.get(header);
        if (!name) {
            name = `${radioPrefix}${++radioNames}`;
            this.radioNames.set(header, name);
        }
        return name;
    }

    /**
     * The input of a checkbox or radio cell.
     * @param td - The cell. A click on the input changes it.
     * @param c - The column whose options the cell uses.
     */
    createInput(td: HTMLTableCellElement, c: number, value: jspreadsheet.CellValue) {
        const worksheet = this.worksheet;
        const column = worksheet.options.columns[c];
        const element = document.createElement('input');
        element.type = column.type as string;
        const name = column.type === 'radio' ? this.getRadioName(c) : `c${c}`;
        element.name = name;
        element.checked = isChecked(value);
        element.onclick = () => {
            try {
                worksheet.setValue(td, element.checked);
            } finally {
                this.syncInput(td, element, name);
            }
        };

        if (column.readOnly === true || worksheet.options.editable === false) {
            element.setAttribute('disabled', 'disabled');
        }

        nameInput(element, td);
        return element;
    }

    /**
     * Keep one checked radio in each radio column, as the browser does: the last one of the new rows. The data of the other rows
     * gets false, and their cells show it. A cell that a merged range covers shows no radio, so it stays checked only when no
     * other one is.
     * @param rows - The new rows, in their order.
     * @param columns - The columns to look at. All columns by default.
     * @param unchecked - Gets the cells that had the value true before, before they show the new value.
     * @param shows - Whether the cells show the new value. When false, the caller calls showCells.
     */
    keepOneRadio(rows: number[], columns: Iterable<number> = this.worksheet.options.columns.keys(), unchecked: CellRecord[] = [], shows = true) {
        const worksheet = this.worksheet;
        const { options, records } = worksheet;
        for (const x of columns) {
            if (options.columns[x]?.type !== 'radio') {
                continue;
            }
            const isCovered = worksheet.merges.coveredRows(x);
            const checked = rows.filter((y) => isChecked(options.data[y]?.[x]));
            if (!checked.length) {
                continue;
            }
            let last = checked.filter((y) => !isCovered(y)).at(-1);
            if (last === undefined) {
                forEachRecordRow(worksheet, (y) => {
                    if (isChecked(options.data[y]?.[x]) && !isCovered(y)) {
                        last = y;
                    }
                });
            }
            const shown = last !== undefined;
            last ??= checked.at(-1)!;
            function uncheck(y: number) {
                if (y !== last && isChecked(options.data[y]?.[x])) {
                    options.data[y][x] = false;
                    const cell = records[y]?.[x];
                    if (cell) {
                        unchecked.push(cell);
                    }
                }
            }
            rows.forEach(uncheck);
            forEachRecordRow(worksheet, uncheck);
            // The application can give the same array for several rows
            options.data[last][x] = true;
            if (shown) {
                worksheet.rowSource?.texts.uncheck(x, last);
            }
        }
        const shown = this.setRadios(unchecked, false);
        if (shows) {
            this.showCells(shown);
        }
    }

    /**
     * Check or uncheck radio cells without an event, and show the formulas that name them. A cell that left the table stays as
     * it is.
     */
    showRadios(radios: CellRecord[], checked: boolean) {
        // A render function can throw an error, so the data comes first
        this.showCells(this.setRadios(radios, checked));
    }

    /**
     * Check or uncheck radio cells in the data. They show it with showCells.
     * @returns The cells that are in the table.
     */
    setRadios(radios: CellRecord[], checked: boolean) {
        const { formulas, options } = this.worksheet;
        const cells = this.getAttached(radios);
        for (const { x, y } of cells) {
            formulas.forget(x, y);
            options.data[y][x] = checked;
        }
        return cells;
    }

    /** The cells that did not leave the table. */
    private getAttached(cells: CellRecord[]) {
        const { records } = this.worksheet;
        return cells.filter((cell) => records[cell.y]?.[cell.x] === cell);
    }

    /** Show the values of cells, and the formulas that name them, without an event. */
    showCells(cells: CellRecord[]) {
        const worksheet = this.worksheet;
        const shown = this.getAttached(cells);
        for (const { x, y } of shown) {
            this.showValue(x, y);
        }
        if (shown.length) {
            worksheet.formulas.showDependents(shown.map(({ x, y }) => getColumnNameFromId([x, y])));
        }
    }

    /**
     * After a click on a checkbox or a radio. The browser changes the input before the cell, and the cell can keep its value or
     * get another one, for example from onbeforechange. Then the input shows the value of the cell. For a radio, so do the
     * others of its column, because the browser unchecked one of them.
     * @param td - The cell that createInput got. An input in another cell of a merged range has the first cell of the range.
     * @param name - The name that the input of a radio got. The application can change it.
     */
    private syncInput(td: HTMLTableCellElement, element: HTMLInputElement, name: string) {
        const { worksheet } = this;
        const { records } = worksheet;
        const { data } = worksheet.options;
        if (element.type === 'radio') {
            // A handler can have moved the column, or deleted the cell
            const x = worksheet.headers.findIndex((header) => this.radioNames.get(header) === name);
            forEachRecordRow(worksheet, (y) => {
                // Another radio of the group does not uncheck the input of a merged range that starts outside the window
                if (worksheet.rowSource?.texts.isMoved(x, y)) {
                    return;
                }
                const cell = records[y]?.[x] && (worksheet.merges.ownElement(x, y) ?? records[y][x].element);
                const input = cell && getShownInput(cell);
                if (input) {
                    input.checked = isChecked(data[y][x]);
                }
            });
        }
        const x = parseInt(td.getAttribute('data-x'));
        const y = parseInt(td.getAttribute('data-y'));
        if (records[y]?.[x] && (records[y][x].element === td || worksheet.rowSource) && data[y]) {
            element.checked = isChecked(data[y][x]);
        }
    }

    /**
     * Render a cell again when getColumnIndex gives another column for it.
     * A setting changes only when the options of the two columns are different for it,
     * so a value from setReadOnly or setStyle stays.
     */
    render(x: number, y: number) {
        const worksheet = this.worksheet;

        x = parseInt(x);

        const element = worksheet.records[y][x].element;
        const previous = x + (cellColumns.get(element) || 0);
        const c = this.getColumnIndex(x, y);
        if (c === previous) {
            return;
        }

        // The editor is for the other column, so it closes, as when the cell no longer shows
        if (worksheet.editor?.cell === element) {
            worksheet.editor.detach();
        }

        const td = this.create(x, y, worksheet.options.data[y][x], true);

        function getOptions(i: number) {
            return worksheet.options.columns?.[i] || {};
        }
        const before = getOptions(previous);
        const after = getOptions(c);

        if ((before.readOnly === true) !== (after.readOnly === true)) {
            element.classList.toggle('readonly', after.readOnly === true);
        }
        if (before.align !== after.align) {
            element.style.textAlign = td.style.textAlign;
        }
        if (this.wraps(before, element) !== this.wraps(after, td)) {
            element.style.whiteSpace = td.style.whiteSpace;
            markClippedLines([element]);
        }
        if (before.type === 'color' || after.type === 'color') {
            element.style.color = td.style.color;
        }
        element.classList.toggle('red', td.classList.contains('red'));
        element.classList.toggle('jss_dropdown', td.classList.contains('jss_dropdown'));

        element.innerHTML = '';
        while (td.firstChild) {
            element.appendChild(td.firstChild);
        }

        if (c === x) {
            cellColumns.delete(element);
        } else {
            cellColumns.set(element, c - x);
        }

        // The cell has new content, which the handler can change as for a new cell
        worksheet.dispatch('oncreatecell', worksheet, element, x, y, worksheet.options.data[y][x]);
        keepOwnName(element);
    }

    /**
     * Get dropdown value from key
     */
    private getDropDownValue(column: number, key: unknown) {
        const worksheet = this.worksheet;

        const value = [];

        if (worksheet.options.columns?.[column]?.source) {
            // Create array from source
            const combo = [];
            const source = worksheet.options.columns[column].source;

            for (const option of source) {
                if (typeof option === 'object') {
                    combo[option.id] = option.name;
                } else {
                    combo[option] = option;
                }
            }

            // Guarantee single multiple compatibility
            const delimiter = worksheet.options.columns[column].delimiter || ';';
            const keys = Array.isArray(key) ? key : `${key}`.split(delimiter);

            for (const optionKey of keys) {
                if (typeof optionKey === 'object') {
                    value.push(combo[optionKey.id]);
                } else {
                    if (combo[optionKey]) {
                        value.push(combo[optionKey]);
                    }
                }
            }
        } else {
            console.error('Invalid column');
        }

        const displayDelimiter = worksheet.options.columns[column].delimiter || '; ';
        return value.length > 0 ? value.join(displayDelimiter) : '';
    }

    // The DOM converts a number or a boolean value to text, so value is cast to text where the DOM takes text
    create(i: number, j: number, value: jspreadsheet.CellValue, silent?: boolean) {
        const worksheet = this.worksheet;

        // Column options
        const c = this.getColumnIndex(i, j);
        const column = worksheet.options.columns?.[c];

        // Create cell and properties
        const td = document.createElement('td');
        if (c !== i) {
            cellColumns.set(td, c - parseInt(i));
        }
        td.setAttribute('data-x', i);
        td.setAttribute('data-y', j);
        td.setAttribute('aria-colindex', i + 2);

        if (worksheet.headers[i].style.display === 'none') {
            td.style.display = 'none';
        }
        // Security
        if (`${value}`.substr(0, 1) === '=' && worksheet.options.secureFormulas === true) {
            const val = secureFormula(value as string);
            if (val !== value) {
                // Update the data container
                value = val;
            }
        }

        // Text align, before the content, so that the formatValue hook can change it
        const defaultAlign = worksheet.options.defaultColAlign || 'center';
        const colAlign = column?.align || defaultAlign;
        // With defaultAlignByClass, the class of the table gives the default alignment, and the cell needs no inline style
        if (colAlign !== defaultAlign || worksheet.options.defaultAlignByClass !== true) {
            td.style.textAlign = colAlign;
        }

        // Custom column
        if (column && typeof column.type === 'object') {
            if (worksheet.parent.config.parseHTML === true) {
                td.innerHTML = stripScript(value);
            } else {
                td.textContent = value as string;
            }
            if (typeof column.type.createCell === 'function') {
                const { type } = column;
                worksheet.rowManager.leave(() => type.createCell!(td, value, parseInt(i), parseInt(j), worksheet, column));
            }
        } else {
            // Hidden column
            if (column?.type === 'hidden') {
                // showColumn can show the column
                td.style.display = worksheet.headers[i]?.style.display ?? 'none';
                if (worksheet.parent.config.parseHTML === true) {
                    td.innerHTML = stripScript(this.parseValue(i, j, value, td));
                } else {
                    td.textContent = this.parseValue(i, j, value, td) as string;
                }
            } else if (column && (column.type === 'checkbox' || column.type === 'radio')) {
                const element = this.createInput(td, c, value);

                // Append to the table
                td.appendChild(element);
                // Make sure the values are correct
                // The first cell of a merged range can be in a row outside the window, which has no data
                if (worksheet.options.data[j]) {
                    worksheet.options.data[j][i] = element.checked;
                }
            } else if (column?.type === 'calendar') {
                td.textContent = this.formatCalendarValue(value, column.options?.format);
            } else if (column?.type === 'dropdown') {
                // Create dropdown cell
                td.classList.add('jss_dropdown');
                td.textContent = this.getDropDownValue(c, value);
            } else if (column?.type === 'color') {
                if (column.render === 'square') {
                    const color = document.createElement('div');
                    color.className = 'color';
                    color.style.backgroundColor = value as string;
                    td.appendChild(color);
                } else {
                    td.style.color = value as string;
                    td.textContent = value as string;
                }
            } else if (column?.type === 'image') {
                // The value can be a number or a boolean
                if (value && `${value}`.substr(0, 10) === 'data:image') {
                    const img = document.createElement('img');
                    img.src = value as string;
                    td.appendChild(img);
                }
            } else {
                if (column?.type === 'html') {
                    td.innerHTML = stripScript(this.parseValue(i, j, value, td));
                } else {
                    if (worksheet.parent.config.parseHTML === true) {
                        td.innerHTML = stripScript(this.parseValue(i, j, value, td));
                    } else {
                        td.textContent = this.parseValue(i, j, value, td) as string;
                    }
                }
            }
        }

        // Readonly
        if (column?.readOnly === true) {
            td.className = 'readonly';
        }

        // Wrap option
        if (this.wraps(column, td)) {
            td.style.whiteSpace = 'pre-wrap';
        }

        // Overflow
        if (i > 0) {
            if (worksheet.options.textOverflow === true) {
                if (value || td.innerHTML) {
                    // The column window can leave out the column on the left, and the row window the row
                    const left = worksheet.records[j]?.[i - 1];
                    if (left) {
                        left.element.style.overflow = 'hidden';
                    }
                } else {
                    if (i === worksheet.options.columns.length - 1) {
                        td.style.overflow = 'hidden';
                    }
                }
            }
        }

        // A cell whose content is rendered again keeps its element, so the event is not sent again
        if (!silent) {
            worksheet.dispatch('oncreatecell', worksheet, td, i, j, value);
            keepOwnName(td);
        }

        return td;
    }

    /**
     * Change the value of a cell for a change of the user or of the application, and keep what changed: the cell, and the radio
     * cell that it unchecks. A cell that did not change, such as a read-only cell, is not kept.
     * @param records - Gets the changes, for the history and for onafterchanges.
     * @param changed - Gets the changed cells, for the formulas that name them.
     * @param force - Also change a read-only cell.
     */
    change(x: number, y: number, value: jspreadsheet.CellValue | undefined, records: HistoryCellChange[], changed: CellRecord[], force?: boolean) {
        this.update(x, y, value, force, (record, unchecked) => {
            // The undo goes from the last record to the first one, so it checks the old radio after it unchecks the new one
            for (const other of unchecked) {
                records.push(other.change);
                changed.push(other.cell);
            }
            records.push(record);
            changed.push(this.worksheet.records[record.y]?.[record.x]);
        });
    }

    /**
     * The place of a cell that gets a value, after a handler of an earlier change can have moved it.
     * @param cell - The cell before the first change, or undefined when it was not there.
     * @param x - Its column at that time.
     * @param y - Its row at that time.
     * @param loads - worksheet.data.loads at that time. After setData, the new cell of the same place gets the value.
     * @returns The column and the row, or null for a deleted cell.
     */
    placeOf(cell: CellRecord | undefined, x: number, y: number, loads: number): [number, number] | null {
        const { data, records, rowSource } = this.worksheet;
        if (!cell || rowSource) {
            return [x, y];
        }
        if (data.loads !== loads) {
            return records[y]?.[x] ? [x, y] : null;
        }
        return records[cell.y]?.[cell.x] === cell ? [cell.x, cell.y] : null;
    }

    /**
     * Set the values of a row or a column, each with setValue. A handler of an earlier change can move or delete the other cells. The
     * cells that a change adds after the last one, for example with minSpareRows, get the next values.
     * @param values - The values. Null and undefined keep the value of the cell.
     * @param length - The number of cells in the row or the column.
     * @param at - Gives the column and the row of the cell at an index.
     * @param force - Also change read-only cells.
     */
    setLine(values: (jspreadsheet.CellValue | null)[], length: number, at: (index: number) => [number, number], force?: boolean) {
        const { worksheet } = this;
        function cellAt([x, y]: [number, number]): CellRecord | undefined {
            return worksheet.records[y]?.[x];
        }
        const cells = Array.from({ length }, (_, i) => cellAt(at(i)));
        const known = new Set(cells);
        const { loads } = worksheet.data;
        // An object with the values by index has no length
        for (let i = 0; i < length || i < values.length || i in values; i++) {
            if (i >= length) {
                // The cell after the last one that the table still has
                let last: [number, number] | null = null;
                for (let k = i - 1; k >= 0 && !last; k--) {
                    last = this.placeOf(cells[k], ...at(k), loads);
                }
                const [dx, dy] = [at(1)[0] - at(0)[0], at(1)[1] - at(0)[1]];
                const next = last && cellAt([last[0] + dx, last[1] + dy]);
                if (!next || known.has(next)) {
                    break;
                }
                known.add(next);
                cells.push(next);
            }
            const place = values[i] != null && this.placeOf(cells[i], ...at(i), loads);
            if (place) {
                worksheet.setValueFromCoords(parseInt(place[0]), parseInt(place[1]), values[i]!, force);
            }
        }
    }

    /**
     * Update the content of a cell.
     * @param x - The column.
     * @param y - The row.
     * @param value - The new value.
     * @param force - Also update a read-only cell.
     * @param keep - Gets the change and the radio cells that the cell unchecks, before the onchange handlers, which can add
     * records to the history.
     * @param isWanted - Called after onbeforechange, whose handler can change the worksheet. With false, the cell keeps its value.
     */
    // setValue without a value clears the cell, and the data keeps undefined. The DOM converts a number, a boolean or
    // undefined to text, so value is cast to text where the DOM takes text.
    update(
        x: number,
        y: number,
        value: jspreadsheet.CellValue | undefined,
        force?: boolean,
        keep?: (record: HistoryCellChange, unchecked: Unchecked[]) => void,
        isWanted?: () => boolean
    ) {
        const worksheet = this.worksheet;

        // A cell that the worksheet does not have, or that a handler of an earlier change deleted. In the row source mode, a row
        // outside the window has no record: the application keeps its values.
        if (!worksheet.records[y]?.[x]) {
            return null;
        }

        // Column options
        let c = this.getColumnIndex(x, y);
        let column = worksheet.options.columns?.[c];

        let record: HistoryCellChange | null = null;

        // A read-only cell does not change, and has no record
        if (worksheet.records[y][x].element.classList.contains('readonly') === true && !force) {
            // Do nothing
        } else {
            // Security
            if (`${value}`.substr(0, 1) === '=' && worksheet.options.secureFormulas === true) {
                const val = secureFormula(value as string);
                if (val !== value) {
                    // Update the data container
                    value = val;
                }
            }
            value = worksheet.formulas.toText(value);

            // On change
            const cell = worksheet.records[y][x];
            const { loads } = worksheet.data;
            const val = worksheet.dispatch('onbeforechange', worksheet, cell.element, x, y, value);

            // False cancels the change, and another value is the new value
            if (val === false || isWanted?.() === false) {
                return null;
            }
            if (val != null) {
                value = worksheet.formulas.toText(val);
            }

            // The handler can have moved or deleted the cell. After setData, and for a row that the row source mode refreshes, the
            // new cell of the same place gets the value.
            if (worksheet.records[y]?.[x] !== cell) {
                if (!worksheet.rowSource && worksheet.data.loads === loads) {
                    ({ x, y } = cell);
                    if (worksheet.records[y]?.[x] !== cell) {
                        return null;
                    }
                } else if (!worksheet.records[y]?.[x]) {
                    return null;
                }
                c = this.getColumnIndex(x, y);
                column = worksheet.options.columns?.[c];
            }

            const editor = column && typeof column.type === 'object' ? column.type : null;
            if (column && typeof editor?.updateCell === 'function') {
                const result = this.inOwnElement(x, y, () =>
                    worksheet.rowManager.leave(() => editor.updateCell!(worksheet.records[y][x].element, value, parseInt(x), parseInt(y), worksheet, column))
                );

                if (result !== undefined) {
                    value = worksheet.formulas.toText(result);
                }
            }

            // History format
            const oldValue = worksheet.options.data[y][x];
            record = {
                x,
                y,
                col: x,
                row: y,
                value,
                oldValue,
            };
            worksheet.history.place(record, worksheet.records[y]?.[x]);

            // A render function that throws can leave cells of an earlier change
            this.unchecked.length = 0;
            worksheet.formulas.forget(x, y);
            let error: { thrown: unknown } | null = null;
            try {
                value = this.display(x, y, value, true, c, column);
            } catch (thrown) {
                // The cell has its new value already when a render function throws, so an undo can take it back
                if (Object.is(worksheet.options.data[y]?.[x], oldValue)) {
                    throw thrown;
                }
                error = { thrown };
            }
            // A formula that only calculates again keeps its text
            if (!Object.is(value, oldValue)) {
                worksheet.merges.noteWrite(worksheet.records[y]?.[x]);
            }
            // An onchange handler can change another radio
            const others = this.unchecked.splice(0);
            for (const other of others) {
                worksheet.history.place(other.change, other.cell);
            }
            if (others.length) {
                // The undo goes from the last change to the first one, so it checks the old radio after it unchecks this one
                worksheet.history.place(record, worksheet.records[y]?.[x]);
            }
            keep?.(record, others);
            if (error) {
                throw error.thrown;
            }

            // On change. updateCell has read worksheet.records[y][x] already, so the cell is there.
            worksheet.dispatch(
                'onchange',
                worksheet,
                (worksheet.records[y]?.[x] ? worksheet.records[y][x].element : null) as HTMLTableCellElement,
                x,
                y,
                value,
                oldValue
            );
        }

        return record;
    }

    /**
     * The value that the data gets for a value of the application, as create writes it: an empty text for a missing value,
     * a boolean in a checkbox or radio column, and upper case for the cell names of a formula. So a formula that calculates before create finds it too.
     */
    toData(x: number, value: jspreadsheet.CellValue | undefined) {
        const type = this.worksheet.options.columns?.[x]?.type;
        if (type === 'checkbox' || type === 'radio') {
            return isChecked(value);
        }
        return this.worksheet.formulas.toText(value ?? '');
    }

    /** The values of a new column x, as toData gives them. Of a radio column, only the last checked cell is checked. */
    toColumnData(x: number, values: (jspreadsheet.CellValue | undefined)[]) {
        const data = values.map((value) => this.toData(x, value));
        const last = data.lastIndexOf(true);
        return this.worksheet.options.columns?.[x]?.type === 'radio' ? data.map((_, y) => y === last) : data;
    }

    /**
     * Get the column whose options a cell uses. The first cell of a merged range whose first column has the
     * type hidden uses the options of the first visible column of the range, because it shows the range.
     * A checkbox or radio column is not used, because these types write a boolean to the data of the cell.
     * In the row source mode, the range comes from the merged ranges of the sheet, because the table merges only the
     * part of a range in the window, under the name of its first cell in the window.
     */
    getColumnIndex(x: number, y: number) {
        const worksheet = this.worksheet;

        x = parseInt(x);

        if (worksheet.options.columns?.[x]?.type === 'hidden') {
            let colspan: number;
            if (worksheet.rowSource) {
                const range = worksheet.rowSource.mergeAt(x, y);
                colspan = range?.[0] === x && range[1] === y ? range[2] - x + 1 : 0;
            } else {
                colspan = worksheet.options.mergeCells?.[getColumnNameFromId([x, y])]?.[0] || 0;
            }
            if (colspan) {
                for (let i = x + 1; i < x + colspan; i++) {
                    if (worksheet.headers[i] && worksheet.headers[i].style.display !== 'none' && worksheet.options.columns[i]?.type !== 'hidden') {
                        if (
                            worksheet.options.columns[i] &&
                            (worksheet.options.columns[i].type === 'checkbox' || worksheet.options.columns[i].type === 'radio')
                        ) {
                            break;
                        }
                        return i;
                    }
                }
            }
        }

        return x;
    }

    /**
     * The text of a calendar cell: its date in the format of the column. A value that is not a date in the ISO format,
     * such as "05/03/2024", is read with the format of the column.
     * @param value - The value of the cell.
     * @param format - The format of the column, such as "DD/MM/YYYY".
     */
    formatCalendarValue(value: jspreadsheet.CellValue | undefined, format: string | undefined) {
        const date = validDate(value) ? value : parseDate(`${value ?? ''}`, format || 'YYYY-MM-DD');
        // A value that is not a date shows as it is
        return formatDate(date || value, format) || `${value ?? ''}`;
    }

    /**
     * The cell wraps its text: with the wordWrap option of the worksheet or of the column, or when the text is longer
     * than 200 characters, unless the worksheet option wrapLongText is false. A column with wordWrap false never wraps.
     */
    private wraps(column: jspreadsheet.Column | undefined, cell: HTMLElement) {
        const options = this.worksheet.options;
        if (column?.wordWrap === false) {
            return false;
        }
        return options.wordWrap === true || column?.wordWrap === true || (options.wrapLongText !== false && cell.innerHTML.length > 200);
    }

    /**
     * The value that a cell shows: the result of a formula, then the text of the formatValue hook, or the value with the mask
     * of the column. The DOM converts a number, a boolean or undefined to text.
     */
    parseValue(i: number, j: number, value: jspreadsheet.CellValue | undefined, cell?: HTMLElement) {
        const worksheet = this.worksheet;

        if (`${value}`.substr(0, 1) === '=' && worksheet.parent.config.parseFormulas !== false) {
            // The cell shows the result as text, as the DOM converts it. An array from a range shows its items with commas.
            value = worksheet.formulas.execute(value as string, i, j, true) as jspreadsheet.CellValue;
        }

        // Column options
        const options = worksheet.options.columns?.[this.getColumnIndex(i, j)];

        // A hidden column shows its value when the cell is created, and the update keeps that
        const formatValue = worksheet.parent.config.formatValue;
        if (typeof formatValue === 'function' && options?.type !== 'hidden') {
            // A caller can give the coordinates as text
            const text = worksheet.rowManager.leave(() => formatValue(worksheet, Number(i), Number(j), value, cell));
            if (text !== undefined) {
                // The color of a section of the mask does not apply to the text of the hook
                cell?.classList.remove('red');
                return text;
            }
        }
        if (options && !isFormula(value)) {
            // Mask options
            const opt = getMask(options);
            if (opt) {
                const masked = render(value, opt);
                value = masked.text;
                // The color of the section of the format, such as [Red]
                if (cell) {
                    if (masked.color === 'red') {
                        cell.classList.add('red');
                    } else {
                        cell.classList.remove('red');
                    }
                }
            }
        }

        return value;
    }
}
