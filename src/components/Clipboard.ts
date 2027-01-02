import { parseDate, toDateParts } from '../utils/dates.js';
import { parseCSV } from '../utils/helpers.js';
import { getColumnNameFromId } from '../utils/internalHelpers.js';
import { getStyleText, setStyleText } from '../utils/position.js';
import { getCellHtml } from '../utils/inputNames.js';
import type jspreadsheet from '../jspreadsheet';
import type { CellRecord, HistoryCellChange, Worksheet } from '../types/internal';

/** The changes of a paste for the history: of the values and of the styles. */
type PasteStep = { records: HistoryCellChange[]; newStyle: Record<string, string>; oldStyle: Record<string, string> };

/** The rows of a paste, the style of each value, by row, and whether each value can be left out. */
type PasteContent = { rows: jspreadsheet.CellValue[][]; style: string[] | null; spare: boolean[][] };

/** A value that a paste wrote, with its cell, which has no record outside the windows of the row source mode, and its place. */
type PastedValue = { cell: CellRecord | undefined; x: number; y: number; value: jspreadsheet.CellValue };

/** The last column and the last row for the repeated values of a paste. Null when it does not repeat them in this direction. */
type PasteEnd = [lastColumn: number | null, lastRow: number | null];

/**
 * Put a text in double quotes when it has the delimiter, a comma, a line break or a double quote, and double the double
 * quotes in it. A value that is not text stays as it is.
 * @param div - The delimiter, as a regular expression.
 */
function quote<T>(value: T, div: RegExp): T | string {
    // Only text has match
    const text = value as unknown as string;
    if (text.match && (text.match(div) || text.match(/,/g) || text.match(/\n/) || text.match(/"/))) {
        return `"${text.replace(new RegExp('"', 'g'), '""')}"`;
    }
    return value;
}

/**
 * Repeat the rows and the styles of a paste to fill the selection, when the selection is a multiple of their width or
 * their height.
 * @param spare - Whether each value can be left out, by row: see Clipboard.pasteRows.
 * @param w - The width of the selection.
 * @param h - The height of the selection.
 */
function repeatToSelection<T>(rows: T[][], style: string[] | null, spare: boolean[][], w: number, h: number) {
    const srcW = rows[0].length;
    const repeatColumns = w > 1 && Number.isInteger(w / srcW) ? w / srcW : 1;
    if (repeatColumns > 1) {
        if (style) {
            const newStyle = [];
            for (let i = 0; i < style.length; i += srcW) {
                const chunk = style.slice(i, i + srcW);
                for (let j = 0; j < repeatColumns; j++) {
                    newStyle.push(...chunk);
                }
            }
            style = newStyle;
        }
        rows = rows.map((row) => Array.from({ length: repeatColumns * row.length }, (_, i) => row[i % row.length]));
        spare = spare.map((row) => Array.from({ length: repeatColumns * row.length }, (_, i) => row[i] ?? true));
    }
    const srcH = rows.length;
    const repeatRows = h > 1 && Number.isInteger(h / srcH) ? h / srcH : 1;
    if (repeatRows > 1) {
        if (style) {
            const newStyle = [];
            for (let j = 0; j < repeatRows; j++) {
                newStyle.push(...style);
            }
            style = newStyle;
        }
        const { length } = rows;
        rows = Array.from({ length: repeatRows * srcH }, (_, j) => rows[j % length]);
        spare = Array.from({ length: repeatRows * srcH }, (_, j) => spare[j] ?? spare[j % length].map(() => true));
    }

    return { rows, style, spare, repeatColumns, repeatRows };
}

/**
 * The hash of the text with the shown values that the last copy of a worksheet put on the system clipboard, and whether a
 * merged range covers each copied cell, by row. Other worksheets paste this text too.
 */
let lastCopy: { hash: number; covered: boolean[] } | null = null;

/**
 * The clipboard of a worksheet: the text it copied last, the styles of the copied cells, the hidden textarea that puts
 * text on the system clipboard, and the dashed border around the copied cells. It copies the selected cells, and pastes
 * text into the worksheet.
 *
 * Each worksheet has one, as worksheet.clipboard. copy, paste and download call it.
 */
export class Clipboard {
    readonly worksheet: Worksheet;

    /** The text of the last copy, or an empty string before the first copy. */
    data = '';

    /** The hash of data, or null before the first copy. A paste compares it with the hash of the pasted text. */
    hash: number | null = null;

    /** The text that the last copy gives the system clipboard for data, or null before the first copy. */
    private text: string | null = null;

    /** The styles of the copied cells, one entry for each cell, by row. */
    style: string[] = [];

    /** Whether a merged range covers each copied cell, by row. */
    private covered: boolean[] = [];

    /** The hidden textarea that the copy selects, to put the text on the system clipboard. */
    textarea: HTMLTextAreaElement;

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
        this.textarea = document.createElement('textarea');
        this.textarea.className = 'jss_textarea';
        this.textarea.tabIndex = -1;
        this.textarea.ariaHidden = 'true';
    }

    /**
     * Keep the text of a copy and the styles of its cells.
     * @param text - The same text for the system clipboard, where an empty last row has a line break.
     */
    keep(data: string, style: string[], text = data) {
        this.data = data;
        this.text = text;
        this.style = style;
        this.covered = [];
        lastCopy = null;
        this.hash = hashText(data);
    }

    /**
     * Keep which cells of the copy a merged range covers, after keep.
     * @param shown - The text on the clipboard, which also has a value for each covered cell.
     */
    private keepCovered(covered: boolean[], shown: string) {
        this.covered = covered;
        lastCopy = { hash: hashText(shown), covered };
    }

    /** Whether text is the text of the last copy, so that a paste of it can use the data and the styles of the copy. */
    matches(text: string) {
        const hash = hashText(text);
        return hash === this.hash || (this.text !== null && hash === hashText(this.text));
    }

    /** Put text on the system clipboard. An empty text would leave the clipboard as it is. */
    write(text: string) {
        this.textarea.value = text;
        this.textarea.select();
        document.execCommand('copy');
    }

    /** Draw the dashed border around the copied cells, from the borders of their selection. */
    showBorder(cells: { element: HTMLTableCellElement }[]) {
        for (const cell of cells) {
            cell.element.classList.add('copying');
            if (cell.element.classList.contains('highlight-left')) {
                cell.element.classList.add('copying-left');
            }
            if (cell.element.classList.contains('highlight-right')) {
                cell.element.classList.add('copying-right');
            }
            if (cell.element.classList.contains('highlight-top')) {
                cell.element.classList.add('copying-top');
            }
            if (cell.element.classList.contains('highlight-bottom')) {
                cell.element.classList.add('copying-bottom');
            }
        }
    }

    /** Remove the dashed border from the cells of every worksheet in the document: there is one system clipboard. */
    clearBorder() {
        const copying = document.querySelectorAll('.jss_worksheet .copying');
        for (const cell of copying) {
            cell.classList.remove('copying');
            cell.classList.remove('copying-left');
            cell.classList.remove('copying-right');
            cell.classList.remove('copying-top');
            cell.classList.remove('copying-bottom');
        }
    }

    /**
     * The rows of the nested headers, as text, each with the title of a header followed by an empty column for each column
     * that it spans.
     */
    private getNestedHeadersText(delimiter: string) {
        const worksheet = this.worksheet;

        let nestedHeaders = '';

        if (worksheet.options.nestedHeaders && worksheet.options.nestedHeaders.length > 0) {
            const headerRows = worksheet.options.nestedHeaders;

            for (const headerRow of headerRows) {
                const nested = [];
                for (const header of headerRow) {
                    const colspan = parseInt(header.colspan);
                    nested.push(header.title);
                    for (let c = 0; c < colspan - 1; c++) {
                        nested.push('');
                    }
                }
                nestedHeaders += `${nested.join(delimiter)}\r\n`;
            }
        }

        return nestedHeaders;
    }

    /** Whether a copy of the selection has the cell: a highlighted cell, without the hidden cells of a merged range. */
    private isCopied(x: number, y: number) {
        const { records, selection } = this.worksheet;
        // The record of a covered cell has the element of the first cell, which shows also when this cell is hidden
        const { element } = records[y][x];
        return element.classList.contains('highlight') && !(element.getAttribute('data-merged') && (selection.columnHidden(x) || selection.rowHidden(y)));
    }

    /**
     * The cell whose value a copy gives for a cell. The first cell of a merged range can be hidden, and then the first one that
     * shows gives its value.
     */
    private getValuePlace(x: number, y: number) {
        const { merges, selection } = this.worksheet;
        const range = merges.rangeOf(x, y);
        const isFirst = range && selection.nextColumn(range[0] - 1) === x && selection.nextRow(range[1] - 1) === y;
        return isFirst ? range : [x, y];
    }

    /**
     * The rows of the copied cells: the data and the shown values as text, the styles of the cells, and whether a merged range
     * covers them.
     * @param highlighted - Copy only the highlighted cells.
     * @param div - The delimiter, as a regular expression.
     * @param copyHeader - Put the headers before the first row.
     */
    private getCopiedRows(highlighted: boolean, delimiter: string, div: RegExp, copyHeader: boolean) {
        const worksheet = this.worksheet;

        const header = [];
        const row = [];
        const rowLabel = [];
        const x = worksheet.options.data[0]?.length ?? 0;
        const y = worksheet.options.data.length;
        let numOfCols = 0;
        let numOfRows = 0;

        // The styles of the copied cells, which a paste of the same text applies
        const style: string[] = [];
        const covered: boolean[] = [];

        // Go through the columns to get the data
        for (let j = 0; j < y; j++) {
            const col = [];
            const colLabel = [];

            for (let i = 0; i < x; i++) {
                // If cell is highlighted
                if (!highlighted || this.isCopied(i, j)) {
                    if (copyHeader === true) {
                        header.push(worksheet.headers[i].textContent);
                    }
                    // Values
                    const [valueX, valueY] = highlighted ? this.getValuePlace(i, j) : [i, j];
                    const value = quote(worksheet.options.data[valueY][valueX], div);
                    col.push(value);

                    // Labels
                    let label;

                    // A cell that a merged range covers gives what the range shows: the first cell, with the column that it uses
                    const own = worksheet.options.columns?.[i]?.type;
                    const { element } = worksheet.records[j][i];
                    const shownX = parseInt(element.getAttribute('data-x'));
                    const shownY = parseInt(element.getAttribute('data-y'));
                    const column = worksheet.options.columns?.[worksheet.cells.getColumnIndex(shownX, shownY)];
                    if (own === 'checkbox' || own === 'radio') {
                        // A covered cell of these columns gives its own value, so that a paste does not check it too
                        label = value;
                    } else if (showsValue(column)) {
                        label = quote(worksheet.options.data[shownY][shownX], div);
                    } else {
                        // A cell that shows only text gives this text. HTML stays HTML.
                        const hasHtml = element.children.length || column?.type === 'html' || worksheet.parent.config.parseHTML;
                        label = quote(hasHtml ? getCellHtml(element) : element.textContent, div);
                    }
                    colLabel.push(label);

                    const range = worksheet.merges.rangeOf(i, j);
                    covered.push(!!range && (valueX !== range[0] || valueY !== range[1]));

                    // Get style
                    style.push(getStyleText(worksheet.records[j][i].element).replace('display: none;', ''));
                }
            }

            if (col.length) {
                if (copyHeader) {
                    numOfCols = col.length;
                    row.push(header.join(delimiter));
                }
                row.push(col.join(delimiter));
            }
            if (colLabel.length) {
                numOfRows++;
                if (copyHeader) {
                    rowLabel.push(header.join(delimiter));
                    copyHeader = false;
                }
                rowLabel.push(colLabel.join(delimiter));
            }
        }

        return { row, rowLabel, style, covered, numOfCols, numOfRows };
    }

    /**
     * In the row source mode: which of the shown cells of an area a merged range covers, by row, or null without a merged range.
     * @param area - The area, as [left, top, right, bottom].
     */
    private getCoveredInSource([x1, y1, x2, y2]: [number, number, number, number]) {
        const { rowSource, selection } = this.worksheet;
        const ranges = rowSource!.mergesIn(y1, y2);
        if (!ranges.length || (x1 === x2 && y1 === y2)) {
            return null;
        }
        const columns: number[] = [];
        for (let x = x1; x !== -1 && x <= x2; x = selection.nextColumn(x)) {
            columns.push(x);
        }
        const index = new Map<number, number>();
        const covered: boolean[][] = [];
        for (let y = y1; y !== -1 && y <= y2; y = selection.nextRow(y)) {
            index.set(y, covered.length);
            covered.push(columns.map(() => false));
        }
        for (const range of ranges) {
            // The first cell that shows has the value of the range, as in a copied text
            const [firstX, firstY] = [selection.nextColumn(range.x1 - 1), selection.nextRow(range.y1 - 1)];
            for (let y = Math.max(y1, range.y1); y <= Math.min(y2, range.y2); y++) {
                const row = covered[index.get(y) ?? -1];
                for (let i = 0; row && i < columns.length; i++) {
                    if (columns[i] >= range.x1 && columns[i] <= range.x2 && (columns[i] !== firstX || y !== firstY)) {
                        row[i] = true;
                    }
                }
            }
        }
        return covered;
    }

    /**
     * Copy the selected cells, or give them as text.
     * @param highlighted - Copy only the highlighted cells.
     * @param delimiter - The delimiter of the columns. A tab by default, as spreadsheet applications use.
     * @param returnData - Return the text instead of copying it.
     * @param includeHeaders - Put the headers before the first row.
     * @param download - The text is for a download.
     * @param isCut - The cells are cut.
     * @param processed - Copy the shown values instead of the data.
     */
    copy(highlighted: boolean, delimiter?: string, returnData?: boolean, includeHeaders?: boolean, download?: boolean, isCut?: boolean, processed?: boolean) {
        const worksheet = this.worksheet;

        if (!delimiter) {
            delimiter = '\t';
        }

        // Without a selection, no cell is highlighted: copy nothing and keep the clipboard
        if (!returnData && !worksheet.selection.range) {
            return;
        }

        // In the row source mode, rows outside the window have no values. The application writes the clipboard from its
        // own values in oncopy, which gets an empty text.
        if (worksheet.rowSource && returnData) {
            // The values of the rows of the window
            return worksheet.data.get(highlighted, processed, delimiter) as string;
        }
        if (worksheet.rowSource) {
            const selectedRange = worksheet.selection.getCopiedArea()!;
            const result = worksheet.dispatch('oncopy', worksheet, selectedRange, '', isCut);
            if (result === false) {
                return false;
            }
            // Without a text, the application can have written the clipboard itself. An empty text is the one of an empty cell.
            const text = result ?? '';
            const written = result === '' ? endRows(result) : text;
            if (written) {
                worksheet.clipboard.write(written);
            }
            worksheet.clipboard.keep(text, [], written);
            const covered = text ? this.getCoveredInSource(selectedRange) : null;
            if (covered && hasShape(text, covered.length, covered[0].length)) {
                this.keepCovered(covered.flat(), text);
            }
            worksheet.clipboard.clearBorder();
            worksheet.clipboard.showBorder(worksheet.selection.highlighted);
            return text;
        }

        const div = new RegExp(delimiter, 'ig');

        // Controls
        const x = worksheet.options.data[0]?.length ?? 0;
        const y = worksheet.options.data.length;
        let copyHeader = false;
        let headers = '';
        let nestedHeaders = '';

        if (download && (worksheet.parent.config.includeHeadersOnDownload === true || includeHeaders)) {
            // Nested headers
            nestedHeaders = this.getNestedHeadersText(delimiter);

            copyHeader = true;
        }

        const { row, rowLabel, style, covered, numOfCols, numOfRows } = this.getCopiedRows(highlighted, delimiter, div, copyHeader);

        if (x === numOfCols && y === numOfRows) {
            headers = nestedHeaders;
        }
        // Without rows, the file has only the headers
        if (copyHeader && !y) {
            headers = nestedHeaders + worksheet.headers.map((header) => header.textContent).join(delimiter);
        }

        // Final string
        const str = headers + row.join('\r\n');
        let strLabel = headers + rowLabel.join('\r\n');
        // The text that oncopy gives instead, which has its own line breaks
        let replaced = false;
        const shown = endRows(strLabel);

        // Create a hidden textarea to copy the values
        if (!returnData) {
            // Paste event
            const selectedRange = worksheet.selection.getCopiedArea()!;
            const result = worksheet.dispatch('oncopy', worksheet, selectedRange, shown, isCut);

            if (result === false) {
                return false;
            }
            if (result) {
                strLabel = result;
                replaced = true;
            }
            worksheet.clipboard.write(result || shown);
        }

        const data = processed === true ? strLabel : str;

        // A copy to the clipboard keeps the data, so that a paste of the same text gets the styles too. A cancelled copy or a
        // download keeps what was copied before.
        if (!returnData) {
            worksheet.clipboard.keep(data, style, replaced ? data : endRows(data));
            // A text of oncopy with as many rows and columns has the same cells
            if (!replaced || hasShape(strLabel, numOfRows, covered.length / numOfRows)) {
                this.keepCovered(covered, replaced ? strLabel : shown);
            }

            // Any exiting border should go
            worksheet.clipboard.clearBorder();

            // Border
            if (worksheet.selection.highlighted) {
                worksheet.clipboard.showBorder(worksheet.selection.highlighted);
            }
        }

        return data;
    }

    /**
     * Insert the columns and the rows that the paste needs after the target cell, counting the hidden ones, and then update
     * the references once. The repeated values are in the selection, so they need none.
     */
    private insertSpaceForPaste(colIndex: number, rowIndex: number, rows: jspreadsheet.CellValue[][], [lastColumn, lastRow]: PasteEnd) {
        const worksheet = this.worksheet;

        // The row source mode keeps its rows and columns
        if (worksheet.rowSource) {
            return;
        }

        const hiddenColCount = worksheet.headers.slice(colIndex).filter((x) => x.style.display === 'none').length;
        const expandedColCount = colIndex + hiddenColCount + rows[0].length;
        const currentColCount = worksheet.headers.length;
        if (lastColumn === null && expandedColCount > currentColCount) {
            worksheet.skipUpdateTableReferences = true;
            worksheet.insertColumn(expandedColCount - currentColCount);
        }
        const hiddenRowCount = worksheet.rows.slice(rowIndex).filter((x) => x.element.style.display === 'none').length;
        const expandedRowCount = rowIndex + hiddenRowCount + rows.length;
        const currentRowCount = worksheet.rows.length;
        if (lastRow === null && expandedRowCount > currentRowCount) {
            worksheet.skipUpdateTableReferences = true;
            worksheet.insertRow(expandedRowCount - currentRowCount);
        }

        if (worksheet.skipUpdateTableReferences) {
            worksheet.skipUpdateTableReferences = false;
            worksheet.formulas.updateTableReferences();
        }
    }

    /**
     * Write a value of a paste in a cell, with the style of the copied cell.
     * @param style - An empty style also replaces the style of the cell. Undefined when the paste has no styles.
     * @param step - Gets the change, and the new and the old style, for the history.
     * @param changed - Gets the cell when it changed.
     */
    private pasteValue(x: number, y: number, value: jspreadsheet.CellValue, style: string | undefined, step: PasteStep, changed: CellRecord[]) {
        const worksheet = this.worksheet;

        // The options of the column that gets the value: for the first cell of a merged range over a hidden column,
        // the first visible column of the range
        const column = worksheet.options.columns?.[worksheet.cells.getColumnIndex(x, y)];
        if (column?.type === 'calendar') {
            // A date in the ISO format is kept, and a date in the format of the column is read as one
            if (typeof value !== 'string' || !toDateParts(value)) {
                value = parseDate(`${value}`, column.options?.format || 'YYYY-MM-DD');
            }
        }

        // Update and keep history. A cell that did not change, such as a read-only cell, has no record.
        const cell = worksheet.records[y]?.[x];
        worksheet.cells.change(x, y, value, step.records, changed);
        if (!worksheet.rowSource && !worksheet.records[y]?.[x]) {
            // A handler deleted it
            return;
        }

        if (style !== undefined) {
            // The cell with the value, which a handler can have moved
            const place = cell && worksheet.records[cell.y]?.[cell.x] === cell ? [cell.x, cell.y] : [x, y];
            const columnName = getColumnNameFromId(place);
            // The style text of one cell, with the own style of a cell that shows the text of a merged range
            const shown = worksheet.getStyle(columnName) as string;
            const ownStyle = worksheet.rowSource?.texts.ownStyleText(columnName, shown) ?? shown;
            // A cell without a style that gets no style stays as it is
            if (style || ownStyle) {
                step.newStyle[columnName] = style;
                // The next value can go to the same cell, after a handler moved it
                step.oldStyle[columnName] ??= ownStyle;
                const element = worksheet.records[place[1]]?.[place[0]]?.element;
                if (element) {
                    setStyleText(element, style);
                }
                worksheet.rowSource?.texts.styled(columnName);
            }
        }
    }

    /**
     * Write the rows in the cells from the target cell, skipping the hidden cells, with the styles of the copied cells.
     * Insert a column or a row when the data goes past the last one, if the worksheet allows it.
     * @param content - The rows, with the style of each value, and whether the value can be left out: a value of a covered cell
     * of a merged range, or a repeated one. A covered cell leaves out these values and the empty ones. The other values go to
     * the cell after the merged range.
     * @param end - The last column and the last row that the repeated values can have, or null when they have no limit.
     * @param step - Gets the changes, and the new and the old styles, for the history.
     * @returns The last cell written.
     */
    private pasteRows(x: number, y: number, { rows, style, spare }: PasteContent, [lastColumn, lastRow]: PasteEnd, step: PasteStep) {
        const worksheet = this.worksheet;

        const changed: CellRecord[] = [];
        let styleIndex = 0;

        // Index
        let colIndex = parseInt(x);
        let rowIndex = parseInt(y);

        // A handler of a change can delete the cell or the next ones. The values for deleted cells are left out, and the values
        // after them get new columns and rows when they are past the last one.
        function isDeleted() {
            return !worksheet.rowSource && !worksheet.records[rowIndex]?.[colIndex];
        }

        /**
         * Whether a cell of a merged range is the first one that shows. Such a cell writes to the range. Another cell of a range
         * that starts before the cells of the paste is covered.
         */
        function startsRange(range: [number, number, number, number] | null, column: number, row: number) {
            if (!range) {
                return true;
            }
            const firstColumn = worksheet.selection.nextColumn(range[0] - 1);
            const firstRow = worksheet.selection.nextRow(range[1] - 1);
            return (firstColumn === -1 || firstColumn >= column) && (firstRow === -1 || firstRow >= row);
        }

        const pasted: PastedValue[] = [];
        // The merged ranges that have a value of this paste
        const written = new Set<unknown>();
        function getMerge(column: number, row: number) {
            const range = worksheet.merges.rangeOf(column, row);
            // In the row source mode, a first cell above the window has no element
            return range && (worksheet.rowSource ? String(range) : worksheet.records[row][column].element);
        }

        /**
         * Go to the next row or column that shows. After the last one, insert the missing ones, if the worksheet allows it.
         * @param down - Go to the next row.
         * @param spares - Whether each value of the row, or the first value of each row, can be left out.
         * @param index - The index of the value for the next cell.
         * @returns Whether the next cell gets the value, or null when there is no cell for it.
         */
        function goNext(down: boolean, spares: boolean[], index: number) {
            const spare = spares[index];
            if (!worksheet.rowSource) {
                // A handler can have deleted the last rows or columns
                colIndex = Math.min(colIndex, worksheet.headers.length - 1);
                rowIndex = Math.min(rowIndex, worksheet.rows.length - 1);
            }
            const merge = getMerge(colIndex, rowIndex);
            function getNext() {
                return down ? worksheet.selection.nextRow(rowIndex) : worksheet.selection.nextColumn(colIndex);
            }
            for (;;) {
                let next = getNext();
                // The repeated values stay in the selection, also when a value before them skipped a merged range
                const limit = down ? lastRow : lastColumn;
                if (spare && limit !== null && (next === -1 || next > limit)) {
                    return null;
                }
                if (next === -1 && !worksheet.rowSource) {
                    // With a limit, the paste ends at the next value that can be left out
                    const end = limit === null ? -1 : spares.indexOf(true, index);
                    const missing = (end === -1 ? spares.length : end) - index;
                    if (down && worksheet.options.allowInsertRow !== false) {
                        worksheet.insertRow(missing);
                    } else if (!down && worksheet.options.allowInsertColumn !== false) {
                        worksheet.insertColumn(missing);
                    }
                    next = getNext();
                }
                if (next === -1) {
                    return null;
                }
                if (down) {
                    rowIndex = next;
                } else {
                    colIndex = next;
                }
                const nextMerge = getMerge(colIndex, rowIndex);
                if (!nextMerge || !written.has(nextMerge)) {
                    return !spare || startsRange(worksheet.merges.rangeOf(colIndex, rowIndex), colIndex, rowIndex);
                }
                // The cell shows a value of this paste. A text of another application can have no value for it: then the value
                // goes to the cell after the merged range.
                if (spare || (!down && nextMerge !== merge)) {
                    return false;
                }
            }
        }

        const errors: unknown[] = [];
        try {
            const spares = rows.map((row, j) => row.map((value, i) => value === '' || !!spare[j]?.[i]));
            const firstSpares = spares.map(([first]) => first);
            for (const [j, row] of rows.entries()) {
                const isSpare = spares[j];
                let i = 0;
                const last = colIndex;
                colIndex = parseInt(x);
                let isWritten: boolean | null = !isSpare[0] || startsRange(worksheet.merges.rangeOf(colIndex, rowIndex), colIndex, rowIndex);
                if (j > 0) {
                    if (!worksheet.rowSource && !worksheet.headers[x]) {
                        break;
                    }
                    isWritten = goNext(true, firstSpares, j);
                    if (isWritten === null) {
                        colIndex = last;
                        break;
                    }
                }

                while (row[i] != null && !isDeleted()) {
                    if (isWritten) {
                        const merge = getMerge(colIndex, rowIndex);
                        const range = worksheet.merges.rangeOf(colIndex, rowIndex);
                        let [column, line] = [colIndex, rowIndex];
                        let place = [column, line];
                        if (range && startsRange(range, column, line)) {
                            written.add(merge);
                            place = [range[0], range[1]];
                            // The first cell of a merged range can be hidden, and still gets the value. In the row source mode, it
                            // can be outside the window, which has no cell to change.
                            if (worksheet.records[range[1]]?.[range[0]]) {
                                [column, line] = range;
                            }
                        }
                        const item = { cell: worksheet.records[place[1]]?.[place[0]], x: place[0], y: place[1], value: row[i] };
                        pasted.push(item);
                        const { loads } = worksheet.data;
                        this.pasteValue(column, line, row[i], style?.[styleIndex], step, changed);
                        if (worksheet.data.loads !== loads) {
                            // After setData, the new cell of the same place got the value
                            item.cell = worksheet.records[place[1]]?.[place[0]];
                        }
                        if (!worksheet.rowSource && !worksheet.records[rowIndex]) {
                            break;
                        }
                    }
                    styleIndex++;
                    i++;
                    if (row[i] != null) {
                        isWritten = goNext(false, isSpare, i);
                        if (isWritten === null) {
                            break;
                        }
                    }
                }

                // The values that the row had no column for have styles too
                styleIndex += row.length - i;
            }
        } catch (error) {
            errors.push(error);
        }
        // Update all formulas in the chain, once after all changes, also when a handler throws
        worksheet.formulas.updateChain(changed, step.records, errors);

        return { lastColumn: colIndex, lastRow: rowIndex, pasted };
    }

    /**
     * The items of onpaste. A handler of a change can have moved a cell, or deleted it: then it has no item.
     * @param pasted - The values of the paste.
     * @param loads - worksheet.data.loads before the paste. After setData, the new cell of the same place counts.
     */
    private getPastedCells(pasted: PastedValue[], loads: number) {
        const { records, rowSource, data } = this.worksheet;
        const items: { x: number; y: number; value: jspreadsheet.CellValue }[] = [];
        for (const { cell, x, y, value } of pasted) {
            if (!rowSource && cell && records[cell.y]?.[cell.x] === cell) {
                items.push({ x: cell.x, y: cell.y, value });
            } else if (rowSource || (data.loads !== loads && records[y]?.[x])) {
                items.push({ x, y, value });
            }
        }
        return items;
    }

    /**
     * Paste text in the cells from a cell.
     * @param x - The column of the first cell.
     * @param y - The row of the first cell.
     * @param data - The text. When it is the text that the worksheet copied, the cells also get the styles of the copied cells.
     */
    paste(x: number, y: number, data: string) {
        return this.worksheet.rowManager.complete(() => this.pasteText(x, y, data));
    }

    /** paste, without the errors of the render functions. */
    private pasteText(x: number, y: number, data: string) {
        const worksheet = this.worksheet;

        // The worksheet can add rows and columns only after the last ones
        if (x < 0 || y < 0) {
            return false;
        }

        // Controls
        const isCopy = worksheet.clipboard.matches(data);

        // The clipboard has no text, for example when it has an image
        const copied = isCopy ? this.text : data;
        if (!copied) {
            return false;
        }

        // Split new line. The rows and columns of the text, which can grow below to fill the selection.
        const text = parseText(copied);

        // The end of the selection, to repeat the data over it. Without a selection, the data is pasted once.
        const [, , ex, ey] = worksheet.selection.getFilledArea() ?? [x, y, x, y];

        const w = ex - x + 1;
        const h = ey - y + 1;

        // Modify data to allow wor extending paste range in multiples of input range
        const coveredCells = isCopy ? this.covered : lastCopy?.hash === hashText(copied) ? lastCopy.covered : [];
        let cells = 0;
        const covered = text.map((row) => row.map(() => !!coveredCells[cells++]));
        const { rows: repeated, style, spare: repeatedSpare, repeatColumns, repeatRows } = repeatToSelection(text, isCopy ? this.style : null, covered, w, h);
        let spare = repeatedSpare;
        let end: PasteEnd = [repeatColumns > 1 ? ex : null, repeatRows > 1 ? ey : null];

        // The rows to paste, which onbeforepaste can replace
        let rows: jspreadsheet.CellValue[][] = repeated;

        // Paste filter
        const ret = worksheet.dispatch(
            'onbeforepaste',
            worksheet,
            repeated.map((row) => {
                return row.map((item) => {
                    return { value: item };
                });
            }),
            x,
            y
        );

        if (ret === false) {
            return false;
        } else if (typeof ret === 'string') {
            // The text to paste instead
            rows = parseText(ret);
        } else if (Array.isArray(ret)) {
            // The rows to paste instead, of { value } objects as the event got them, or of values
            rows = ret.map((row) => {
                return row.map((item) => {
                    return item !== null && typeof item === 'object' ? item.value : item;
                });
            });
        }

        // Other rows of a handler have no covered and no repeated values
        if (rows !== repeated && (typeof ret === 'string' || rows.length !== repeated.length || rows.some((row, j) => row.length !== repeated[j].length))) {
            spare = [];
            end = [null, null];
        }

        if (x != null && y != null && rows.length) {
            // Index
            const colIndex = parseInt(x);
            const rowIndex = parseInt(y);

            // The row source mode pastes up to its last row
            if (worksheet.rowSource) {
                rows = rows.slice(0, Math.max(1, worksheet.rowSource.count - rowIndex));
            }

            this.insertSpaceForPaste(colIndex, rowIndex, rows, end);

            // Go through the columns to get the data
            const step: PasteStep = { records: [], newStyle: {}, oldStyle: {} };
            const { loads } = worksheet.data;
            const { lastColumn, lastRow, pasted } = worksheet.history.collect(step, () => this.pasteRows(x, y, { rows, style, spare }, end, step));
            const { records } = step;

            // Select the new cells
            worksheet.selection.updateFromCoords(x, y, lastColumn, lastRow);

            // Update history
            worksheet.history.addStep(step);

            // Update table
            worksheet.data.updateTable();

            // Paste event
            worksheet.dispatch('onpaste', worksheet, this.getPastedCells(pasted, loads));

            // On after changes, when a cell changed
            if (records.length) {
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
        }

        worksheet.clipboard.clearBorder();
    }

    /**
     * Download CSV table
     * @param includeHeaders - Put the headers in the first row.
     * @param processed - Download the shown values instead of the data.
     */
    download(includeHeaders?: boolean, processed?: boolean) {
        const worksheet = this.worksheet;

        // The application has the values of the row source mode, and makes the file
        if (worksheet.rowSource) {
            return;
        }

        if (worksheet.parent.config.allowExport === false) {
            console.error('Export not allowed');
        } else {
            // Data
            let data = '';

            // Get data
            data += worksheet.clipboard.copy(false, worksheet.options.csvDelimiter, true, includeHeaders, true, undefined, processed);

            // A link that downloads the file
            const blob = new Blob([`\uFEFF${data}`], { type: 'text/csv;charset=utf-8;' });

            const pom = document.createElement('a');
            pom.setAttribute('target', '_top');
            const url = URL.createObjectURL(blob);
            pom.href = url;
            pom.setAttribute('download', `${worksheet.options.csvFileName || worksheet.options.worksheetName}.csv`);
            document.body.appendChild(pom);
            pom.click();
            pom.parentNode!.removeChild(pom);
        }
    }
}

/** Whether the cells of a column show their value without a text: an input, a square of a color or an image. */
function showsValue(column: Worksheet['options']['columns'][number] | undefined) {
    return (
        column?.type === 'checkbox' ||
        column?.type === 'radio' ||
        (column?.type === 'color' && column.render === 'square') ||
        (column?.type === 'image' && typeof column.render !== 'function')
    );
}

/**
 * The text of copied rows for the system clipboard. In a text, a line break can end the last row, so an empty last row needs
 * one of its own, as spreadsheet applications write it.
 */
function endRows(text: string) {
    return /(^|[\r\n])$/.test(text) ? `${text}\r\n` : text;
}

/** The rows of a pasted text. A line break at its end ends the last row, which can be empty. */
function parseText(text: string) {
    const rows = text.replace(/(\r\n|\r|\n)$/, '');
    // parseCSV leaves out one line break at the end and an empty row after it. A text with an open quote has no such row.
    return parseCSV(rows.split('"').length % 2 ? `${rows}\n\n` : rows, '\t');
}

/** Whether a text has a value for each cell of the given number of rows and columns. */
function hasShape(text: string, rows: number, columns: number) {
    const parsed = text ? parseText(text) : [];
    return parsed.length === rows && parsed.every((row) => row.length === columns);
}

/** A 32-bit hash of a text. The clipboard can change the line breaks, so each kind of line break counts as the same. */
function hashText(str: string) {
    str = str?.replace(/\r\n?/g, '\n');
    let hash = 0,
        i,
        chr;

    if (!str || str.length === 0) {
        return hash;
    } else {
        for (i = 0; i < str.length; i++) {
            chr = str.charCodeAt(i);
            hash = (hash << 5) - hash + chr;
            hash |= 0;
        }
    }
    return hash;
}
