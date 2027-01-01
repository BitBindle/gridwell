import { getMask, isFormula } from '../utils/values.js';
import { extract, toEditor } from '../utils/mask.js';
import { getColumnNameFromId, movedIndex } from '../utils/internalHelpers.js';
import { ColorPicker, type ColorPickerOptions } from '../utils/color.js';
import { Dropdown } from '../utils/dropdown.js';
import { Calendar, type CalendarOptions } from '../utils/calendar.js';
import { createRichText, getRichText } from '../utils/richText.js';
import { ImageUpload, type ImageUploadElement } from '../utils/imageUpload.js';
import type { Worksheet } from '../types/internal';
import { clippedWidth, markClippedLines } from '../utils/position.js';
import { toGrid, toScreen } from '../utils/zoom.js';
import type jspreadsheet from '../jspreadsheet';

/**
 * The editor in a cell that is being edited, read as an input because the text editors are inputs or text areas.
 * The dropdown, the calendar and the color picker keep their control on the element.
 */
type EditorElement = HTMLInputElement & {
    dropdown: Dropdown;
    calendar: Calendar;
    color: ColorPicker;
};

/** The options of a column, as the worksheet keeps them. */
type ColumnOptions = Worksheet['options']['columns'][number];

/**
 * Put a new editor of the given tag in a cell, with the size of the cell. The editor is the focus target in place of the
 * cell, and a text editor gets the accessible name.
 */
function createEditor<K extends keyof HTMLElementTagNameMap>(worksheet: Worksheet, cell: HTMLTableCellElement, type: K, label: string) {
    // The size of the cell on the screen, as a size in the zoomed grid
    const info = cell.getBoundingClientRect();
    // The left part of a merged range over the frozen columns can be under them
    const width = toGrid(worksheet, info.width) - clippedWidth(cell);
    const height = toGrid(worksheet, info.height);

    // Create dropdown
    const editor = document.createElement(type);
    editor.style.width = `${width}px`;
    editor.style.height = `${height - 2}px`;
    editor.style.minHeight = `${height - 2}px`;

    // Accessible name of a text editor
    if (type === 'input' || type === 'textarea') {
        editor.setAttribute('aria-label', label);
    }

    // The editor is the focus target, and it has its own name
    cell.removeAttribute('tabindex');
    cell.removeAttribute('aria-label');

    // Edit cell
    cell.classList.add('editor');
    cell.innerHTML = '';
    cell.appendChild(editor);

    return editor;
}

/** Whether the editor of a column is the text editor, and not a picker or another control. */
function isTextEditor(column: ColumnOptions | undefined) {
    return !['dropdown', 'calendar', 'color', 'html', 'image'].includes(column?.type as string);
}

/** The value of a calendar up to the minute, with the time 00:00 for a date without a time. */
function toMinute(date: unknown) {
    return `${date}`.padEnd(11, ' ').padEnd(16, '00:00').slice(0, 16);
}

/** The selection in a document or a shadow root. Chromium gives the one in a shadow root with a method of the root. */
function getSelectionIn(root: Document | ShadowRoot) {
    return (root as Document).getSelection?.() ?? document.getSelection();
}

/** The start and the end of a selection, which change when its elements move. */
function pickCaret({ anchorNode, anchorOffset, focusNode, focusOffset }: Selection) {
    return { anchorNode, anchorOffset, focusNode, focusOffset };
}

/** The left on the screen of the part of a cell that shows. */
function shownLeft(worksheet: Worksheet, cell: HTMLElement, rect: DOMRect) {
    return rect.left + toScreen(worksheet, clippedWidth(cell));
}

/**
 * The cell editor of a worksheet: which cell is being edited, where it is, and its HTML before the editor opened. It
 * opens the editor of the column type, writes the value to the cell when the editor closes, and toggles checkboxes.
 *
 * Each worksheet has one, as worksheet.editor. openEditor and closeEditor call it.
 */
export class Editor {
    readonly worksheet: Worksheet;

    /** The cell that is being edited, or null when no editor is open. */
    cell: HTMLTableCellElement | null = null;

    /** The HTML of the cell before the editor opened. Closing restores it when the value does not change. */
    html = '';

    /** The column of the cell, or -1 when no editor is open. */
    x = -1;

    /** The row of the cell, or -1 when no editor is open. */
    y = -1;

    /** The text of the editValue hook that the text editor opened with, or null. */
    text: string | null = null;

    /** The options of the column that the editor opened with. The cell can use another column later, see getColumnIndex. */
    private column: ColumnOptions | undefined;

    /** For an editor of the grid, not a custom one: the value that it opened with. It is null when the user types over the cell. */
    private opened: { value: jspreadsheet.CellValue | null } | null = null;

    /** Whether the value of the cell changed while the editor is open. */
    private changed = false;

    /** The value of the cell in the data when the editor opened. An insert or a move can change the text of a formula there. */
    private data: unknown;

    /** True while the editor closes, so that the cell shows the value of the save. */
    private closing = false;

    /** True while keepOpen moves the cell. */
    private moving = false;

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    /** Whether an editor is open. */
    isOpen(): this is Editor & { cell: HTMLTableCellElement } {
        return this.cell !== null;
    }

    /** Keep the cell that an editor opens on. */
    start(cell: HTMLTableCellElement, x: number, y: number) {
        this.cell = cell;
        cell.classList.add('jss_editing');
        this.html = cell.innerHTML;
        this.x = x;
        this.y = y;
        this.text = null;
        const { cells, options } = this.worksheet;
        this.column = options.columns?.[cells.getColumnIndex(x, y)];
        this.opened = null;
        this.changed = false;
        this.data = options.data[y]?.[x];
        this.closing = false;
    }

    /**
     * Before a delete of rows or columns: an editor in a deleted cell closes without a save, because its cell goes.
     * @param axis - 0 for columns, 1 for rows.
     * @param first - The first row or column to delete.
     * @param last - The last row or column to delete.
     */
    closeIn(axis: 0 | 1, first: number, last: number) {
        const position = axis === 0 ? this.x : this.y;
        if (this.isOpen() && position >= first && position <= last) {
            this.worksheet.closeEditor(this.cell, false);
        }
    }

    /**
     * After an insert or a delete of rows or columns, the open editor keeps the position of its cell.
     * @param axis - 0 for columns, 1 for rows.
     * @param index - The first row or column that was inserted or deleted.
     * @param count - The number of rows or columns that were inserted, or minus the number that were deleted.
     */
    shift(axis: 0 | 1, index: number, count: number) {
        if (!this.isOpen()) {
            return;
        }
        if (axis === 0 && this.x >= index) {
            this.x += count;
        } else if (axis === 1 && this.y >= index) {
            this.y += count;
        }
    }

    /**
     * After a move of one row or column, the open editor keeps the position of its cell.
     * @param axis - 0 for columns, 1 for rows.
     * @param from - The row or column that moved.
     * @param to - Its new position.
     */
    move(axis: 0 | 1, from: number, to: number) {
        if (!this.isOpen()) {
            return;
        }
        if (axis === 0) {
            this.x = movedIndex(this.x, from, to);
        } else {
            this.y = movedIndex(this.y, from, to);
        }
    }

    /**
     * Keep the row of the editor after a sort.
     * @param rows - The old row of each row.
     */
    sortRows(rows: number[]) {
        if (this.isOpen()) {
            this.y = rows.indexOf(this.y);
        }
    }

    /** Forget the cell when its editor closes, or when the column type has no editor to keep open. */
    end() {
        if (this.cell) {
            this.cell.classList.remove('jss_editing');
            markClippedLines([this.cell]);
        }
        this.cell = null;
        this.html = '';
        this.x = -1;
        this.y = -1;
        this.text = null;
        this.column = undefined;
        this.opened = null;
        this.changed = false;
        this.data = undefined;
        this.closing = false;
    }

    /**
     * Whether a new value of a cell must wait, because an editor of the grid is open in the cell. The cell shows the value
     * when the editor closes, so that the editor keeps its input. A custom editor works with the cell itself, so its cell
     * shows each value at once.
     */
    defers(cell: HTMLElement) {
        if (this.cell !== cell) {
            return false;
        }
        // Also when closeEditor of a custom type changes the cell itself
        this.changed = true;
        return !this.closing && this.opened !== null;
    }

    /**
     * Put the content of the cell back in place of the editor. When the value of the cell changed while the editor was
     * open, the cell shows the new value.
     */
    private restore(cell: HTMLTableCellElement, x: number, y: number) {
        const { column, worksheet } = this;
        cell.innerHTML = this.html;
        if (this.changed) {
            if (column && typeof column.type === 'object') {
                column.type.updateCell?.(cell, worksheet.options.data[y][x], x, y, worksheet, column);
            }
            worksheet.cells.showValue(x, y);
        }
    }

    /** Whether the editor still has the value that it opened with. */
    private isOpened(value: jspreadsheet.CellValue, column: ColumnOptions | undefined) {
        const opened = this.opened?.value;
        if (column?.type === 'calendar' && opened && value) {
            // Enter and Tab choose the marked day, and add the time to a date without one
            return toMinute(value) === toMinute(opened);
        }
        return value === opened;
    }

    /** The value that an editor of the grid has now. */
    private read(cell: HTMLTableCellElement, column: ColumnOptions | undefined): jspreadsheet.CellValue {
        const input = cell.children[0] as EditorElement;
        if (column?.type === 'dropdown') {
            const { delimiter } = column;
            return delimiter && column.multiple ? input.dropdown.getValue(true).join(delimiter) : input.dropdown.getValue();
        }
        if (column?.type === 'calendar') {
            return input.calendar.getValue();
        }
        if (column?.type === 'color') {
            return input.color.getValue();
        }
        if (column?.type === 'html') {
            return getRichText(input.children[0] as HTMLElement);
        }
        if (column?.type === 'image') {
            return (input.children[0] as ImageUploadElement).upload!.getValue();
        }
        return input.value;
    }

    /**
     * The editor of a column with a custom type. A custom type without openEditor has no editor.
     */
    private openCustom(
        cell: HTMLTableCellElement,
        x: number,
        y: number,
        column: ColumnOptions & { type: jspreadsheet.CustomEditor },
        e: Parameters<jspreadsheet.WorksheetInstance['openEditor']>[2]
    ) {
        const worksheet = this.worksheet;

        if (typeof column.type.openEditor === 'function') {
            // The editor is the focus target, and it has its own name
            cell.removeAttribute('tabindex');
            cell.removeAttribute('aria-label');

            // Custom editors
            column.type.openEditor(cell, worksheet.options.data[y][x], x, y, worksheet, column, e);

            // On edition start
            worksheet.dispatch('oncreateeditor', worksheet, cell, x, y, null, column);
        } else {
            // A custom type without openEditor has no editor: do not keep edition open
            worksheet.editor.end();
        }
    }

    /**
     * A checkbox or a radio has no editor: opening it toggles the value.
     */
    private toggleCheckbox(cell: HTMLTableCellElement) {
        const worksheet = this.worksheet;

        // Get value
        const value = (cell.children[0] as HTMLInputElement).checked ? false : true;
        // Toogle value
        worksheet.setValue(cell, value);
        // Do not keep edition open
        worksheet.editor.end();
    }

    /**
     * The editor of a dropdown column: an open dropdown with the items of the source, or of the filter.
     * xText and yText are data-x and data-y of the cell, which the filter gets as text.
     */
    private openDropdown(cell: HTMLTableCellElement, x: number, y: number, xText: string, yText: string, column: ColumnOptions, label: string) {
        const worksheet = this.worksheet;

        // Get current value: the id of an item, or the ids of the items with multiple
        let value = worksheet.options.data[y][x] as string | number | string[];
        if (column.multiple && !Array.isArray(value)) {
            // A number has no split
            value = `${value}`.split(column.delimiter || ';');
        }

        // Create dropdown
        let source;

        if (typeof column.filter === 'function') {
            source = column.filter(worksheet.element, cell, xText, yText, column.source);
        } else {
            source = column.source;
        }

        // Do not change the original source
        const data = [];
        if (source) {
            for (const option of source) {
                data.push(option);
            }
        }

        // Create editor
        const editor = createEditor(this.worksheet, cell, 'div', label);

        // On edition start
        worksheet.dispatch('oncreateeditor', worksheet, cell, x, y, null, column);

        // The dropdown takes the focus. Closing it, also with a choice, saves the value.
        const dropdown = new Dropdown(editor, {
            data,
            multiple: !!column.multiple,
            autocomplete: !!column.autocomplete,
            value,
            width: '100%',
            position: worksheet.options.tableOverflow === true || worksheet.parent.config.fullscreen === true,
            onclose: () => {
                worksheet.editor.close(cell, true);
            },
        });
        dropdown.header.setAttribute('aria-label', label);
        dropdown.open();
    }

    /**
     * The editor of a calendar or a color column: an input with an open calendar, or a color picker.
     */
    private openPicker(cell: HTMLTableCellElement, x: number, y: number, column: ColumnOptions, label: string) {
        const worksheet = this.worksheet;

        // Value
        const value = worksheet.options.data[y][x];
        // Create editor
        const editor = createEditor(this.worksheet, cell, 'input', label);

        worksheet.dispatch('oncreateeditor', worksheet, cell, x, y, null, column);

        // The input converts the value to text
        editor.value = value as string;

        const fixed = worksheet.options.tableOverflow === true || worksheet.parent.config.fullscreen === true;

        if (column.type === 'color') {
            // The value of a color cell is text. Closing the picker, also with a color, saves it.
            const picker = new ColorPicker(editor, {
                ...(column.options as ColorPickerOptions | undefined),
                ...(fixed ? { position: true } : {}),
                value: worksheet.options.data[y][x] as string,
                onclose: () => {
                    worksheet.editor.close(cell, true);
                },
            });

            if (fixed) {
                const rect = cell.getBoundingClientRect();
                picker.content.style.top = `${rect.top + rect.height}px`;
                picker.content.style.left = `${shownLeft(worksheet, cell, rect)}px`;
            }

            // The picker takes the focus
            picker.open();
            return;
        }

        // The value of a calendar cell is text. Closing the calendar, also with a day, saves it.
        const calendar = new Calendar(editor, {
            ...(column.options as CalendarOptions | undefined),
            ...(fixed ? { position: true } : {}),
            value: worksheet.options.data[y][x] as string,
            onclose: () => {
                worksheet.editor.close(cell, true);
            },
        });

        // The input has the focus
        calendar.open();
    }

    /**
     * The editor of an html column: a rich text editor over the cell, kept inside the window.
     */
    private openHtml(cell: HTMLTableCellElement, x: number, y: number, column: ColumnOptions, label: string) {
        const worksheet = this.worksheet;

        const value = worksheet.options.data[y][x];
        // Create editor
        const editor = createEditor(this.worksheet, cell, 'div', label);

        worksheet.dispatch('oncreateeditor', worksheet, cell, x, y, null, column);

        editor.style.position = 'relative';
        const div = document.createElement('div');
        div.classList.add('jss_richtext');
        editor.appendChild(div);
        createRichText(div, value == null ? '' : `${value}`, label);

        const rect = cell.getBoundingClientRect();
        const rectContent = div.getBoundingClientRect();
        if (window.innerHeight < rect.bottom + rectContent.height) {
            div.style.top = `${rect.bottom - (rectContent.height + 2)}px`;
        } else {
            div.style.top = `${rect.top}px`;
        }

        if (window.innerWidth < shownLeft(worksheet, cell, rect) + rectContent.width) {
            div.style.left = `${rect.right - (rectContent.width + 2)}px`;
        } else {
            div.style.left = `${shownLeft(worksheet, cell, rect)}px`;
        }
    }

    /**
     * The editor of an image column: an image upload over the cell, with the image of the cell.
     */
    private openImage(cell: HTMLTableCellElement, x: number, y: number, column: ColumnOptions, label: string) {
        const worksheet = this.worksheet;

        // Value
        const img = cell.children[0] as HTMLImageElement | undefined;
        // Create editor
        const editor = createEditor(this.worksheet, cell, 'div', label);

        worksheet.dispatch('oncreateeditor', worksheet, cell, x, y, null, column);

        editor.style.position = 'relative';
        const div = document.createElement('div');
        editor.appendChild(div);
        const upload = new ImageUpload(div, {
            value: img?.tagName === 'IMG' ? img.src : '',
            label,
            ondone: () => {
                worksheet.editor.close(cell, true);
            },
        });

        const rect = cell.getBoundingClientRect();
        const rectContent = div.getBoundingClientRect();
        if (window.innerHeight < rect.bottom + rectContent.height) {
            div.style.top = `${rect.top - (rectContent.height + 2)}px`;
        } else {
            div.style.top = `${rect.top}px`;
        }

        div.style.left = `${shownLeft(worksheet, cell, rect)}px`;
        upload.focus();
    }

    /**
     * The text editor: a textarea, which shows one line without word wrap, with the mask of the column. empty opens it
     * without the value of the cell.
     */
    private openText(
        cell: HTMLTableCellElement,
        x: number,
        y: number,
        // The type of the column options, as openEditor reads them. The code still checks for a column.
        column: ColumnOptions,
        label: string,
        empty: boolean | undefined
    ) {
        const worksheet = this.worksheet;

        // Value
        const value = empty === true ? '' : worksheet.options.data[y][x];
        const editValue = worksheet.parent.config.editValue;
        const text = empty !== true && typeof editValue === 'function' ? editValue(worksheet, x, y, value) : undefined;

        // The editor is a textarea for each cell, so it keeps the line breaks of the value. Without word wrap, it shows one
        // line, as an input does.
        const editor = createEditor(this.worksheet, cell, 'textarea', label);
        if (column?.wordWrap === false || (worksheet.options.wordWrap !== true && column?.wordWrap !== true)) {
            editor.setAttribute('rows', '1');
            editor.setAttribute('wrap', 'off');
            // Each line has the height of the editor, so the line with the caret shows in the middle, as in an input
            editor.style.lineHeight = editor.style.height;
        }

        worksheet.dispatch('oncreateeditor', worksheet, cell, x, y, null, column);

        editor.focus();
        // A value with a mask shows as a plain number, such as 1234.5 for "$ 1,234.50", or as a date in the format of the
        // mask. The input converts the value to text.
        // The text of the editValue hook shows as it is.
        const mask = column && !isFormula(value) ? getMask(column) : null;
        if (text !== undefined) {
            // A hook in JavaScript can return null
            editor.value = text == null ? '' : `${text}`;
            this.text = editor.value;
        } else {
            editor.value = mask ? toEditor(value, mask) : (value as string);
        }

        editor.onblur = () => {
            worksheet.editor.close(cell, true);
        };
        // The caret is at the end of the text, so the end shows
        editor.scrollLeft = editor.scrollWidth;
        editor.scrollTop = editor.scrollHeight;
    }

    /**
     * Open the editor of a cell: the editor of its column type, or of the custom type. A read-only cell, a hidden column and
     * a custom type without openEditor have no editor, and a checkbox or a radio toggles.
     * @param cell - The td of the cell.
     * @param empty - Open the editor without the value of the cell.
     * @param e - The event that opens the editor.
     */
    open(cell: HTMLTableCellElement, empty?: boolean, e?: KeyboardEvent | MouseEvent | TouchEvent) {
        const worksheet = this.worksheet;

        // Get cell position. The filter of a dropdown gets the text of data-x and data-y.
        const yText = cell.getAttribute('data-y')!;
        const xText = cell.getAttribute('data-x')!;
        const y = parseInt(yText);
        const x = parseInt(xText);

        // In the row source mode, a cell that a merged range hides opens the editor of the first cell of the range. With a
        // column window, a part of a range in the window starts with such a cell.
        const merged = worksheet.rowSource?.firstCellOf(x, y);
        if (merged) {
            const first = worksheet.rowSource!.reveal(merged[0], merged[1]);
            if (first) {
                this.open(first as HTMLTableCellElement, empty, e);
            }
            return;
        }

        // One cell has an editor at a time. The editor of another cell saves, as after a press on this cell.
        if (this.cell === cell) {
            return;
        }
        if (this.isOpen()) {
            worksheet.closeEditor(this.cell, true);
        }

        // Column options
        const column = worksheet.options.columns?.[worksheet.cells.getColumnIndex(x, y)];

        // On edition start
        worksheet.dispatch('oneditionstart', worksheet, cell, x, y);

        // Accessible name of the editor
        const label = worksheet.accessibility.getLabelText('editCell', getColumnNameFromId([x, y]));

        // Overflow
        // The column window can leave out the column on the left
        if (x > 0 && worksheet.records[y][x - 1]) {
            worksheet.records[y][x - 1].element.style.overflow = 'hidden';
        }

        // Readonly
        if (cell.classList.contains('readonly') === true) {
            // Do nothing
        } else {
            worksheet.columns.showRange(cell);

            // Holder
            worksheet.editor.start(worksheet.records[y][x].element, x, y);

            // If there is a custom editor for it
            if (column && typeof column.type === 'object') {
                // The test of typeof narrows the type, not the column
                this.openCustom(cell, x, y, column as ColumnOptions & { type: jspreadsheet.CustomEditor }, e);
            } else {
                // Native functions. A handler can change the cell while the editor opens.
                if (!['hidden', 'checkbox', 'radio'].includes(column?.type as string)) {
                    this.opened = { value: null };
                }
                if (column?.type === 'hidden') {
                    // A hidden column has no editor: do not keep edition open
                    worksheet.editor.end();
                } else if (column && (column.type === 'checkbox' || column.type === 'radio')) {
                    this.toggleCheckbox(cell);
                } else if (column?.type === 'dropdown') {
                    this.openDropdown(cell, x, y, xText, yText, column, label);
                } else if (column && (column.type === 'calendar' || column.type === 'color')) {
                    this.openPicker(cell, x, y, column, label);
                } else if (column?.type === 'html') {
                    this.openHtml(cell, x, y, column, label);
                } else if (column?.type === 'image') {
                    this.openImage(cell, x, y, column, label);
                } else {
                    this.openText(cell, x, y, column, label, empty);
                }

                // A handler can have closed the editor. The text that the user types over the value of the cell is always a
                // change.
                if (this.cell === cell && this.opened && cell.children.length && !(empty && isTextEditor(column))) {
                    this.opened.value = this.read(cell, column);
                }
            }
        }
    }

    /**
     * After a change of the rows or columns that show: an editor whose cell is not in the table body, or is hidden, or
     * is in a column of width 0, detaches.
     */
    settle() {
        if (!this.isOpen()) {
            return;
        }
        // A cell of a column of width 0 does not show either, unless a merged range shows it in another column
        if (!this.worksheet.selection.isVisibleCell(this.cell)) {
            this.detach();
        }
    }

    /**
     * Move rows or cells in the table. In a browser, the move takes the focus from an editor in them, and most editors save
     * and close at the blur. The cells have no right places yet, so the editor stays open and gets the focus back.
     */
    keepOpen(move: () => void) {
        // The worksheet can be in a shadow root
        const root = this.worksheet.table.getRootNode() as Document | ShadowRoot;
        const active = root.activeElement as HTMLElement | null;
        // An input keeps its caret, and the editor of an html cell loses it
        const selection = getSelectionIn(root);
        const caret = selection && active?.contains(selection.anchorNode) ? pickCaret(selection) : null;
        this.moving = true;
        try {
            move();
        } finally {
            this.moving = false;
        }
        if (this.cell?.isConnected && this.cell.contains(active) && root.activeElement !== active) {
            active!.focus({ preventScroll: true });
            if (caret?.anchorNode && caret.focusNode) {
                selection!.setBaseAndExtent(caret.anchorNode, caret.anchorOffset, caret.focusNode, caret.focusOffset);
            }
        }
    }

    /**
     * Close the editor when its row leaves the table body: lazy loading, a page change, a search, a filter, an insert or a
     * move removes the row. hideRow and hideColumn also detach the editor of a cell that they hide, or that shows with another
     * column. The application can take the edit in oneditordetach: when the handler returns true, the editor closes
     * without a save. Else the editor saves and closes, as before.
     */
    detach() {
        if (!this.isOpen()) {
            return;
        }
        const worksheet = this.worksheet;
        const cell = this.cell;
        // The editor input leaves the table, so its blur must not save it. A handler can move the focus.
        const input = cell.children[0] as HTMLElement | undefined;
        if (input) {
            input.onblur = null;
        }

        // The cell has its position now. The position of the open, kept in x and y, can be old after an insert above it.
        const x = parseInt(cell.getAttribute('data-x'));
        const y = parseInt(cell.getAttribute('data-y'));

        // The edit is a change of the user, also during a change without events, for example an undo or shiftRows. So
        // the handler, oneditionend and the events of the save occur, and ignoreEvents is set again after them.
        const spreadsheet = worksheet.parent;
        const ignoreEvents = spreadsheet.ignoreEvents;
        spreadsheet.ignoreEvents = false;
        try {
            // A handler that takes the edit can change cells itself
            worksheet.history.save(() => {
                const taken = worksheet.dispatch('oneditordetach', worksheet, cell, x, y) === true;
                // When the handler closed the editor itself, close does nothing
                this.close(cell, !taken);
            });
        } finally {
            spreadsheet.ignoreEvents = ignoreEvents;
        }
    }

    /**
     * Close the editor of a cell.
     * @param cell - The td of the cell.
     * @param save - Save the value of the editor in the cell.
     */
    close(cell: HTMLTableCellElement, save: boolean) {
        const worksheet = this.worksheet;

        // Only the cell that is being edited has an editor to close
        if (!worksheet.editor.isOpen() || worksheet.editor.cell !== cell || this.moving) {
            return;
        }
        this.closing = true;

        const x = parseInt(cell.getAttribute('data-x'));
        const y = parseInt(cell.getAttribute('data-y'));

        // The options of the column that the editor opened with
        const { column } = this;

        let value;

        // Get cell properties
        if (save === true) {
            // If custom editor
            if (column && typeof column.type === 'object') {
                if (typeof column.type.closeEditor === 'function') {
                    // Custom editor
                    value = column.type.closeEditor(cell, save, parseInt(x), parseInt(y), worksheet, column);
                } else {
                    // A custom type without closeEditor gives no new value: the cell keeps its value
                    value = worksheet.options.data[y][x];
                }
            } else {
                // Native functions
                if (column && (column.type === 'checkbox' || column.type === 'radio' || column.type === 'hidden')) {
                    // Do nothing
                } else {
                    const input = cell.children[0] as EditorElement;
                    if (column?.type === 'dropdown') {
                        input.dropdown.close(true);
                    } else if (column?.type === 'calendar') {
                        input.calendar.close(true);
                    } else if (column?.type === 'color') {
                        input.color.close(true);
                    } else {
                        input.onblur = null;
                    }
                    value = this.read(cell, column);

                    const changed = this.changed || worksheet.options.data[y][x] !== this.data;
                    if (changed && this.isOpened(value, column)) {
                        // The user changed nothing, so the cell keeps the value that it got while the editor was open
                        value = worksheet.options.data[y][x];
                    } else if (worksheet.editor.text !== null && value === worksheet.editor.text) {
                        // The text of the editValue hook that the user did not change keeps the value of the cell
                        value = worksheet.options.data[y][x];
                    } else if (isTextEditor(column)) {
                        // A number that is typed with the symbols of the mask, such as "$ 1,234.50", is kept as a number.
                        // A text that is not a number is kept as it is typed.
                        const mask = column ? getMask(column) : null;
                        if (mask && value !== '' && !isFormula(value)) {
                            // The text editor gives a text
                            value = extract(value as string, mask);
                        }

                        if (column?.type === 'numeric' && value === '') {
                            value = column.allowEmpty ? '' : 0;
                        }
                    }
                }
            }

            // Ignore changes if the value is the same
            // eslint-disable-next-line eqeqeq -- a value equals its text, for example 1 and "1"
            if (worksheet.options.data[y][x] == value) {
                this.restore(cell, x, y);
            } else {
                // A built-in editor goes first, so that a change that onbeforechange cancels leaves the cell as it was
                if (!(column && typeof column.type === 'object')) {
                    this.restore(cell, x, y);
                }
                const newValue = value;
                worksheet.history.save(() => worksheet.setValue(cell, newValue));
            }
        } else {
            if (column && typeof column.type === 'object') {
                // Custom editor
                if (typeof column.type.closeEditor === 'function') {
                    column.type.closeEditor(cell, save, parseInt(x), parseInt(y), worksheet, column);
                }
            } else {
                if (column?.type === 'dropdown') {
                    (cell.children[0] as EditorElement).dropdown.close(true);
                } else if (column?.type === 'calendar') {
                    (cell.children[0] as EditorElement).calendar.close(true);
                } else if (column?.type === 'color') {
                    (cell.children[0] as EditorElement).color.close(true);
                } else {
                    (cell.children[0] as EditorElement).onblur = null;
                }
            }

            // Restore value
            this.restore(cell, x, y);
        }

        // On edition end
        worksheet.dispatch('oneditionend', worksheet, cell, x, y, value, save);

        // Remove editor class
        cell.classList.remove('editor');

        // Finish edition
        worksheet.editor.end();

        // The cell is a focus target again
        worksheet.selection.restoreActiveCell(cell);
    }

    /**
     * Toogle
     */
    setCheckRadioValue() {
        const worksheet = this.worksheet;

        const records = [];
        // The covered cells of a merged range have the element of its first cell, which changes once
        for (const element of new Set(worksheet.selection.highlighted.map((cell) => cell.element))) {
            const x = parseInt(element.getAttribute('data-x'));
            const y = parseInt(element.getAttribute('data-y'));

            const column = worksheet.options.columns[worksheet.cells.getColumnIndex(x, y)];
            if (column.type === 'checkbox' || column.type === 'radio') {
                // Update cell
                const record = worksheet.cells.update(x, y, !worksheet.options.data[y][x]);
                if (record) {
                    records.push(record);
                }
            }
        }

        if (records.length) {
            // Update history
            worksheet.history.add({
                action: 'setValue',
                records,
                selection: worksheet.selection.range && [...worksheet.selection.range],
            });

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
    }
}
