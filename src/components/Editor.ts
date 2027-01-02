import { getMask, isFormula } from '../utils/values.js';
import { extract, toEditor } from '../utils/mask.js';
import { getColumnNameFromId, movedIndex } from '../utils/internalHelpers.js';
import { ColorPicker, type ColorPickerOptions } from '../utils/color.js';
import { Dropdown } from '../utils/dropdown.js';
import { Calendar, type CalendarOptions } from '../utils/calendar.js';
import { createRichText, getRichText } from '../utils/richText.js';
import { ImageUpload, type ImageUploadElement } from '../utils/imageUpload.js';
import type { CellRecord, Worksheet } from '../types/internal';
import { getCellHtml, getShownInput } from '../utils/inputNames.js';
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

/** Whether a cell still has the built-in editor of its column, or another element with a value in place of a text editor. */
function hasEditor(cell: HTMLElement, column: ColumnOptions | undefined) {
    const input = cell.children[0] as Partial<EditorElement> | undefined;
    switch (column?.type) {
        case 'dropdown':
        case 'calendar':
        case 'color':
            return !!input?.[column.type];
        case 'html':
            return !!input?.children?.[0];
        case 'image':
            return !!(input?.children?.[0] as ImageUploadElement | undefined)?.upload;
        case 'checkbox':
        case 'radio':
        case 'hidden':
            return true;
        default:
            return input !== undefined && 'value' in input;
    }
}

/** The value of a calendar up to the minute, with the time 00:00 for a date without a time. */
function toMinute(date: unknown) {
    return `${date}`.padEnd(11, ' ').padEnd(16, '00:00').slice(0, 16);
}

/**
 * Take the focus from an input in a cell before the cell loses it. The browser does not remove a content whose handler of the
 * blur changes the cell.
 */
function blurIn(cell: HTMLElement) {
    const active = (cell.getRootNode() as Document | ShadowRoot).activeElement;
    if (active && active !== cell && cell.contains(active)) {
        (active as HTMLElement).blur();
    }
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

    /**
     * For an editor of the grid, not a custom one: the value that it opened with. It is null when the user types over the
     * cell. A calendar that opened with another date than the one of the cell, for example with the option today, has filled.
     */
    private opened: { value: jspreadsheet.CellValue | null; filled?: boolean } | null = null;

    /** The text that the cell showed before, for a search and a filter. */
    private shown = '';

    /** Places the list, the calendar or another popup of the editor at its cell. */
    private placePopup: (() => void) | null = null;

    /** Whether the cell has the editor in place of its content. During the events of a save, it shows the new value already. */
    private replaced = false;

    /** Whether the value of the cell changed while the editor is open. */
    private changed = false;

    /** The cell of the save that runs, and whether the cell got a new value since the save started. */
    private target: { cell: HTMLElement; isShown: boolean } | null = null;

    /** True while the editor closes, so that the cell shows the value of the save. */
    private closing = false;

    /** The number of edits that started. The keydown handler sees with it that a key started another one. */
    opens = 0;

    /** True during oncreateeditor, when the editor of the grid has no value yet. */
    private creating = false;

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    /** Whether an editor is open. */
    isOpen(): this is Editor & { cell: HTMLTableCellElement } {
        return this.cell !== null;
    }

    /**
     * Whether an edit is still open after an error, for example when closeEditor of a custom type refuses the text.
     * @param cell - The cell of the editor before.
     * @param opens - The number of the edit.
     */
    isKept(cell: HTMLTableCellElement | null, opens: number) {
        return cell !== null && this.cell === cell && this.opens === opens;
    }

    /** The text that a cell shows, also when its editor is open. */
    getText(cell: HTMLTableCellElement) {
        if (this.cell !== cell || !this.replaced) {
            return cell.textContent;
        }
        return this.changed ? this.render().textContent : this.shown;
    }

    /** Whether a cell shows nothing, also no image or other element without a text. An open editor does not count. */
    isBlank(cell: HTMLTableCellElement) {
        if (this.cell === cell && this.replaced && !this.changed) {
            return this.html === '';
        }
        return (this.cell === cell && this.replaced ? this.render() : cell).innerHTML === '';
    }

    /** A new td with the value of the edited cell, as the cell shows it after the edit. */
    private render() {
        const { worksheet, x, y } = this;
        const column = worksheet.options.columns?.[x];
        const value = worksheet.options.data[y][x];
        const td = worksheet.cells.create(x, y, value, true);
        if (typeof column?.render === 'function') {
            worksheet.rowManager.runRender(() => column.render!(td, value, x, y, worksheet, column));
        }
        return td;
    }

    /** Keep the cell that an editor opens on. */
    start(cell: HTMLTableCellElement, x: number, y: number) {
        this.cell = cell;
        this.opens++;
        cell.classList.add('jss_editing');
        this.html = cell.innerHTML;
        this.shown = cell.textContent;
        this.replaced = true;
        this.x = x;
        this.y = y;
        this.text = null;
        const { cells, options } = this.worksheet;
        this.column = options.columns?.[cells.getColumnIndex(x, y)];
        this.opened = null;
        this.changed = false;
        this.closing = false;
        this.creating = false;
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
        // A handler opened it in a cell that the delete removed, after closeIn
        const position = axis === 0 ? this.x : this.y;
        if (position >= index && position < index - count) {
            this.close(this.cell, false);
            return;
        }
        if (axis === 0 && this.x >= index) {
            this.x += count;
        } else if (axis === 1 && this.y >= index) {
            this.y += count;
        }
        this.placeSoon();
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
        this.placeSoon();
    }

    /**
     * Keep the row of the editor after a sort.
     * @param rows - The old row of each row.
     */
    sortRows(rows: number[]) {
        if (this.isOpen()) {
            this.y = rows.indexOf(this.y);
            this.placeSoon();
        }
    }

    /** Place the popup of the editor again when the change of the rows or the columns is complete. */
    placeSoon() {
        if (this.placePopup) {
            queueMicrotask(() => this.placeNow());
        }
    }

    /** Place the popup of the editor at its cell again. */
    placeNow() {
        this.placePopup?.();
    }

    /** Forget the cell when its editor closes, or when the column type has no editor to keep open. */
    end() {
        if (this.cell) {
            this.cell.classList.remove('jss_editing');
            markClippedLines([this.cell]);
        }
        this.cell = null;
        this.placePopup = null;
        this.html = '';
        this.x = -1;
        this.y = -1;
        this.text = null;
        this.column = undefined;
        this.opened = null;
        this.changed = false;
        this.closing = false;
        this.creating = false;
    }

    /**
     * Whether a new value of a cell must wait, because an editor of the grid is open in the cell. The cell shows the value
     * when the editor closes, so that the editor keeps its input. A custom editor works with the cell itself, so its cell
     * shows each value at once.
     */
    defers(cell: HTMLElement) {
        if (this.target?.cell === cell) {
            this.target.isShown = true;
        }
        if (this.cell !== cell) {
            return false;
        }
        // Also when closeEditor of a custom type changes the cell itself
        this.changed = true;
        if (!this.closing && this.opened !== null) {
            return true;
        }
        // Without updateCell, closeEditor of a custom type puts the content back itself
        if (this.closing || typeof this.column?.type !== 'object' || typeof this.column.type.updateCell === 'function') {
            this.replaced = false;
        }
        return false;
    }

    /**
     * Put the content of the cell back in place of the editor. When the value of the cell changed while the editor was
     * open, the cell shows the new value.
     * @param column - The column of the edit. closeEditor of a custom type can have opened another editor since.
     * @param html - What the cell showed before the edit.
     */
    private restore(cell: HTMLTableCellElement, x: number, y: number, column: ColumnOptions | undefined, html: string) {
        const { worksheet } = this;
        // closeEditor of a custom type can have put the same elements back, which keep their listeners. A control can have
        // another value with the same HTML.
        if (cell.innerHTML !== html || cell.querySelector('input, textarea, select')) {
            cell.innerHTML = html;
        }
        if (this.cell === cell) {
            this.replaced = false;
        }
        if (this.changed || this.cell !== cell) {
            if (column && typeof column.type === 'object') {
                const { type } = column;
                worksheet.rowManager.leave(() => type.updateCell?.(cell, worksheet.options.data[y][x], x, y, worksheet, column));
            }
            worksheet.cells.showValue(x, y);
        }
    }

    /** The record of a cell that is in the table. In the row source mode, a cell outside the window has none. */
    private getRecord(cell: HTMLTableCellElement): CellRecord | null {
        const { records } = this.worksheet;
        const record = records[parseInt(cell.getAttribute('data-y'))]?.[parseInt(cell.getAttribute('data-x'))];
        return record?.element === cell ? record : null;
    }

    /**
     * Put the content of a cell back that closeEditor of a custom type or a handler of the save deleted. An undo of the delete
     * shows the cell again. A cell that a merged range covers now shows its value under the range.
     * @param record - The record that the cell had.
     * @param html - What the cell showed before the edit.
     */
    private restoreDeleted(cell: HTMLTableCellElement, record: CellRecord, html: string) {
        const { cells, history, records } = this.worksheet;
        cell.innerHTML = html;
        if (records[record.y]?.[record.x] === record) {
            cells.refreshValue(record.x, record.y);
        } else if (this.changed || this.cell !== cell) {
            // closeEditor can have opened another editor
            history.noteChanged(record);
        }
    }

    /**
     * Put the content of a cell back after onbeforechange canceled the save of a custom editor. What the handler wrote in the cell
     * stays, as in the cell of a built-in editor.
     * @param nodes - The content of the cell before the event.
     * @param restore - Puts the content back.
     */
    private restoreCanceled(cell: HTMLTableCellElement, nodes: ChildNode[], restore: () => void) {
        const current = Array.from(cell.childNodes);
        const first = current.findIndex((node) => nodes.includes(node));
        // The handler replaced the content
        if (first < 0 && (nodes.length || current.length)) {
            return;
        }
        restore();
        cell.prepend(...current.slice(0, Math.max(first, 0)));
        cell.append(...current.slice(first).filter((node) => !nodes.includes(node)));
    }

    /**
     * End the edit of a cell. A handler of the save can have opened another editor already, which stays.
     * @param opens - The number of the edit.
     */
    private finish(cell: HTMLTableCellElement, opens: number) {
        if (this.cell === cell && this.opens !== opens) {
            return;
        }
        cell.classList.remove('editor', 'jss_editing');
        if (this.cell === cell) {
            this.end();
        } else {
            markClippedLines([cell]);
        }
    }

    /** The text that the cell of the editor shows without the editor. */
    getCellText() {
        if (this.changed) {
            return this.render().textContent ?? '';
        }
        // The content of a template does nothing, such as load an image
        const template = document.createElement('template');
        template.innerHTML = this.html;
        return template.content.textContent ?? '';
    }

    /** Whether the editor still has the value that it opened with. */
    private isOpened(value: jspreadsheet.CellValue, column: ColumnOptions | undefined) {
        // The save gives the cell the value that the editor filled in, unless the cell got another one in the meantime
        if (this.opened?.filled && !this.changed) {
            return false;
        }
        const opened = this.opened?.value;
        if (column?.type === 'calendar' && opened && value) {
            // Enter and Tab choose the marked day, and add the time to a date without one. Without the option time, they give
            // each date the time 00:00.
            return column.options?.time ? toMinute(value) === toMinute(opened) : `${value}`.slice(0, 10) === `${opened}`.slice(0, 10);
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
        const { opens, worksheet } = this;

        if (typeof column.type.openEditor === 'function') {
            // The editor is the focus target, and it has its own name
            cell.removeAttribute('tabindex');
            cell.removeAttribute('aria-label');

            // Custom editors
            worksheet.rowManager.leave(() => column.type.openEditor!(cell, worksheet.options.data[y][x], x, y, worksheet, column, e));

            // On edition start
            worksheet.dispatch('oncreateeditor', worksheet, cell, x, y, null, column);
            this.endRemoved(cell, opens);
        } else {
            // A custom type without openEditor has no editor: do not keep edition open
            worksheet.editor.end();
        }
    }

    /**
     * Send oncreateeditor for an editor of the grid, which has no value yet. When the handler closes it, also to open another
     * one, the cell keeps its value.
     * @returns Whether the editor is still open.
     */
    private created(cell: HTMLTableCellElement, x: number, y: number, column: ColumnOptions) {
        const { opens, worksheet } = this;
        this.creating = true;
        try {
            worksheet.dispatch('oncreateeditor', worksheet, cell, x, y, null, column);
        } catch (error) {
            if (this.cell === cell && this.opens === opens) {
                this.close(cell, false);
            }
            throw error;
        } finally {
            if (this.opens === opens) {
                this.creating = false;
            }
        }
        this.endRemoved(cell, opens);
        return this.cell === cell && this.opens === opens;
    }

    /** End the edit without a save when a handler destroyed the spreadsheet or deleted the worksheet. */
    private endRemoved(cell: HTMLTableCellElement, opens: number) {
        if (this.cell === cell && this.opens === opens && !this.worksheet.parent.element.contains(cell)) {
            cell.innerHTML = this.html;
            this.finish(cell, opens);
        }
    }

    /**
     * A checkbox or a radio has no editor: opening it toggles the value.
     */
    private toggleCheckbox(cell: HTMLTableCellElement) {
        const worksheet = this.worksheet;

        // Get value
        const data = worksheet.options.data[parseInt(cell.getAttribute('data-y'))];
        // A render function can show a text in place of the input
        const checked = getShownInput(cell)?.checked ?? data?.[parseInt(cell.getAttribute('data-x'))] === true;
        try {
            // Toogle value
            worksheet.setValue(cell, !checked);
        } finally {
            // Do not keep edition open
            worksheet.editor.end();
        }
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
        if (!this.created(cell, x, y, column)) {
            return;
        }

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
        this.placePopup = () => dropdown.place();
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

        if (!this.created(cell, x, y, column)) {
            return;
        }

        // The input converts the value to text
        editor.value = value as string;

        const fixed = worksheet.options.tableOverflow === true || worksheet.parent.config.fullscreen === true;

        if (column.type === 'color') {
            // The value of a color cell is text. Closing the picker, also with a color, saves it.
            const picker = new ColorPicker(editor, {
                ...(column.options as ColorPickerOptions | undefined),
                ...(fixed ? { position: true } : {}),
                // The value can be a number or null
                value: `${worksheet.options.data[y][x] ?? ''}`,
                onclose: () => {
                    worksheet.editor.close(cell, true);
                },
            });

            if (fixed) {
                this.placePopup = () => {
                    const rect = cell.getBoundingClientRect();
                    picker.content.style.top = `${rect.top + rect.height}px`;
                    picker.content.style.left = `${shownLeft(worksheet, cell, rect)}px`;
                };
                this.placePopup();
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

        // The option today gives an empty cell a date, and onopen can set one
        const given = value ? calendar.getValue() : '';
        this.placePopup = () => calendar.place();
        // The input has the focus
        calendar.open();
        if (this.cell === cell && this.opened && (calendar.getValue() || '') !== (given || '')) {
            this.opened.filled = true;
        }
    }

    /**
     * The editor of an html column: a rich text editor over the cell, kept inside the window.
     */
    private openHtml(cell: HTMLTableCellElement, x: number, y: number, column: ColumnOptions, label: string) {
        const worksheet = this.worksheet;

        const value = worksheet.options.data[y][x];
        // Create editor
        const editor = createEditor(this.worksheet, cell, 'div', label);

        if (!this.created(cell, x, y, column)) {
            return;
        }

        editor.style.position = 'relative';
        const div = document.createElement('div');
        div.classList.add('jss_richtext');
        editor.appendChild(div);
        createRichText(div, value == null ? '' : `${value}`, label);

        this.placePopup = () => {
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
        };
        this.placePopup();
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

        if (!this.created(cell, x, y, column)) {
            return;
        }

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

        this.placePopup = () => {
            const rect = cell.getBoundingClientRect();
            const rectContent = div.getBoundingClientRect();
            if (window.innerHeight < rect.bottom + rectContent.height) {
                div.style.top = `${rect.top - (rectContent.height + 2)}px`;
            } else {
                div.style.top = `${rect.top}px`;
            }

            div.style.left = `${shownLeft(worksheet, cell, rect)}px`;
        };
        this.placePopup();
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

        if (!this.created(cell, x, y, column)) {
            return;
        }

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
        // An error of a render function in the save of the open editor does not stop the new one
        this.worksheet.rowManager.complete(() => this.openAt(cell, empty, e));
    }

    /** open, without the errors of the render functions. */
    private openAt(cell: HTMLTableCellElement, empty?: boolean, e?: KeyboardEvent | MouseEvent | TouchEvent) {
        const worksheet = this.worksheet;

        const x = parseInt(cell.getAttribute('data-x'));
        const y = parseInt(cell.getAttribute('data-y'));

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

        // A hidden cell, or a cell of another page, has no editor
        if (!worksheet.selection.isVisibleCell(cell)) {
            return;
        }

        // One cell has an editor at a time. The editor of another cell saves, as after a press on this cell.
        if (this.cell === cell) {
            return;
        }
        if (this.isOpen()) {
            const { opens } = this;
            worksheet.closeEditor(this.cell, true);
            if (!this.canOpen(cell, opens)) {
                return;
            }
        }

        // On edition start. The handlers of the save can have moved the cell.
        const { opens } = this;
        worksheet.dispatch('oneditionstart', worksheet, cell, parseInt(cell.getAttribute('data-x')), parseInt(cell.getAttribute('data-y')));
        if (this.canOpen(cell, opens)) {
            this.create(cell, empty, e);
        }
    }

    /**
     * After an event handler, which can open another editor, delete or hide the cell, or destroy the spreadsheet: whether the editor
     * of the cell can open.
     * A cell that was deleted keeps its attributes.
     * @param opens - The number of edits before the handler.
     */
    private canOpen(cell: HTMLTableCellElement, opens: number) {
        const x = parseInt(cell.getAttribute('data-x'));
        const y = parseInt(cell.getAttribute('data-y'));
        const { records, selection, parent } = this.worksheet;
        return !(this.isOpen() && this.opens !== opens) && records[y]?.[x]?.element === cell && parent.element.contains(cell) && selection.isVisibleCell(cell);
    }

    /** Make the editor of a cell. */
    private create(cell: HTMLTableCellElement, empty?: boolean, e?: KeyboardEvent | MouseEvent | TouchEvent) {
        const worksheet = this.worksheet;
        // The filter of a dropdown gets the text of data-x and data-y
        const yText = cell.getAttribute('data-y')!;
        const xText = cell.getAttribute('data-x')!;
        const y = parseInt(yText);
        const x = parseInt(xText);

        // Column options
        const column = worksheet.options.columns?.[worksheet.cells.getColumnIndex(x, y)];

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
            return;
        }
        this.placeNow();
    }

    /**
     * Move a row or a cell before another one in its parent. An element that the browser moves loses the focus, and the handlers
     * of the blur could close the editor or change the rows during the move. So when the editor in it has the focus, its
     * neighbours move instead.
     * @param parent - The parent of both.
     * @param node - The row or the cell.
     * @param before - The element after its new place, or null for the end.
     */
    moveNode(parent: Element, node: Element, before: Element | null) {
        if (node.parentNode !== parent || !this.hasFocusIn(node)) {
            parent.insertBefore(node, before);
            return;
        }
        const isAfter = !before || !!(node.compareDocumentPosition(before) & Node.DOCUMENT_POSITION_FOLLOWING);
        const end = isAfter ? before : node;
        const place = isAfter ? node : node.nextSibling;
        for (let next = isAfter ? node.nextElementSibling : before; next !== end;) {
            const neighbour = next!;
            next = neighbour.nextElementSibling;
            parent.insertBefore(neighbour, place);
        }
    }

    /** Whether the open editor has the focus, and is in a row or a cell. */
    hasFocusIn(element: Element) {
        if (!this.cell || !element.contains(this.cell)) {
            return false;
        }
        // The worksheet can be in a shadow root
        return this.cell.contains((this.cell.getRootNode() as Document | ShadowRoot).activeElement);
    }

    /**
     * Close the editor when its row leaves the table body: lazy loading, a page change, a search, a filter, an insert or a
     * move removes the row. hideRow and hideColumn also detach the editor of a cell that they hide, or that shows with another
     * column. The application can take the edit in oneditordetach: when the handler returns true, the editor closes
     * without a save. Else the editor saves and closes, as before.
     */
    detach() {
        // A handler of the save can hide or move the cell. The save goes on.
        if (!this.isOpen() || this.closing) {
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

        // Before the events are on again, because this can move the selection
        worksheet.history.restoreMerges(true);

        // The edit is a change of the user, also during a change without events, for example an undo or shiftRows. So
        // the handler, oneditionend and the events of the save occur, and ignoreEvents is set again after them. A change by
        // a handler is not a part of shiftRows, so it moves the references in the formulas, as its undo does.
        const spreadsheet = worksheet.parent;
        const ignoreEvents = spreadsheet.ignoreEvents;
        const quiet = worksheet.quiet;
        spreadsheet.ignoreEvents = false;
        worksheet.quiet = false;
        try {
            // A handler that takes the edit can change cells itself
            worksheet.history.save(() => {
                const taken = worksheet.dispatch('oneditordetach', worksheet, cell, x, y) === true;
                // When the handler closed the editor itself, close does nothing
                this.close(cell, !taken);
            });
        } finally {
            spreadsheet.ignoreEvents = ignoreEvents;
            worksheet.quiet = quiet;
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
        if (!worksheet.editor.isOpen() || worksheet.editor.cell !== cell) {
            return;
        }
        // A handler of the save can delete the row or load new data, which closes the editor too
        if (this.closing) {
            return;
        }
        this.closing = true;
        const { opens } = this;
        try {
            // An error of a render function does not stop the save, so oneditionend occurs
            worksheet.rowManager.complete(() => this.saveAndClose(cell, save && !this.creating));
        } catch (error) {
            // A handler that throws ends the edit too, so that the next editor can open. closeCustom keeps an editor open.
            if (this.closing && this.cell === cell && this.opens === opens) {
                try {
                    if (typeof this.column?.type === 'object') {
                        worksheet.rowManager.leave(() => blurIn(cell));
                    }
                    const record = this.getRecord(cell);
                    if (record) {
                        this.restore(cell, record.x, record.y, this.column, this.html);
                    }
                } finally {
                    this.finish(cell, opens);
                    this.leave(cell);
                }
            } else if (this.cell !== cell) {
                // A handler opened another editor before the error
                this.finish(cell, opens);
                this.leave(cell);
            }
            throw error;
        }
    }

    /**
     * Call closeEditor of a custom type. An editor that throws, for example because its text is not valid, stays open and can
     * close later, unless closeEditor deleted its cell or opened another editor. Then the cell gets its content back.
     */
    private closeCustom(cell: HTMLTableCellElement, save: boolean, x: number, y: number, column: ColumnOptions & { type: jspreadsheet.CustomEditor }) {
        const { html, opens } = this;
        const record = this.worksheet.rowSource ? null : this.getRecord(cell);
        try {
            return this.worksheet.rowManager.leave(() => column.type.closeEditor!(cell, save, x, y, this.worksheet, column));
        } catch (error) {
            if (this.cell === cell) {
                if (record && this.opens === opens && !this.getRecord(cell)) {
                    this.restoreDeleted(cell, record, html);
                } else {
                    this.closing = false;
                }
            } else {
                const current = this.getRecord(cell);
                if (current) {
                    this.restore(cell, current.x, current.y, column, html);
                } else if (record) {
                    this.restoreDeleted(cell, record, html);
                }
            }
            throw error;
        }
    }

    /**
     * Close an open dropdown, calendar or color picker without a save and without events, when the spreadsheet is destroyed: it
     * listens to the document. Other editors save at their blur, when they leave the page.
     */
    discard() {
        const type = this.column?.type;
        if (this.isOpen() && (type === 'dropdown' || type === 'calendar' || type === 'color')) {
            this.worksheet.parent.ignoreEvents = true;
            this.close(this.cell, false);
        }
    }

    /** Save the value of the editor in the cell, or not, and end the edit. */
    private saveAndClose(cell: HTMLTableCellElement, save: boolean) {
        const worksheet = this.worksheet;
        let x = parseInt(cell.getAttribute('data-x'));
        let y = parseInt(cell.getAttribute('data-y'));

        // The options of the column that the editor opened with
        const { column, html, opens } = this;

        // In the row source mode, the cell can have left the window already, and the save changes the data
        const record = this.getRecord(cell);

        let value;
        let isDeleted = false;

        // Custom editor
        if (column && typeof column.type === 'object') {
            const closes = typeof column.type.closeEditor === 'function';
            if (closes) {
                value = this.closeCustom(cell, save, x, y, column as ColumnOptions & { type: jspreadsheet.CustomEditor });
            }
            // closeEditor can have opened the editor again
            if (this.opens === opens || this.cell !== cell) {
                worksheet.rowManager.leave(() => blurIn(cell));
            }
            // closeEditor or a handler of the blur can have moved the cell, or deleted it. Then there is nothing to save.
            // In the row source mode, a refresh of the row gives its place a new cell, which gets the value.
            if (record && (worksheet.rowSource ? worksheet.records[y]?.[x] : this.getRecord(cell) === record)) {
                ({ x, y } = record);
            } else if (record) {
                isDeleted = true;
                save = false;
                this.restoreDeleted(cell, record, html);
            }
            if (save !== true) {
                value = undefined;
            } else if (!closes) {
                // A custom type without closeEditor gives no new value: the cell keeps its value, or gets one at the blur
                value = worksheet.options.data[y][x];
            }
        }

        // A handler can have removed a built-in editor from its cell. Then there is no new value.
        const isRemoved = typeof column?.type !== 'object' && !hasEditor(cell, column);
        if (isRemoved) {
            save = false;
        }

        // Get cell properties
        if (save === true) {
            if (!column || typeof column.type !== 'object') {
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

                    if (!input.calendar?.removed && this.isOpened(value, column)) {
                        // The user changed nothing, so the cell keeps its value, also one that it got while the editor was open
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
            if (worksheet.options.data[y][x] == worksheet.formulas.toText(value)) {
                this.restore(cell, x, y, column, html);
            } else {
                // A built-in editor goes first, so that a change that onbeforechange cancels leaves the cell as it was
                if (!(column && typeof column.type === 'object')) {
                    this.restore(cell, x, y, column, html);
                }
                const newValue = value;
                const isCustom = column && typeof column.type === 'object';
                const outer = this.target;
                const target = { cell, isShown: false };
                const nodes = Array.from(cell.childNodes);
                this.target = target;
                try {
                    worksheet.history.save(() => worksheet.setValue(cell, newValue));
                } catch (error) {
                    // The cell of a custom type shows its new value already
                    if (isCustom && target.isShown) {
                        this.finish(cell, opens);
                    }
                    throw error;
                } finally {
                    this.target = outer;
                    // onbeforechange can cancel the change, throw an error or delete the cell, before the cell of a custom type
                    // gets its content back. It can also have opened the editor of the cell again. A cell that a merged range
                    // covers since has an empty value. In the row source mode, a cell that left the table does not come back.
                    if (isCustom && record && (this.cell !== cell || this.opens === opens)) {
                        const isThere = this.getRecord(cell) === record;
                        const isCovered = !isThere && worksheet.records[record.y]?.[record.x] === record;
                        if (isThere) {
                            if (!target.isShown) {
                                this.restoreCanceled(cell, nodes, () => this.restore(cell, record.x, record.y, column, html));
                            }
                        } else if (!worksheet.rowSource && (isCovered || !target.isShown)) {
                            this.restoreDeleted(cell, record, html);
                        }
                    }
                }
            }
        } else if (!isDeleted) {
            if (!isRemoved && typeof column?.type !== 'object') {
                // No dropdown, calendar or color picker yet during oncreateeditor
                if (column?.type === 'dropdown') {
                    (cell.children[0] as Partial<EditorElement>).dropdown?.close(true);
                } else if (column?.type === 'calendar') {
                    (cell.children[0] as Partial<EditorElement>).calendar?.close(true);
                } else if (column?.type === 'color') {
                    (cell.children[0] as Partial<EditorElement>).color?.close(true);
                } else {
                    (cell.children[0] as EditorElement).onblur = null;
                }
            }

            // Restore value
            this.restore(cell, x, y, column, html);
        }

        // The edit ends before the event, because its handler can open another editor
        this.finish(cell, opens);

        // A handler of the save can have moved the cell
        const current = this.getRecord(cell);
        if (current) {
            ({ x, y } = current);
        }

        // On edition end
        try {
            worksheet.dispatch('oneditionend', worksheet, cell, x, y, value, save);
        } finally {
            this.leave(cell);
        }
    }

    /**
     * After the edit of a cell, the cell is a focus target again, unless a handler opened its editor again. When a handler
     * deleted or hid the cell, or another cell is selected, this one is.
     */
    private leave(cell: HTMLTableCellElement) {
        const { selection } = this.worksheet;
        if (this.cell === cell) {
            return;
        }
        if (!selection.isVisibleCell(cell)) {
            selection.updateTabStop(false);
        } else if (selection.activeCell !== cell) {
            cell.tabIndex = -1;
        }
        selection.restoreActiveCell();
    }

    /**
     * Toogle
     */
    setCheckRadioValue() {
        const worksheet = this.worksheet;

        const cells = [];
        // The covered cells of a merged range have the element of its first cell, which changes once
        for (const element of new Set(worksheet.selection.highlighted.map((cell) => cell.element))) {
            let x = parseInt(element.getAttribute('data-x'));
            let y = parseInt(element.getAttribute('data-y'));
            // In the row source mode, the cell can show the input of the first cell of its range, which changes when it has a
            // record
            const first = worksheet.rowSource?.firstCellOf(x, y);
            if (first) {
                [x, y] = first;
                if (!worksheet.records[y]?.[x]) {
                    continue;
                }
            }

            const column = worksheet.options.columns[worksheet.cells.getColumnIndex(x, y)];
            if (column.type === 'checkbox' || column.type === 'radio') {
                cells.push({ x, y, value: !worksheet.options.data[y][x] });
            }
        }
        worksheet.setValue(cells);
    }
}
