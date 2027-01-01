import { getColumnNameFromId, getIdFromColumnName } from '../utils/internalHelpers.js';
import { getStyleText, isPlace, markClippedLines, setStyleText } from '../utils/position.js';
import { forEachRecordRow } from './RowSource.js';
import type { Worksheet } from '../types/internal';

/** A style declaration read and written by property name, for example style['color'] */
type StyleProperties = Record<string, string>;

/** The value of a property in the style of a cell. The place of a frozen cell after a scroll is not its style. */
function getProperty(cell: HTMLElement, key: string) {
    return isPlace(cell, key) ? '' : (cell.style as unknown as StyleProperties)[key];
}

/**
 * Split a style text into its declarations at the semicolons that are outside quotes and parentheses, so that a value
 * such as url(data:image/png;base64,...) or "a;b" stays whole.
 * @param text - The style text, for example "color: red; background: url(...)".
 */
function splitDeclarations(text: string) {
    const declarations: string[] = [];
    let start = 0;
    let quote = '';
    let depth = 0;

    for (let i = 0; i < text.length; i++) {
        const char = text[i];
        if (quote) {
            if (char === '\\') {
                // The next character is escaped
                i++;
            } else if (char === quote) {
                quote = '';
            }
        } else if (char === '"' || char === "'") {
            quote = char;
        } else if (char === '(') {
            depth++;
        } else if (char === ')' && depth > 0) {
            depth--;
        } else if (char === ';' && depth === 0) {
            declarations.push(text.substring(start, i));
            start = i + 1;
        }
    }
    declarations.push(text.substring(start));

    return declarations;
}

/**
 * The styles of the cells of a worksheet, kept in the style attribute of each cell.
 *
 * Each worksheet has one, as worksheet.styles. getStyle, setStyle and resetStyle call it.
 */
export class Styles {
    readonly worksheet: Worksheet;

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    /**
     * Get style information from cell(s)
     * @param cell - The cell name, for example "B3". Without it, the style of all cells.
     * @param key - A CSS property, for example "color". Without it, the whole style.
     */
    get(cell?: string | number[], key?: string): Record<string, string> | string {
        const worksheet = this.worksheet;

        // Cell
        if (!cell) {
            // Control vars
            const data: Record<string, string> = {};

            // The column count of the first row with a record
            let x = -1;

            // Go through the rows with a record: in the row source mode, the frozen rows and the window
            forEachRecordRow(worksheet, (j) => {
                if (x < 0) {
                    x = worksheet.options.data[j].length;
                }
                for (let i = 0; i < x; i++) {
                    // A column outside the column window has no cell
                    const record = worksheet.records[j][i];
                    if (!record) {
                        continue;
                    }
                    // Value
                    const v = key ? getProperty(record.element, key) : getStyleText(record.element);

                    // Any meta data for this column?
                    if (v) {
                        // Column name
                        const k = getColumnNameFromId([i, j]);
                        // Value
                        data[k] = v;
                    }
                }
            });

            return data;
        } else {
            cell = getIdFromColumnName(cell as string);

            const element = worksheet.records[cell[1]]?.[cell[0]]?.element;
            if (!element) {
                return '';
            }
            return key ? getProperty(element, key) : getStyleText(element);
        }
    }

    /**
     * Set the style of cell(s)
     * @param o - The cell name, for example "B3", or the styles by cell name.
     * @param k - A CSS property, with a cell name.
     * @param v - The value, with a cell name.
     * @param force - Also style read-only cells, and set a value that the cell already has.
     * @param ignoreHistoryAndEvents - Add no history. The onchangestyle event still occurs.
     */
    set(o: string | Record<string, string | string[]>, k?: string | null, v?: string | null, force?: boolean, ignoreHistoryAndEvents?: boolean) {
        const worksheet = this.worksheet;

        // Lists of 'property:value' entries by cell name, joined into one string per cell below
        const newValue: Record<string, string[][]> = {};
        const oldValue: Record<string, string[][]> = {};

        /**
         * Apply style
         * @param cellId - The cell name.
         * @param key - A CSS property.
         */
        function applyStyle(cellId: string, key: string, value: string) {
            // Position
            const cell = getIdFromColumnName(cellId);

            if (worksheet.records[cell[1]]?.[cell[0]] && (worksheet.records[cell[1]][cell[0]].element.classList.contains('readonly') === false || force)) {
                // Current value
                const currentValue = (worksheet.records[cell[1]][cell[0]].element.style as unknown as StyleProperties)[key];

                // The history keeps the own value of a cell that shows the text of a merged range
                const ownValue = worksheet.rowSource?.texts.ownValue(cellId, key) ?? currentValue;

                // Change layout
                if (currentValue === value && !force) {
                    value = '';
                    (worksheet.records[cell[1]][cell[0]].element.style as unknown as StyleProperties)[key] = '';
                } else {
                    (worksheet.records[cell[1]][cell[0]].element.style as unknown as StyleProperties)[key] = value;
                }
                markClippedLines([worksheet.records[cell[1]][cell[0]].element]);
                worksheet.rowSource?.texts.styled(cellId, key);

                // History
                if (!oldValue[cellId]) {
                    oldValue[cellId] = [];
                }
                if (!newValue[cellId]) {
                    newValue[cellId] = [];
                }

                oldValue[cellId].push([`${key}:${ownValue}`]);
                newValue[cellId].push([`${key}:${value}`]);
            }
        }

        if (k && v) {
            // Get object from string
            if (typeof o === 'string') {
                applyStyle(o, k, v);
            }
        } else {
            const keys = Object.keys(o);
            for (const cellName of keys) {
                let style: string | string[] = (o as Record<string, string | string[]>)[cellName];
                if (typeof style === 'string') {
                    style = splitDeclarations(style);
                }
                for (const declaration of style) {
                    // Split into a new variable, so that the styles the application gave stay as they are
                    let property: string | string[] = declaration;
                    if (typeof property === 'string') {
                        // Split at the first colon only, because a value can have colons, for example url(http://...)
                        property = property.split(/:(.*)/);
                    }
                    // Apply value
                    // The cell gives its values without spaces around them, so a value is compared without them too
                    if (property[0].trim()) {
                        applyStyle(cellName, property[0].trim(), property[1]?.trim());
                    }
                }
            }
        }

        // The lists become strings in place
        let keys = Object.keys(oldValue);
        for (const cellName of keys) {
            (oldValue as Record<string, unknown>)[cellName] = oldValue[cellName].join(';');
        }
        keys = Object.keys(newValue);
        for (const cellName of keys) {
            (newValue as Record<string, unknown>)[cellName] = newValue[cellName].join(';');
        }

        if (!ignoreHistoryAndEvents) {
            // Keeping history of changes
            worksheet.history.add({
                action: 'setStyle',
                oldValue: oldValue as unknown as Record<string, string>,
                newValue: newValue as unknown as Record<string, string>,
            });
        }

        worksheet.dispatch('onchangestyle', worksheet, newValue as unknown as Record<string, string>);
    }

    /**
     * Remove the style of cells.
     * @param o - The cells, as the keys.
     * @param ignoreHistoryAndEvents - Add no history. The onchangestyle event still occurs.
     * @param force - Also give read-only cells their new style, for the undo of a paste.
     */
    reset(o: Record<string, string | string[]>, ignoreHistoryAndEvents?: boolean, force = false) {
        const worksheet = this.worksheet;

        for (const key of Object.keys(o)) {
            // Position
            const cell = getIdFromColumnName(key);
            if (worksheet.records[cell[1]]?.[cell[0]]) {
                setStyleText(worksheet.records[cell[1]][cell[0]].element, '');
                worksheet.rowSource?.texts.styled(key);
            }
        }
        worksheet.setStyle(o, null, null, force, ignoreHistoryAndEvents);
    }
}
