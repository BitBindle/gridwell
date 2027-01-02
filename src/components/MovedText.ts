import { getColumnNameFromId, getIdFromColumnName } from '../utils/internalHelpers.js';
import { getInput, keepOwnName } from '../utils/inputNames.js';
import type { Worksheet } from '../types/internal';

/** The style of a cell that move changes. */
type OwnStyle = Pick<CSSStyleDeclaration, 'whiteSpace' | 'textAlign' | 'color'>;

/** The properties of OwnStyle. */
const ownStyleKeys = ['whiteSpace', 'textAlign', 'color'] as const;

/** The property of OwnStyle for a CSS property, in either spelling, or undefined. */
function styleKey(property: string) {
    const key = property.trim().replace(/-([a-z])/g, (_, letter: string) => letter.toUpperCase());
    return (ownStyleKeys as readonly string[]).includes(key) ? (key as keyof OwnStyle) : undefined;
}

/** The style of a cell that move changes, as the cell has it now. */
function styleOf(element: HTMLElement): OwnStyle {
    const { whiteSpace, textAlign, color } = element.style;
    return { whiteSpace, textAlign, color };
}

/**
 * The text of the merged ranges whose first cell is outside the windows of the row source mode. The first cell of the
 * range that is in the windows shows the text of the first cell of the range. A second part of a range shows no text.
 *
 * The row source has one, as rowSource.texts. applyMerges of the row source moves the texts, and clearMerges puts the
 * cells back. The code that changes a cell or its style calls ownContent, keep and styled.
 */
export class MovedText {
    readonly worksheet: Worksheet;

    /** The cells that show another text than their own: the first cell of the merged range, or null for no text. */
    private readonly moved = new Map<string, [number, number] | null>();
    /**
     * The own white-space, text-align and color of the cells that show the text of a merged range, from before move gave
     * them the style of the text, and the values that move gave. A value can come from setStyle. rebuild puts back each
     * value that still is the value of move, so a setStyle after move stays.
     */
    private readonly ownStyle = new Map<string, { own: OwnStyle; shown: OwnStyle }>();

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    /** Forget all cells, when their records go. */
    reset() {
        this.moved.clear();
        this.ownStyle.clear();
    }

    /**
     * Show the text of the first cell of a merged range, at first, in the cell (x, y) of the windows. The cell takes the
     * wrap of the text, as the first cell has it. As Cells.render does, it takes the alignment of the first column when
     * the two columns have different alignments, and the color of the text when one of them is a color column. The values
     * of the cell do not change.
     */
    move(first: [number, number], x: number, y: number) {
        const worksheet = this.worksheet;
        const [fromX, fromY] = first;
        // The table has the value of the first cell when only its row is hidden
        const given = worksheet.records[fromY]?.[fromX]
            ? worksheet.options.data[fromY]
            : worksheet.rowSource!.values(fromY, worksheet.rowSource!.columns ? [fromX] : undefined);
        const value = worksheet.cells.toData(fromX, given?.[fromX]);
        const name = getColumnNameFromId([x, y]);
        this.moved.set(name, first);
        const element = worksheet.records[y][x].element;
        const td = worksheet.cells.create(fromX, fromY, value, true);
        // An editor in a cell that a new range hides closes without a save, as in the other modes. closeEditor does nothing
        // for another cell.
        worksheet.closeEditor(element, false);
        element.innerHTML = td.innerHTML;
        const input = getInput(td);
        if (input) {
            this.moveInput(input, first, x, y);
        }
        const own = this.ownStyle.get(name)?.own ?? styleOf(element);
        element.style.whiteSpace = td.style.whiteSpace;
        // The options of the columns that the two cells use, as Cells.render and create read them
        const columns = worksheet.options.columns;
        const firstOptions = columns?.[worksheet.cells.getColumnIndex(fromX, fromY)] || {};
        const other = columns?.[worksheet.cells.getColumnIndex(x, y)] || {};
        if (firstOptions.align !== other.align) {
            element.style.textAlign = td.style.textAlign;
        }
        if (firstOptions.type === 'color' || other.type === 'color') {
            element.style.color = td.style.color;
        }
        this.ownStyle.set(name, { own, shown: styleOf(element) });
        // The text goes through the render of the first column, as createRecord does
        const column = columns?.[fromX];
        if (column && typeof column.render === 'function') {
            worksheet.rowManager.runRender(() => {
                column.render!(element, value, fromX, fromY, worksheet, column);
                keepOwnName(element, input ? getColumnNameFromId(first) : undefined);
            });
        }
    }

    /**
     * Show the checkbox or the radio of the first cell of a merged range, at first, in the cell (x, y). When the first cell has
     * no record, a click has no cell to change, so the input is disabled.
     */
    private moveInput(input: HTMLInputElement, first: [number, number], x: number, y: number) {
        const { options, records, rowSource } = this.worksheet;
        // The group of the radios has the input of the first cell already
        input.removeAttribute('name');
        if (!records[first[1]]?.[first[0]]) {
            input.disabled = true;
            input.classList.add('jss_outside');
            // The checked radio of a row in the window is the one of the column. The cells that a range covers show none.
            const isCovered = this.worksheet.merges.coveredRows(first[0]);
            const others = Array.from(rowSource!.attachedRows()).filter((row) => row !== first[1] && !isCovered(row));
            if (input.type === 'radio' && others.some((row) => options.data[row]?.[first[0]] === true)) {
                input.checked = false;
            }
        }
        records[y][x].element.replaceChildren(input);
    }

    /** Whether the cell (x, y) shows the first cell of a merged range, and not its own value. */
    isMoved(x: number, y: number) {
        return !!this.moved.get(getColumnNameFromId([x, y]));
    }

    /**
     * Before a radio of column x is checked: the radios of merged ranges whose first cell is outside the window are unchecked,
     * as the browser does for the radios of one group.
     * @param checked - The row of the radio that is checked. A range that starts there keeps its state.
     */
    uncheck(x: number, checked?: number) {
        for (const [name, first] of this.moved) {
            if (first && first[1] !== checked && this.worksheet.cells.getColumnIndex(first[0], first[1]) === x) {
                const [column, row] = getIdFromColumnName(name);
                const cell = this.worksheet.records[row]?.[column];
                const input = cell && getInput(cell.element);
                if (input) {
                    input.checked = false;
                }
            }
        }
    }

    /**
     * After the application gave the cell a style, with setStyle, resetStyle or a paste: when the cell shows the text of a
     * merged range, the value of the property is its own value, which the cell keeps when it shows its own value again.
     * Without a property, this applies to the white-space, the alignment and the color.
     */
    styled(name: string, property?: string) {
        const saved = this.ownStyle.get(name);
        if (!saved) {
            return;
        }
        const [x, y] = getIdFromColumnName(name);
        const style = this.worksheet.records[y][x].element.style;
        const key = property && styleKey(property);
        for (const p of key ? [key] : ownStyleKeys) {
            saved.own[p] = style[p];
            saved.shown[p] = style[p];
        }
    }

    /**
     * The own value of a property of the cell, which the history keeps in place of the value of the first column of a
     * merged range. Undefined when the cell shows its own value, or for another property.
     */
    ownValue(name: string, property: string) {
        const saved = this.ownStyle.get(name);
        const key = saved && styleKey(property);
        return key ? saved.own[key] : undefined;
    }

    /** The style text of the cell with its own white-space, alignment and color, as ownValue. */
    ownStyleText(name: string, text: string) {
        const saved = this.ownStyle.get(name);
        if (!saved) {
            return text;
        }
        const element = document.createElement('td');
        element.setAttribute('style', text);
        for (const p of ownStyleKeys) {
            element.style[p] = saved.own[p];
        }
        return element.getAttribute('style') || '';
    }

    /** The cell (x, y) of the window shows no value, as a cell that a merged range hides. Its value does not change. */
    clear(x: number, y: number) {
        this.moved.set(getColumnNameFromId([x, y]), null);
        const { element } = this.worksheet.records[y][x];
        // As move does
        this.worksheet.closeEditor(element, false);
        element.innerHTML = '';
    }

    /**
     * After a change of the cell (x, y), a cell that shows the text of a merged range, or no text, shows it again in place
     * of its own value.
     */
    keep(x: number, y: number) {
        if (!this.moved.size) {
            return;
        }
        const first = this.moved.get(getColumnNameFromId([x, y]));
        if (first === null) {
            this.clear(x, y);
        } else if (first) {
            this.move(first, x, y);
        }
    }

    /** Show the text of the first cell (x, y) of a merged range again in the cell that shows it, when there is one. */
    refresh(x: number, y: number) {
        for (const [name, first] of this.moved) {
            if (first?.[0] === x && first[1] === y) {
                const cell = getIdFromColumnName(name);
                this.move(first, cell[0], cell[1]);
            }
        }
    }

    /**
     * Before a change of the cell (x, y): a cell that shows the text of a merged range, or no text, gets its own content
     * again, for example the input of a checkbox, so that the change finds it. keep then applies the rule again.
     */
    ownContent(x: number, y: number) {
        if (this.moved.size && this.moved.has(getColumnNameFromId([x, y]))) {
            this.rebuild(x, y);
        }
    }

    /**
     * Make the content of the cell (x, y) again from its value, as a new cell has it, and give the cell its own wrap,
     * alignment and color again.
     */
    private rebuild(x: number, y: number) {
        const worksheet = this.worksheet;
        const element = worksheet.records[y][x].element;
        const td = worksheet.cells.create(x, y, worksheet.options.data[y][x], true);
        element.innerHTML = td.innerHTML;
        if (getInput(td)) {
            element.replaceChildren(worksheet.cells.createInput(element, x, worksheet.options.data[y][x]));
        }
        const name = getColumnNameFromId([x, y]);
        const saved = this.ownStyle.get(name);
        if (saved) {
            for (const property of ownStyleKeys) {
                // A value that the application gave after move stays
                if (element.style[property] === saved.shown[property]) {
                    element.style[property] = saved.own[property];
                }
            }
            this.ownStyle.delete(name);
        }
    }

    /** The cells that showed the text of a merged range show their own value again. */
    restore() {
        const worksheet = this.worksheet;
        // The map is empty before showValue, so keep does not apply the text rule again
        const names = [...this.moved.keys()];
        this.moved.clear();
        for (const name of names) {
            const [x, y] = getIdFromColumnName(name);
            if (worksheet.records[y]?.[x]) {
                // The content of the cell can miss the parts of its column type, for example the input of a checkbox
                this.rebuild(x, y);
                worksheet.cells.showValue(x, y);
            }
        }
        // A cell that left the window has no own style to get back
        this.ownStyle.clear();
    }
}
