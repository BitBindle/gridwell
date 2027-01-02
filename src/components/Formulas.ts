import libraryBase from '../utils/libraryBase.js';
import { getColumnName } from '../utils/helpers.js';
import { getColumnNameFromId, getIdFromColumnName } from '../utils/internalHelpers.js';
import { isFormula, upperCaseNames } from '../utils/values.js';
import { Errors } from '../utils/errors.js';
import { renameInput } from '../utils/inputNames.js';
import type { CellRecord, FormulaText, HistoryCellChange, MergeInfo, Worksheet } from '../types/internal';

/** The rows (axis 1) or the columns (axis 0) that a delete removed, at their positions before the delete. */
interface Removed {
    axis: 0 | 1;
    index: number;
    count: number;
}

/**
 * An insert (count above 0) or a delete (count below 0) of rows (axis 1) or columns (axis 0) at index, with the number of
 * rows and columns of the table before it.
 */
interface Shift {
    axis: 0 | 1;
    index: number;
    count: number;
    rows: number;
    columns: number;
}

/**
 * The new name of a cell outside the table after an insert or a delete. Null when the delete removed the row or the column
 * of the cell. Undefined when the cell stays: a cell before the change, a cell of the table, or any other cell when the
 * change moves no row or column of the table, for example when it adds rows after the last row.
 */
function shiftName(name: string, shift: Shift): string | null | undefined {
    const first = shift.count > 0 ? shift.index : shift.index - shift.count;
    const moves = first < (shift.axis === 1 ? shift.rows : shift.columns);
    // An insert removes no cell, so an insert that moves no row or column of the table keeps all names
    if (!moves && shift.count > 0) {
        return undefined;
    }
    const cell = getIdFromColumnName(name);
    if ((cell[0] < shift.columns && cell[1] < shift.rows) || cell[shift.axis] < shift.index) {
        return undefined;
    }
    if (cell[shift.axis] < first) {
        return null;
    }
    if (!moves) {
        return undefined;
    }
    cell[shift.axis] += shift.count;
    return getColumnNameFromId(cell);
}

/** A result that a formula cell shows in the row source mode. */
type FormulaResult = {
    /** The formula. */
    text: string;
    value: unknown;
    /** The cells that the formula names, as x and y in turn. */
    cells: number[];
    /** How many of them had no value, because they are outside the windows, or had a result without all its values. */
    missing: number;
};

// Whether the console already said that no formula engine is registered
let noEngineWarned = false;

/**
 * Escapes the characters of a text that have a meaning in a regular expression.
 * @param text - The text.
 */
function escapeRegExp(text: string) {
    return text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Writes a text as a JavaScript string literal for the formula plugin. The plugin searches the value of each variable for
 * ranges, such as A:B in "Ratio A:B", so a colon is written as an escape, which gives the same text.
 * @param text - The text.
 */
function toStringLiteral(text: string) {
    return JSON.stringify(text).replace(/:/g, '\\u003a');
}

/**
 * The formulas of a worksheet: their calculation, the formula chain, the references to rename after columns or rows
 * move, are inserted or are deleted, and the footers.
 *
 * The formula chain keeps, for each cell that a formula refers to, the cells whose formulas refer to it. When the value
 * of a cell changes, the worksheet calculates these cells again (updateChain).
 *
 * Each worksheet has one, as worksheet.formulas. executeFormula calls execute, and the cells show the result of their
 * formula through parseValue (src/utils/values.ts), which calls it too.
 */
export class Formulas {
    readonly worksheet: Worksheet;

    /**
     * The names of the cells whose formulas refer to a cell, by the name of that cell. An entry stays when the formula
     * changes; updateChain skips a cell that no longer has a formula (issue #43).
     */
    chain: Record<string, string[]> = {};

    constructor(worksheet: Worksheet) {
        this.worksheet = worksheet;
    }

    /** The names of the cells whose dependents updateChain calculates now. */
    private readonly updating = new Set<string>();

    /**
     * In the row source mode, the results that the formula cells show, by cell name. A result stays when a cell that the formula
     * names leaves the windows, and the formulas of new rows use it. forget removes the results that a change makes old.
     */
    private readonly results = new Map<string, FormulaResult>();

    /** While attach runs: the formula cells that calculated already, because another formula names them. */
    private calculated: Set<string> | null = null;

    /** While attach runs: the results from before it. A formula that would get more values without a cell keeps the old one. */
    private before: Map<string, FormulaResult> | null = null;

    /** Whether the chain had an entry. Without one, attach has nothing to do. A count of the keys of a large chain is slow. */
    private used = false;

    /** True while keepChain runs a change: add does not change the chain then. */
    private paused = false;

    /** Keep that the formula of the cell `dependent` refers to the cell `cell`. Both are cell names, such as A1. */
    add(cell: string, dependent: string) {
        if (this.paused) {
            return;
        }
        this.used = true;
        if (!this.chain[cell]) {
            this.chain[cell] = [];
        }

        if (!this.chain[cell].includes(dependent)) {
            this.chain[cell].push(dependent);
        }
    }

    /**
     * Rename the cells in the chain after rows or columns moved. `references` gives the new name by the old name; the
     * cells that are not in it keep their names. Without keys, only the formula cells get new names, because the formula
     * texts keep the names of the cells that they refer to.
     */
    rename(references: Record<string, string>, keys = true) {
        const chain: Record<string, string[]> = {};

        for (const name of Object.keys(this.chain)) {
            // A name that a delete removed can get the same new name as a cell that moved, as the formula texts do. The
            // dependents of both stay, and a name without dependents leaves the chain.
            const key = (keys && references[name]) || name;
            const dependents = this.chain[name].map((dependent) => references[dependent] || dependent);
            if (dependents.length === 0) {
                continue;
            }
            if (!chain[key]) {
                chain[key] = dependents;
            } else {
                for (const dependent of dependents) {
                    if (!chain[key].includes(dependent)) {
                        chain[key].push(dependent);
                    }
                }
            }
        }

        this.chain = chain;
    }

    /**
     * Run a change and keep the chain as it was before it. Insert creates the cells of the new rows or columns before
     * the other cells move, so the formulas of the new cells would add their names before the names of the chain change.
     * updateTableReferences adds the new cells to the chain after the move.
     */
    keepChain<T>(change: () => T): T {
        const paused = this.paused;
        this.paused = true;
        try {
            return change();
        } finally {
            this.paused = paused;
        }
    }

    /**
     * Reads a formatted number, such as "$ 1,234.50", "1 234,5 €" or "-5%", with the decimal point of its column. Symbols
     * may come before and after the number, and its integer part may have thousands separators. Any other text, such as
     * "Room 12b" or a date, is not a number.
     * @param value - The value of a cell.
     * @param columnNumber - The column whose options the cell uses.
     * @returns The number, or null when the text is not a formatted number.
     */
    private parseNumber(value: unknown, columnNumber: number) {
        const worksheet = this.worksheet;

        // Decimal point. Column 0 has one too.
        const column = worksheet.options.columns[columnNumber];
        const decimal = column?.decimal ? column.decimal : '.';
        const thousands = decimal === ',' ? '.' : ',';

        // Symbols, such as a sign, a currency or a percent sign, then the integer part, then the decimal part, then symbols
        const symbols = '[^\\p{L}\\p{N}\\s]*';
        const pattern = new RegExp(`^(${symbols})\\s*(\\d[\\d\\s'${escapeRegExp(thousands)}]*?)(?:${escapeRegExp(decimal)}(\\d*))?\\s*${symbols}$`, 'u');
        const parts = pattern.exec(`${value}`.trim());

        if (!parts) {
            return null;
        }

        const sign = parts[1].includes('-') ? '-' : '';

        return Number(`${sign}${parts[2].replace(/\D/g, '')}.${parts[3] || '0'}`);
    }

    /** A new value of a cell or a footer, as the data keeps it: the cell names of a formula are in upper case. */
    toText<T>(value: T): T {
        // Most values are no formula, and the data can have many
        if (typeof value !== 'string' || value[0] !== '=' || this.worksheet.parent.config.parseFormulas === false) {
            return value;
        }
        return upperCaseNames(value) as T & string;
    }

    /**
     * Calculate a formula.
     * @param expression - The formula.
     * @param x - The column of its cell.
     * @param y - The row of its cell.
     * @param shown - The cell shows the result.
     */
    execute(expression: string, x?: number, y?: number, shown = false): unknown {
        const worksheet = this.worksheet;
        const { results, calculated, before } = this;
        const cellName = x != null && y != null ? getColumnNameFromId([x, y]) : null;
        if (shown && cellName && calculated?.has(cellName) && results.get(cellName)?.text === expression) {
            return results.get(cellName)!.value;
        }

        // The results and the formulas in progress, by cell name
        const formulaResults: Record<string, unknown> = {};
        const formulaLoopProtection: Record<string, boolean> = {};
        // Whether the formula names a cell that names itself, directly or through other cells
        let circular = false;
        // In the row source mode, the results with the cells that the formulas name
        const found = worksheet.rowSource ? new Map<string, FormulaResult>() : null;

        // A formula engine of the application calculates the formula in place of the formula plugin
        const formulaEngine = typeof worksheet.parent.config.formulaEngine === 'function' ? worksheet.parent.config.formulaEngine : null;

        // Calculate a formula, and keep its result in the row source mode
        function execute(text: string, x?: number, y?: number) {
            const cells: number[] = [];
            const value = calculate(text, cells, x, y);
            if (found && x != null && y != null) {
                const name = getColumnNameFromId([x, y]);
                const missing = worksheet.formulas.countMissing(cells, found);
                const old = before?.get(name);
                if (old?.text === text && old.missing < missing) {
                    found.set(name, old);
                    return old.value;
                }
                found.set(name, { text, value, cells, missing });
            }
            return value;
        }

        // Execute formula with loop protection. named gets the cells that the formula names, in the row source mode.
        function calculate(expression: string, named: number[], x?: number, y?: number): unknown {
            // The formula text as typed, for the formula engine
            const text = expression;

            // A formula without x and y, of a footer or of executeFormula, is in no cell: it has no name, no loop and no
            // place in the chain
            const parentId = x != null && y != null ? getColumnNameFromId([x, y]) : null;

            // Code protection
            if (parentId) {
                if (formulaLoopProtection[parentId]) {
                    if (!circular) {
                        console.error('Reference loop detected');
                    }
                    circular = true;
                    return '#ERROR';
                }

                formulaLoopProtection[parentId] = true;
            }

            // The names of the cells of a range
            function getRangeNames(from: string, to: string) {
                const names = [];
                const e1 = getIdFromColumnName(from);
                const e2 = getIdFromColumnName(to);
                const x1 = Math.min(e1[0], e2[0]);
                const x2 = Math.max(e1[0], e2[0]);
                const y1 = Math.min(e1[1], e2[1]);
                const y2 = Math.max(e1[1], e2[1]);

                for (let j = y1; j <= y2; j++) {
                    for (let i = x1; i <= x2; i++) {
                        names.push(getColumnNameFromId([i, j]));
                    }
                }

                return names;
            }

            // Range with $ remove $ (string literals are kept untouched)
            expression = expression.replace(/("(?:[^"]|"")*")|\$?([A-Z]+)\$?([0-9]+)/g, (match, literal, column, row) => {
                return literal ? literal : column + row;
            });

            // A range becomes the list of its cells. A string literal has no references, so it is kept as it is.
            expression = expression.replace(/("(?:[^"]|"")*")|([A-Z]+[0-9]+):([A-Z]+[0-9]+)/g, (match, literal, from, to) => {
                return literal ? literal : getRangeNames(from, to).join(',');
            });

            // Get the references, outside the string literals
            const stripped = expression.replace(/"(?:[^"]|"")*"/g, '""');
            const tokens = stripped.match(/([A-Z]+[0-9]+)/g);

            // Direct self-reference protection
            if (parentId && tokens?.includes(parentId)) {
                if (!circular) {
                    console.error('Self Reference detected');
                }
                circular = true;
                return '#ERROR';
            } else {
                // Expressions to be used in the parsing
                const formulaExpressions: Record<string, unknown> = {};
                // A reference to a formula cell whose result is #REF! gives the formula the result #REF!
                let refError = false;

                if (tokens) {
                    for (const reference of tokens) {
                        // Keep chain
                        if (parentId) {
                            worksheet.formulas.add(reference, parentId);
                        }
                        if (found) {
                            named.push(...getIdFromColumnName(reference));
                        }

                        // Do not calculate again. The formula engine reads the values of the references itself.
                        if (!formulaEngine && typeof (globalThis as unknown as Record<string, unknown>)[reference] === 'undefined') {
                            // Coords
                            const position = getIdFromColumnName(reference);
                            // Get value
                            let value: unknown;

                            if (typeof worksheet.options.data[position[1]]?.[position[0]] !== 'undefined') {
                                value = worksheet.options.data[position[1]][position[0]];
                            } else {
                                value = '';
                            }
                            // Get column data
                            if (`${value}`.substr(0, 1) === '=') {
                                const kept = results.get(reference);
                                if (typeof formulaResults[reference] !== 'undefined') {
                                    value = formulaResults[reference];
                                } else if (kept && kept.text === value) {
                                    value = kept.value;
                                } else {
                                    value = execute(value as string, position[0], position[1]);
                                    formulaResults[reference] = value;
                                }
                                if (value === '#REF!') {
                                    refError = true;
                                }
                            }
                            // Type!
                            if (`${value}`.trim() === '') {
                                // Null
                                formulaExpressions[reference] = null;
                            } else {
                                // eslint-disable-next-line eqeqeq -- a text that is a number equals the number
                                if (value == Number(value) && worksheet.parent.config.autoCasting !== false) {
                                    // Number
                                    formulaExpressions[reference] = Number(value);
                                } else {
                                    // Trying any formatted number
                                    // The decimal point of the column whose options the cell uses
                                    const number = worksheet.formulas.parseNumber(value, worksheet.cells.getColumnIndex(position[0], position[1]));
                                    if (worksheet.parent.config.autoCasting !== false && number !== null) {
                                        formulaExpressions[reference] = number;
                                    } else {
                                        // Text as a string literal, with its quotes and backslashes escaped
                                        formulaExpressions[reference] = toStringLiteral(`${value}`);
                                    }
                                }
                            }
                        }
                    }
                }

                let source = text;
                let given = false;

                const ret = worksheet.dispatch('onbeforeformula', worksheet, expression, x, y);
                if (ret === false) {
                    return expression;
                } else if (ret) {
                    expression = ret;
                    source = ret;
                    given = true;
                }

                // A delete gave a reference the text #REF!, and the formula shows #REF!. So does a formula that names a
                // formula cell with the result #REF!. The error functions, such as IFERROR, do not catch it. A formula
                // engine of the application gets the text.
                if (!formulaEngine && (refError || (given ? expression.replace(/"(?:[^"]|"")*"/g, '""') : stripped).includes('#REF!'))) {
                    return '#REF!';
                }

                // Hand string literals to the formula parser as variables, so characters such as $ or & inside them are not
                // interpreted as part of the formula syntax
                let literalIndex = 0;
                const parsedExpression = expression.substr(1).replace(/"(?:[^"]|"")*"/g, (literal) => {
                    const name = `__JSSSTR${literalIndex++}__`;
                    // The text of the literal, with "" as a quote, as JavaScript code: a backslash is a character, as in Excel
                    formulaExpressions[name] = toStringLiteral(literal.slice(1, -1).replace(/""/g, '"'));
                    return name;
                });

                // Convert formula to javascript
                let res;

                try {
                    if (formulaEngine) {
                        res = formulaEngine(worksheet, source, x === undefined ? x : Number(x), y === undefined ? y : Number(y));
                    } else if (libraryBase.formulaEngine) {
                        res = libraryBase.formulaEngine(parsedExpression, formulaExpressions, x, y, worksheet);
                    } else {
                        // Excel has no such error, so the cell tells that the application did not register an engine
                        if (!noEngineWarned) {
                            noEngineWarned = true;
                            console.warn(
                                'Jspreadsheet: no formula engine is registered, so the formulas show #ENGINE. Register one with jspreadsheet.setFormulaEngine(formula), where formula is the default export of @jspreadsheet/formula.'
                            );
                        }

                        res = '#ENGINE';
                    }

                    if (typeof res === 'function') {
                        res = '#ERROR';
                    }
                } catch (e) {
                    res = '#ERROR';

                    if (worksheet.parent.config.debugFormulas === true) {
                        console.log(expression.substr(1), formulaExpressions, e);
                    }
                }

                return res;
            }
        }

        // A formula with a circular reference has no result, and neither has a formula that names one
        const result = execute(expression, x, y);
        if (found && cellName) {
            if (!shown || circular) {
                found.delete(cellName);
            }
            if (circular) {
                // The cells of a circle calculate each time, so that each formula that names one finds the circle
                results.delete(cellName);
                found.clear();
            }
            for (const [name, item] of found) {
                results.set(name, item);
                calculated?.add(name);
            }
        }
        return circular ? '#ERROR' : result;
    }

    /**
     * Show again the result of each formula that names a cell at or after a start, and of the formulas that name these
     * formulas. Each formula cell shows its result once, with no data write and no event. A formula cell that a delete
     * removed leaves the chain.
     */
    private showResults(firstColumn: number, firstRow: number) {
        const worksheet = this.worksheet;
        function exists(name: string) {
            const [x, y] = getIdFromColumnName(name);
            return !!worksheet.records[y]?.[x];
        }

        const next: string[] = [];
        for (const name of Object.keys(this.chain)) {
            this.chain[name] = this.chain[name].filter(exists);
            const [x, y] = getIdFromColumnName(name);
            if (x >= firstColumn && y >= firstRow) {
                next.push(name);
            }
        }
        this.showDependents(next);
    }

    /**
     * The formula cells that name one of the cells, directly or through other formulas, in the order of their calculation:
     * each cell comes once, after the cells that it names. In a circle there is no such order, so the walk does not enter a
     * cell twice.
     * @param names - The names of the cells. One that names itself or another one is in the result too.
     * @param isFormulaCell - Whether a dependent of a cell is still a formula. Others end the walk.
     * @param formulas - The names of formula cells that are in the result too.
     */
    private getDependents(names: string[], isFormulaCell: (dependent: string, cell: string) => boolean, formulas: string[] = []) {
        const order: string[] = [];
        const entered = new Set<string>();
        // The cells in progress, each with its dependents that the walk did not enter yet. The last cell to end comes first,
        // and the walk starts at the last dependent, so the dependents of a cell keep their order.
        const open: { name: string | null; next: string[] }[] = [{ name: null, next: [] }];
        const dependentsOf = (name: string) => (this.chain[name] || []).filter((dependent) => isFormulaCell(dependent, name));
        // Cells that changed together often have the same dependents
        open[0].next = [...new Set([...formulas, ...names.flatMap(dependentsOf)])];
        while (open.length) {
            const { name, next } = open[open.length - 1];
            const dependent = next.pop();
            if (dependent === undefined) {
                open.pop();
                if (name) {
                    order.push(name);
                }
            } else if (!entered.has(dependent)) {
                entered.add(dependent);
                open.push({ name: dependent, next: dependentsOf(dependent) });
            }
        }
        return order.reverse();
    }

    /**
     * Whether a cell is outside the window of the row source mode. It has no record, and calculates when it shows. The first
     * cell of a merged range can show its text in another cell, which gets the new text.
     */
    private refreshOutside(x: number, y: number) {
        const { rowSource, records } = this.worksheet;
        if (!rowSource || records[y]?.[x]) {
            return false;
        }
        rowSource.texts.refresh(x, y);
        return true;
    }

    /** Forget all results, when all rows of the row source mode go. */
    resetResults() {
        this.results.clear();
        this.used = Object.keys(this.chain).length > 0;
    }

    /** Before a cell changes: forget its result, and those of the formulas that name it, directly or through other formulas. */
    forget(x: number, y: number) {
        if (!this.results.size && !this.before?.size) {
            return;
        }
        const names = new Set([getColumnNameFromId([x, y])]);
        // The loop also reaches the names that it adds
        for (const name of names) {
            this.results.delete(name);
            this.before?.delete(name);
            for (const dependent of this.chain[name] || []) {
                // A cell with a value in place of its formula stays in the chain. Its dependents do not change.
                const [column, row] = getIdFromColumnName(dependent);
                if (isFormula(this.worksheet.options.data[row]?.[column])) {
                    names.add(dependent);
                }
            }
        }
    }

    /**
     * The number of cells of the sheet without a value, because they are outside the windows of the row source mode, and of
     * formula cells whose result misses such a value. A formula engine of the application calculates these cells by itself, so
     * their results can come later, and do not count.
     * @param found - New results, which come before the kept ones. Without them, the results do not count, because they can
     * change.
     */
    private countMissing(cells: number[], found?: Map<string, FormulaResult>) {
        const { rowSource, options, headers, parent } = this.worksheet;
        const results = found && typeof parent.config.formulaEngine !== 'function' ? this.results : null;
        let count = 0;
        for (let i = 0; i < cells.length; i += 2) {
            const x = cells[i];
            const y = cells[i + 1];
            if (y < rowSource!.count && x < headers.length) {
                const value = options.data[y]?.[x];
                if (value === undefined) {
                    count++;
                } else if (results && isFormula(value)) {
                    const name = getColumnNameFromId([x, y]);
                    count += (found!.get(name) ?? results.get(name))?.missing ? 1 : 0;
                }
            }
        }
        return count;
    }

    /**
     * Make the cells of rows or columns that come in the windows of the row source mode, or of rows with new values. The data
     * has their values already. The formulas of the other cells that name one of them calculate again, unless other cells that
     * they name, directly or through other formulas, left the windows in the meantime: these formulas keep their results.
     * Each formula calculates once.
     * @param axis - 1 for rows, 0 for columns.
     * @param positions - The rows or the columns.
     * @param create - Makes the cells.
     * @param changed - The names of the cells that got another value. The formulas that name them calculate in any case.
     */
    attach(axis: 0 | 1, positions: number[], create: () => void, changed: string[] = []) {
        const { rowSource, options, headers, cells } = this.worksheet;
        const added = new Set(positions);
        const names: string[] = [];
        // Also without a result: the formulas of a circle have none, and the new values can open it
        if (this.used) {
            const columns = axis === 0 ? positions : (rowSource!.columns?.attachedColumns() ?? Array.from(headers.keys()));
            for (const y of axis === 1 ? positions : rowSource!.attachedRows()) {
                for (const x of columns) {
                    names.push(getColumnNameFromId([x, y]));
                }
            }
        }
        // Cells outside the windows that give their text to a merged range
        const outside = new Set<string>();
        const calculates = new Map<string, boolean>();
        const outdated = new Set(
            this.getDependents(changed, (name) => {
                const [x, y] = getIdFromColumnName(name);
                return isFormula(options.data[y]?.[x]);
            })
        );
        const order = this.getDependents(names, (name) => {
            if (!calculates.has(name)) {
                const cell = getIdFromColumnName(name) as [number, number];
                const [x, y] = cell;
                const result = this.results.get(name);
                const calculate = !added.has(cell[axis]) && (!result || outdated.has(name) || this.countMissing(result.cells) <= result.missing);
                if (calculate && !this.worksheet.records[y]?.[x]) {
                    outside.add(name);
                }
                calculates.set(name, calculate && isFormula(options.data[y]?.[x]));
            }
            return calculates.get(name)!;
        });
        const { calculated, before } = this;
        // An event handler of create can attach other rows
        this.before = new Map(before);
        for (const name of names) {
            this.results.delete(name);
            this.before.delete(name);
        }
        for (const name of [...order, ...outside]) {
            const result = this.results.get(name);
            if (result) {
                if (!outdated.has(name)) {
                    this.before.set(name, result);
                }
                this.results.delete(name);
            }
        }
        this.calculated = new Set();
        try {
            create();
            for (const name of [...order, ...outside]) {
                const [x, y] = getIdFromColumnName(name);
                if (!this.refreshOutside(x, y)) {
                    cells.showValue(x, y);
                }
            }
        } finally {
            this.calculated = calculated;
            this.before = before;
        }
    }

    /** Forget the formula cells of the rows (axis 1) or columns (axis 0) that left the windows. They calculate when they show. */
    drop(axis: 0 | 1, positions: Set<number>) {
        const { chain, results } = this;
        // Many cells have the same dependent, for example a sum of a large range
        const left = new Map<string, boolean>();
        function stays(dependent: string) {
            let leaves = left.get(dependent);
            if (leaves === undefined) {
                leaves = positions.has(getIdFromColumnName(dependent)[axis]);
                left.set(dependent, leaves);
            }
            return !leaves;
        }
        for (const name of Object.keys(chain)) {
            if (chain[name].every(stays)) {
                continue;
            }
            chain[name] = chain[name].filter(stays);
            if (!chain[name].length) {
                delete chain[name];
            }
        }
        for (const name of results.keys()) {
            if (positions.has(getIdFromColumnName(name)[axis])) {
                results.delete(name);
            }
        }
    }

    /**
     * Show again the result of each formula that names one of the cells, directly or through other formulas.
     * @param names - The names of the cells.
     * @param formulas - The names of formula cells that show their results again too. Each formula calculates once.
     */
    showDependents(names: string[], formulas: string[] = []) {
        const { options, cells } = this.worksheet;
        const isFormulaCell = (name: string) => {
            const [x, y] = getIdFromColumnName(name);
            if (this.refreshOutside(x, y)) {
                return false;
            }
            // A cell that has no formula any more stays in the chain until the next change, also when its row is deleted
            return isFormula(options.data[y]?.[x]);
        };
        for (const name of this.getDependents(names, isFormulaCell, formulas)) {
            const [x, y] = getIdFromColumnName(name);
            cells.showValue(x, y);
        }
    }

    /**
     * The changed cells whose formulas must calculate again: another cell that they name, directly or through other
     * formulas, changed after them. The others have their results already, also when they name themselves through other
     * cells.
     * @param names - The names of the changed cells, in the order of their changes.
     */
    private getOutdated(names: string[], isFormulaCell: (dependent: string, cell: string) => boolean) {
        const outdated = new Set<string>();
        // The cells that name a cell with a later change
        const reached = new Set<string>();
        for (const changed of [...names].reverse()) {
            if (reached.has(changed)) {
                outdated.add(changed);
            }
            const next = [changed];
            let name: string | undefined;
            while ((name = next.pop()) !== undefined) {
                for (const dependent of this.chain[name] || []) {
                    if (!reached.has(dependent) && isFormulaCell(dependent, name)) {
                        reached.add(dependent);
                        next.push(dependent);
                    }
                }
            }
        }
        return outdated;
    }

    /**
     * Calculate the formulas that name one of the changed cells again, directly or through other formulas. Call it once,
     * after all cells of the change have their new values: each formula calculates once, with its events.
     * @param changed - The records of the changed cells, in the order of their changes. A handler can have moved or removed
     * them since.
     * @param records - Gets the change of each formula cell, for the history and for onafterchanges.
     * @param errors - The errors of the change before. An error of a formula joins them, and the first one is thrown at the end.
     */
    updateChain(changed: CellRecord[], records: HistoryCellChange[], errors: unknown[] = []) {
        const worksheet = this.worksheet;

        // In the row source mode, the cells keep their places, and refreshRows in a handler gives them new records
        function isThere(cell: CellRecord) {
            return !!worksheet.rowSource || worksheet.records[cell.y]?.[cell.x] === cell;
        }

        // The last change of a cell counts
        const names = new Set<string>();
        for (const cell of changed) {
            if (isThere(cell)) {
                const name = getColumnNameFromId([cell.x, cell.y]);
                names.delete(name);
                names.add(name);
            }
        }

        // An onchange handler of one of the formulas changed the cell again. The formulas show their new results, but without
        // events, because the handler would change the cell without end.
        const again = [...names].filter((name) => this.updating.has(name));
        if (again.length) {
            this.showDependents(again);
            for (const name of again) {
                names.delete(name);
            }
        }

        const kinds = new Map<string, 'formula' | 'value' | 'outside'>();
        const isFormulaCell = (dependent: string, cell: string) => {
            let kind = kinds.get(dependent);
            if (!kind) {
                const [column, row] = getIdFromColumnName(dependent);
                if (this.refreshOutside(column, row)) {
                    kind = 'outside';
                } else {
                    kind = isFormula(worksheet.options.data[row]?.[column]) ? 'formula' : 'value';
                }
                kinds.set(dependent, kind);
            }
            if (kind === 'value') {
                // No longer a formula: it leaves the chain. Its value does not change, so the formulas that name it stay as
                // they are.
                this.chain[cell] = this.chain[cell].filter((name) => name !== dependent);
            }
            return kind === 'formula';
        };

        const outdated = names.size > 1 ? this.getOutdated([...names], isFormulaCell) : new Set<string>();
        // A handler can insert, move or delete rows and columns during the calculation. The records keep the places of the
        // cells.
        const cells = this.getDependents([...names], isFormulaCell)
            .filter((dependent) => !names.has(dependent) || outdated.has(dependent))
            .map((dependent) => {
                const [column, row] = getIdFromColumnName(dependent);
                return worksheet.records[row][column];
            });

        for (const name of names) {
            this.updating.add(name);
        }
        // The cells whose formula onbeforechange replaced
        const replaced: string[] = [];
        try {
            for (const cell of cells) {
                const { x: column, y: row } = cell;
                const value = worksheet.options.data[row]?.[column];
                if (isThere(cell) && isFormula(value)) {
                    const record = worksheet.cells.update(column, row, value, true, (change) => records.push(change));
                    if (record && record.value !== value) {
                        replaced.push(getColumnNameFromId([cell.x, cell.y]));
                    }
                }
            }
            // A changed cell can name such a cell, and has the result of the old formula
            if (replaced.length) {
                this.showDependents(replaced);
            }
        } catch (error) {
            errors.push(error);
        }
        for (const name of names) {
            this.updating.delete(name);
        }
        if (errors.length) {
            throw errors[0];
        }
    }

    /**
     * Update formula
     */
    updateFormula(formula: string, referencesToUpdate: Record<string, string>) {
        const testLetter = /[A-Z]/;
        const testNumber = /[0-9]/;

        let newFormula = '';
        let letter = null;
        let number = null;
        let token = '';

        // for...of would read the string by code points, and this loop reads its UTF-16 code units
        // eslint-disable-next-line @typescript-eslint/prefer-for-of
        for (let index = 0; index < formula.length; index++) {
            if (testLetter.exec(formula[index])) {
                letter = 1;
                number = 0;
                token += formula[index];
            } else if (testNumber.exec(formula[index])) {
                number = letter ? 1 : 0;
                token += formula[index];
            } else {
                if (letter && number) {
                    token = referencesToUpdate[token] ? referencesToUpdate[token] : token;
                }
                newFormula += token;
                newFormula += formula[index];
                letter = 0;
                number = 0;
                token = '';
            }
        }

        if (token) {
            if (letter && number) {
                token = referencesToUpdate[token] ? referencesToUpdate[token] : token;
            }
            newFormula += token;
        }

        return newFormula;
    }

    /**
     * Whether a cell or a footer of the worksheet holds a formula.
     */
    private hasFormulas() {
        for (const footer of this.worksheet.options.footers || []) {
            if (footer.some((value) => typeof value === 'string' && value[0] === '=')) {
                return true;
            }
        }
        for (const row of this.worksheet.options.data) {
            // The row source mode has rows without values
            if (!row) {
                continue;
            }
            for (const value of row) {
                if (typeof value === 'string' && value[0] === '=') {
                    return true;
                }
            }
        }
        return false;
    }

    /**
     * Give a formula the new names of the cells that moved. A cell name keeps its $ signs: they fix a reference for a
     * copy, not for an insert or a delete. The string literals, the function names, such as LOG10, and the cells and
     * ranges after a worksheet name and a !, also a quoted name, do not change.
     *
     * With removed, a delete removed rows or columns. A reference to a removed cell becomes #REF!, with or without $
     * signs. A range that keeps some of its cells ends at the first and the last cell that stay, with the $ signs of its
     * ends. A range that loses all its cells becomes #REF!.
     *
     * referencesToUpdate gives the new names of the cells of the table. With shift, a reference to a cell outside the
     * table moves as the cells of its rows or columns would move. When the insert or the delete moves no row or column
     * of the table, for example when it adds rows after the last row, these references stay.
     * @param removed - The removed rows (axis 1) or columns (axis 0), at their positions before the delete.
     * @param shift - The insert or the delete.
     * @returns The new text, and if the formula named a removed cell, alone or in a range, so that its result changes.
     */
    private renameReferences(formula: string, referencesToUpdate: Record<string, string>, removed?: Removed, shift?: Shift) {
        // Give a cell name the column and the row of another cell, and keep its $ signs
        function withName(token: string, name: string) {
            const [, column, row] = /^([A-Z]+)([0-9]+)$/.exec(name)!;
            return token.replace(/^(\$?)[A-Z]+(\$?)[0-9]+$/, `$1${column}$2${row}`);
        }
        function rename(token: string) {
            const plain = token.replace(/\$/g, '');
            const name = referencesToUpdate[plain] || (shift && shiftName(plain, shift));
            return name ? withName(token, name) : token;
        }
        const end = removed ? removed.index + removed.count : 0;
        const axis = removed?.axis === 1 ? 1 : 0;
        function isRemoved(cell: number[]) {
            return !!removed && cell[axis] >= removed.index && cell[axis] < end;
        }
        let named = false;
        const text = formula.replace(
            // A string literal, or a worksheet name with the cell or the range after its !, stays as it is
            /("(?:[^"]|"")*"|(?:'(?:[^']|'')*'|[A-Za-z0-9_.]+)!(?:\$?[A-Z]+\$?[0-9]+(?::\$?[A-Z]+\$?[0-9]+)?)?)|(?<![A-Za-z0-9_.!$])(\$?[A-Z]+\$?[0-9]+)(?::(\$?[A-Z]+\$?[0-9]+))?(?![A-Za-z0-9_.!(])/g,
            (match, kept: string | undefined, from: string, to: string | undefined) => {
                if (kept) {
                    return kept;
                }
                if (!removed) {
                    return to ? `${rename(from)}:${rename(to)}` : rename(from);
                }
                const fromCell = getIdFromColumnName(from.replace(/\$/g, ''));
                const fromGone = isRemoved(fromCell);
                if (!to) {
                    named ||= fromGone;
                    return fromGone ? '#REF!' : rename(from);
                }
                const toCell = getIdFromColumnName(to.replace(/\$/g, ''));
                const toGone = isRemoved(toCell);
                named ||= Math.min(fromCell[axis], toCell[axis]) < end && Math.max(fromCell[axis], toCell[axis]) >= removed.index;
                if (fromGone && toGone) {
                    return '#REF!';
                }
                // A removed end of a range goes to the first cell after the removed cells, or to the last cell before
                // them, which is in the range
                const first = fromCell[axis] <= toCell[axis];
                function renameEnd(token: string, cell: number[], gone: boolean, low: boolean) {
                    if (!gone) {
                        return rename(token);
                    }
                    cell[axis] = low ? removed!.index : removed!.index - 1;
                    return withName(token, getColumnNameFromId(cell));
                }
                return `${renameEnd(from, fromCell, fromGone, first)}:${renameEnd(to, toCell, toGone, !first)}`;
            }
        );
        return { text, named };
    }

    /**
     * Update the formulas of the cells, and for an insert or a delete the formulas of the footers. With removed, a delete
     * removed rows or columns, and the references to its cells become #REF!.
     * @param keepText - Whether a cell keeps its text. A footer has no row, so it gets no y.
     * @param shift - The insert, the delete, or their undo or redo. Null for a move or a sort.
     * @returns The formulas whose texts the delete changed, at their positions before the delete, with their texts before
     * it.
     */
    private updateFormulas(referencesToUpdate: Record<string, string>, keepText: (x: number, y?: number) => boolean, shift: Shift | null, removed?: Removed) {
        const worksheet = this.worksheet;
        const changed: FormulaText[] = [];
        // The new names of the cells that the undo of a delete moves back, as the insert gives them
        const back = removed ? Object.fromEntries(Object.entries(referencesToUpdate).map(([from, to]) => [to, from])) : undefined;
        const undo = shift && {
            ...shift,
            count: -shift.count,
            rows: shift.rows + (shift.axis === 1 ? shift.count : 0),
            columns: shift.columns + (shift.axis === 0 ? shift.count : 0),
        };

        // Give a formula its new text. A formula that named a removed cell calculates again. The undo of the delete moves
        // the names back, and the history keeps the texts that it does not give back, also of a formula that the delete
        // did not change.
        const update = (value: string, i: number, j: number, footer: boolean) => {
            // A move or a sort renames the cells one by one, so it would cut a range. It keeps the rule of version 5.
            if (!shift) {
                return this.updateFormula(value, referencesToUpdate);
            }
            const result = this.renameReferences(value, referencesToUpdate, removed, shift);
            if (removed && (result.named || this.renameReferences(result.text, back!, undefined, undo!).text !== value)) {
                const moved = (removed.axis === 1 ? j : i) >= removed.index && !(footer && removed.axis === 1) ? removed.count : 0;
                const x = removed.axis === 0 ? i + moved : i;
                const y = removed.axis === 1 ? j + moved : j;
                changed.push(footer ? { x, y, text: value, footer } : { x, y, text: value });
            }
            return result.text;
        };

        // Update formulas. The formula of a cell that an undo or a redo adds already names the cells at their new positions.
        for (let j = 0; j < worksheet.options.data.length; j++) {
            const row = worksheet.options.data[j];
            for (let i = 0; i < worksheet.options.data[0].length; i++) {
                if (keepText(i, j)) {
                    continue;
                }
                const value = `${row[i]}`;
                if (value.substr(0, 1) === '=') {
                    const newFormula = update(value, i, j, false);
                    if (newFormula !== value) {
                        row[i] = newFormula;
                    }
                }
            }
        }

        // A save of the editor that is not in the history yet can have formulas
        worksheet.history.updateSaves((formula) =>
            shift ? this.renameReferences(formula, referencesToUpdate, removed, shift).text : this.updateFormula(formula, referencesToUpdate)
        );

        // The footers name the cells too. setFooter shows their new results. A move or a sort keeps their texts.
        for (const [j, footer] of ((shift && worksheet.options.footers) || []).entries()) {
            for (let i = 0; i < footer.length; i++) {
                const value = `${footer[i]}`;
                if (value.substr(0, 1) === '=' && !keepText(i)) {
                    const newFormula = update(value, i, j, true);
                    if (newFormula !== value) {
                        footer[i] = newFormula;
                    }
                }
            }
        }

        // Update formula chain. The names of the cells outside the table move as the formula texts do, and the names of the
        // cells that the delete removed leave the chain.
        const outside: Record<string, string> = {};
        if (shift) {
            for (const name of Object.keys(this.chain)) {
                const shifted = referencesToUpdate[name] ? undefined : shiftName(name, shift);
                if (shifted) {
                    outside[name] = shifted;
                } else if (shifted === null && removed) {
                    delete this.chain[name];
                }
            }
        }
        worksheet.formulas.rename(Object.keys(outside).length ? { ...referencesToUpdate, ...outside } : referencesToUpdate);

        // A formula that names #REF! in place of a removed cell has another result now, and so have the formulas that
        // name it
        if (changed.length) {
            const names: string[] = [];
            for (const cell of changed) {
                if (cell.footer) {
                    continue;
                }
                const moved = removed!.axis === 1 ? cell.y >= removed!.index : cell.x >= removed!.index;
                const x = removed!.axis === 0 && moved ? cell.x - removed!.count : cell.x;
                const y = removed!.axis === 1 && moved ? cell.y - removed!.count : cell.y;
                if (worksheet.records[y]?.[x]) {
                    worksheet.cells.showValue(x, y);
                    names.push(getColumnNameFromId([x, y]));
                }
            }
            this.showDependents(names);
        }

        return changed;
    }

    /**
     * The insert or the delete of updateTableReferences, with the size of the table before it. Null for a move or a sort.
     */
    private shiftOf(inserted?: { axis: 0 | 1; index: number; count: number }, removed?: Removed): Shift | null {
        const change = inserted || removed;
        if (!change) {
            return null;
        }
        const count = inserted ? change.count : -change.count;
        return {
            axis: change.axis,
            index: change.index,
            count,
            rows: this.worksheet.options.data.length - (change.axis === 1 ? count : 0),
            columns: this.worksheet.headers.length - (change.axis === 0 ? count : 0),
        };
    }

    /**
     * Give formula cells and footers their texts again, for the undo of a delete, and show their results and the results
     * of the formulas that name them.
     */
    restoreTexts(texts: FormulaText[]) {
        const worksheet = this.worksheet;
        const names: string[] = [];
        for (const { x, y, text, footer } of texts) {
            if (footer) {
                if (worksheet.options.footers?.[y] && x < worksheet.options.footers[y].length) {
                    worksheet.options.footers[y][x] = text;
                }
            } else if (worksheet.options.data[y] && worksheet.records[y]?.[x] && !worksheet.history.takeText(x, y, text)) {
                worksheet.options.data[y][x] = text;
                worksheet.cells.showValue(x, y);
                names.push(getColumnNameFromId([x, y]));
            }
        }
        this.showDependents(names);
        // A footer can also name one of the cells
        if (texts.length) {
            this.setFooter();
        }
    }

    /**
     * Show the results of the formulas with a range that has other cells after an insert, a move or a sort, and of the
     * formulas that name them. The cells of the range that are new to the formula get their place in the chain.
     * @param firstColumn - The first column of the cells that moved.
     * @param firstRow - The first row of the cells that moved.
     * @param inserted - The new rows or columns of an insert. The other ranges keep their cells then. With the count 0, the place
     * where the undo of an insert removed them.
     * @param changed - The names of other cells that changed. The formulas that name them show their results too.
     */
    private showRanges(firstColumn: number, firstRow: number, inserted?: { axis: 0 | 1; index: number; count: number }, changed: string[] = []) {
        const { options, records } = this.worksheet;

        function hasOtherCells(formula: string) {
            for (const [, from, to] of formula.replace(/"(?:[^"]|"")*"|\$/g, '').matchAll(/([A-Z]+[0-9]+):([A-Z]+[0-9]+)/g)) {
                const start = getIdFromColumnName(from);
                const end = getIdFromColumnName(to);
                if (inserted) {
                    const { axis, index, count } = inserted;
                    if (Math.min(start[axis], end[axis]) < index + count && Math.max(start[axis], end[axis]) >= index) {
                        return true;
                    }
                } else if (Math.max(start[0], end[0]) >= firstColumn && Math.max(start[1], end[1]) >= firstRow) {
                    return true;
                }
            }
            return false;
        }

        const names: string[] = [];
        for (const [y, row] of options.data.entries()) {
            // The row source mode has rows without values
            for (const [x, value] of (row || []).entries()) {
                if (isFormula(value) && `${value}`.includes(':') && records[y]?.[x] && hasOtherCells(`${value}`)) {
                    names.push(getColumnNameFromId([x, y]));
                }
            }
        }
        this.showDependents(changed, names);
        if (!inserted && options.footers) {
            this.setFooter();
        }
    }

    /**
     * True when an insert, a delete, a move or a sort keeps the formula texts: with the option updateReferences false, and
     * during shiftRows and shiftColumns.
     */
    private keepsTexts() {
        return this.worksheet.parent.config.updateReferences === false || this.worksheet.quiet;
    }

    /**
     * Update the positions of the rows, the columns and the cells, and the references of the formulas, after rows or
     * columns move.
     * @param from - The first row or column that moved. The rows or columns before it keep their positions, so the update
     * starts there. Without it, the update reads each row and each column. `inserted` gives the rows (axis 1) or the
     * columns (axis 0) that an insert, an undo or a redo added: they get their place in the chain after the other cells
     * moved. With `keepTexts`, their formulas keep their texts, else their references move as the other references do.
     * `removed` gives the rows (axis 1) or the columns (axis 0) that a delete removed, at their old positions: the formula
     * cells that it removed leave the chain. With `refErrors`, the references to the removed cells become #REF!.
     * @param errors - Keeps an error of a handler of the editor, whose row can leave the frozen rows, until the end of the
     * change. Without it, the update throws the error at its end.
     * @returns The formula cells whose texts the delete changed, at their positions before the delete, with their texts
     * before it. The undo of the delete gives them back.
     */
    updateTableReferences(
        from: {
            row?: number;
            column?: number;
            inserted?: { axis: 0 | 1; index: number; count: number; keepTexts?: boolean };
            removed?: Removed & { refErrors?: boolean };
        } = {},
        errors?: Errors
    ): FormulaText[] {
        const worksheet = this.worksheet;
        if (worksheet.skipUpdateTableReferences) {
            return [];
        }
        let changed: FormulaText[] = [];

        let firstRow = Number.isInteger(from.row) ? Math.max(0, from.row!) : 0;
        let firstColumn = Number.isInteger(from.column) ? Math.max(0, from.column!) : 0;

        // A merged range that starts before the start and ends on or after it is read from its first cell, because the
        // record of a covered cell is the element of the first cell. A lower start can fall into another range that starts
        // before it, so the ranges are read from the last first row (or column) to the first one, in one pass.
        const ranges = Object.entries(worksheet.options.mergeCells || {}).map(([cellName, [colspan, rowspan]]) => {
            const [x, y] = getIdFromColumnName(cellName);
            return { x, y, colspan, rowspan };
        });
        for (const range of [...ranges].sort((a, b) => b.y - a.y)) {
            if (range.y < firstRow && range.y + range.rowspan > firstRow) {
                firstRow = range.y;
            }
        }
        for (const range of [...ranges].sort((a, b) => b.x - a.x)) {
            if (range.x < firstColumn && range.x + range.colspan > firstColumn) {
                firstColumn = range.x;
            }
        }

        // The new names of the moved cells are only for the formulas, the formula chain and the meta information
        const references = Object.keys(this.chain).length > 0 || Object.keys(worksheet.options.meta || {}).length > 0 || this.hasFormulas();

        // The cells that an insert or an undo added. Their position attributes can be of another position, for example
        // of the cell before a delete, so they give no old name.
        const inserted = from.inserted;
        function isInserted(x: number, y: number) {
            if (!inserted) {
                return false;
            }
            const position = inserted.axis === 1 ? y : x;
            return position >= inserted.index && position < inserted.index + inserted.count;
        }

        // A footer has no row: it keeps its text when the undo of a delete gives back its column
        function keepsText(x: number, y?: number) {
            if (y === undefined) {
                return !!inserted?.keepTexts && inserted.axis === 0 && isInserted(x, 0);
            }
            return !!inserted?.keepTexts && isInserted(x, y);
        }

        // Update headers
        for (let i = firstColumn; i < worksheet.headers.length; i++) {
            const x = parseInt(worksheet.headers[i].getAttribute('data-x'));

            if (x !== i) {
                // Update coords
                worksheet.headers[i].setAttribute('data-x', i);
                worksheet.headers[i].setAttribute('aria-colindex', i + 2);
                // Title
                if (!worksheet.headers[i].getAttribute('title')) {
                    worksheet.headers[i].innerHTML = getColumnName(i);
                }
            }
        }

        // Update all rows
        for (let j = firstRow; j < worksheet.rows.length; j++) {
            if (worksheet.rows[j]) {
                const y = parseInt(worksheet.rows[j].element.getAttribute('data-y'));

                if (y !== j) {
                    // Update coords
                    worksheet.rows[j].element.setAttribute('data-y', j);
                    worksheet.rows[j].element.children[0].setAttribute('data-y', j);
                    worksheet.accessibility.updateRowIndex(worksheet.rows[j].element, j);
                    // Row number
                    worksheet.rows[j].element.children[0].innerHTML = String(j + 1);
                }
            }
        }

        // Regular cells affected by this change: the new cell name by the old one
        const affectedTokens: Record<string, string> = {};
        // The merged cells affected by this change: false, or the new cell name and the column and row offsets
        const mergeCellUpdates: Record<string, false | [string, number, number]> = {};

        // Update cell
        function updatePosition(x: number, y: number, i: number, j: number) {
            if (x !== i) {
                worksheet.records[j][i].element.setAttribute('data-x', i);
                worksheet.records[j][i].element.setAttribute('aria-colindex', i + 2);
            }
            if (y !== j) {
                worksheet.records[j][i].element.setAttribute('data-y', j);
            }
            if (x !== i || y !== j) {
                renameInput(worksheet.records[j][i].element);
            }

            // Other updates
            if (isInserted(i, j)) {
                return;
            }
            if (references && (x !== i || y !== j)) {
                const columnIdFrom = getColumnNameFromId([x, y]);
                const columnIdTo = getColumnNameFromId([i, j]);
                affectedTokens[columnIdFrom] = columnIdTo;
            }
        }

        for (let j = firstRow; j < worksheet.records.length; j++) {
            for (let i = firstColumn; i < worksheet.records[0].length; i++) {
                if (worksheet.records[j][i]) {
                    // Current values
                    const x = parseInt(worksheet.records[j][i].element.getAttribute('data-x'));
                    const y = parseInt(worksheet.records[j][i].element.getAttribute('data-y'));

                    // Update column
                    if (worksheet.records[j][i].element.getAttribute('data-merged')) {
                        const columnIdFrom = getColumnNameFromId([x, y]);
                        const columnIdTo = getColumnNameFromId([i, j]);
                        if (mergeCellUpdates[columnIdFrom] == null) {
                            if (columnIdFrom === columnIdTo) {
                                mergeCellUpdates[columnIdFrom] = false;
                            } else {
                                const totalX = i - x;
                                const totalY = j - y;
                                mergeCellUpdates[columnIdFrom] = [columnIdTo, totalX, totalY];
                            }
                        }
                    } else {
                        updatePosition(x, y, i, j);
                    }
                }
            }
        }

        // Update the merged ranges. A range can move onto the old name of another range that did not move yet, so all
        // the old names go before the new names are written.
        const moved: [string, MergeInfo][] = [];
        for (const [key, update] of Object.entries(mergeCellUpdates)) {
            // A cell with data-merged that has no range in the options is skipped. Before, the update threw a TypeError.
            if (update && worksheet.options.mergeCells?.[key]) {
                const info = getIdFromColumnName(key);
                let x = info[0];
                let y = info[1];
                updatePosition(x, y, x + update[1], y + update[2]);

                const entry = worksheet.options.mergeCells[key] as MergeInfo;
                for (const cell of entry[2]!) {
                    x = parseInt(cell.getAttribute('data-x'));
                    y = parseInt(cell.getAttribute('data-y'));
                    // A formula can name a covered cell
                    if (references && !isInserted(x + update[1], y + update[2])) {
                        affectedTokens[getColumnNameFromId([x, y])] = getColumnNameFromId([x + update[1], y + update[2]]);
                    }
                    cell.setAttribute('data-x', x + update[1]);
                    cell.setAttribute('aria-colindex', x + update[1] + 2);
                    cell.setAttribute('data-y', y + update[2]);
                    renameInput(cell);
                }

                moved.push([update[0], entry]);
                delete worksheet.options.mergeCells[key];
            }
        }
        for (const [cellName, entry] of moved) {
            (worksheet.options.mergeCells as Record<string, MergeInfo>)[cellName] = entry;
        }

        if (references) {
            // A formula cell that a delete removed leaves the chain. Before, a change of a cell that it named threw, or
            // calculated the cell that then had its name.
            const removed = from.removed;
            // The old names of the removed cells
            const gone = new Set<string>();
            if (removed) {
                const other = removed.axis === 1 ? worksheet.headers.length : worksheet.options.data.length;
                for (let k = removed.index; k < removed.index + removed.count; k++) {
                    for (let o = 0; o < other; o++) {
                        gone.add(getColumnNameFromId(removed.axis === 1 ? [o, k] : [k, o]));
                    }
                }
                const chain = this.chain;
                // A removed cell that formulas named leaves the chain when the formulas name #REF! in its place
                if (removed.refErrors && !this.keepsTexts()) {
                    for (const name of gone) {
                        delete chain[name];
                    }
                }
                for (const name in chain) {
                    const dependents = chain[name];
                    for (const dependent of dependents) {
                        if (gone.has(dependent)) {
                            chain[name] = dependents.filter((dependent) => !gone.has(dependent));
                            break;
                        }
                    }
                }
            }

            if (this.keepsTexts()) {
                // The formula texts stay, so the chain keeps the names that they refer to. The formula cells moved.
                this.rename(affectedTokens, false);
                this.showResults(firstColumn, firstRow);
            } else {
                // Update formulas
                changed = this.updateFormulas(affectedTokens, keepsText, this.shiftOf(inserted, removed), removed?.refErrors ? removed : undefined);
            }

            // The changed cells that a formula names outside the table: an insert adds them, and its undo removes them
            const named: string[] = [];

            // The formulas of the new cells calculate again at their positions, and get their place in the chain
            if (inserted) {
                const rows = inserted.axis === 1 ? [inserted.index, inserted.index + inserted.count] : [0, worksheet.options.data.length];
                const columns = inserted.axis === 0 ? [inserted.index, inserted.index + inserted.count] : [0, worksheet.options.data[0]?.length || 0];
                for (let j = rows[0]; j < Math.min(rows[1], worksheet.options.data.length); j++) {
                    for (let i = columns[0]; i < columns[1]; i++) {
                        if (worksheet.records[j]?.[i] && isFormula(worksheet.options.data[j][i])) {
                            worksheet.cells.showValue(i, j);
                        }
                        const name = getColumnNameFromId([i, j]);
                        if (this.chain[name] && ![undefined, null, ''].includes(worksheet.options.data[j][i] as string)) {
                            named.push(name);
                        }
                    }
                }
            }

            // The undo of an insert gives no #REF!, and a delete shows the results that it changed already
            const undone = removed && !removed.refErrors;
            if (undone) {
                for (const name of Object.keys(this.chain)) {
                    const [x, y] = getIdFromColumnName(name);
                    if (gone.has(name) && !worksheet.records[y]?.[x]) {
                        named.push(name);
                    }
                }
            }
            if (this.keepsTexts()) {
                this.showDependents(named);
            } else if (!removed || undone) {
                this.showRanges(firstColumn, firstRow, undone ? { axis: removed.axis, index: removed.index, count: 0 } : inserted, named);
            }

            // Update meta data
            worksheet.meta.update(affectedTokens);
        }

        // Update the size of the grid
        worksheet.accessibility.updateGridSize();

        // The frozen rows are the first rows. This comes after the cells know their new rows, because a row that leaves
        // the table saves and closes its editor.
        const kept = errors ?? new Errors();
        kept.run(() => worksheet.rowManager.updateFreeze());

        // The tab stop of the grid can be in a deleted row or column
        worksheet.selection.updateTabStop();

        // Refresh selection
        worksheet.selection.refresh();

        // Update table with custom configuration if applicable
        worksheet.data.updateTable();
        if (!errors) {
            kept.throwFirst();
        }

        return changed;
    }

    /**
     * Set the footers, or show the footers of the options again.
     * @param data - The new footers.
     */
    setFooter(data?: (string | number)[][]) {
        const worksheet = this.worksheet;

        if (data) {
            worksheet.options.footers = data;
        }

        if (worksheet.options.footers) {
            if (!worksheet.tfoot) {
                worksheet.tfoot = document.createElement('tfoot');
                worksheet.table.appendChild(worksheet.tfoot);
            }

            let created = false;
            for (let j = 0; j < worksheet.options.footers.length; j++) {
                let tr;

                if (worksheet.tfoot.children[j]) {
                    tr = worksheet.tfoot.children[j];
                } else {
                    tr = document.createElement('tr');
                    const td = document.createElement('td');
                    tr.appendChild(td);
                    worksheet.tfoot.appendChild(tr);
                }
                for (let i = 0; i < worksheet.headers.length; i++) {
                    if (!worksheet.options.footers[j][i]) {
                        worksheet.options.footers[j][i] = '';
                    }

                    let td;

                    if (worksheet.tfoot.children[j].children[i + 1]) {
                        td = worksheet.tfoot.children[j].children[i + 1] as HTMLTableCellElement;
                    } else {
                        td = document.createElement('td');
                        tr.appendChild(td);
                        created = true;

                        // Text align
                        const colAlign = worksheet.options.columns[i].align || worksheet.options.defaultColAlign || 'center';
                        td.style.textAlign = colAlign;
                    }
                    // A footer is in no cell, so its formula runs without coordinates. The DOM converts the result to text.
                    const value = this.toText(worksheet.options.footers[j][i]);
                    if (value !== worksheet.options.footers[j][i]) {
                        worksheet.options.footers[j][i] = value;
                    }
                    td.textContent = (
                        `${value}`.substr(0, 1) === '=' && worksheet.parent.config.parseFormulas !== false ? worksheet.formulas.execute(value as string) : value
                    ) as string;

                    // Hide/Show with hideColumn()/showColumn()
                    td.style.display = worksheet.cols[i].colElement.style.display;
                }
                // A delete of columns leaves the cells of the last columns
                while (worksheet.tfoot.children[j].children.length > worksheet.headers.length + 1) {
                    worksheet.tfoot.children[j].lastElementChild!.remove();
                }
            }

            // The new cells of the frozen columns get their place
            if (created) {
                worksheet.columns.updateFrozenColumns();
            }

            // Update the size of the grid
            worksheet.accessibility.updateGridSize();
        }
    }
}
