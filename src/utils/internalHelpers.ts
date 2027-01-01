import { getColumnName } from './helpers.js';

/**
 * Make a copy of the array with the items of arr inserted at idx. The callers insert into the array or at its end.
 * @param o - The array.
 * @param idx - The position.
 * @param arr - The items to insert.
 */
export function injectArray<T>(o: T[], idx: number, arr: T[]): T[] {
    return o.slice(0, idx).concat(arr, o.slice(idx));
}

/**
 * Get the coordinates of a cell name, for example [1, 2] for "B3". When the name does not start with letters, it returns
 * the name, as before.
 * @param id - The cell name.
 */
export function getIdFromColumnName(id: string): number[] {
    // The usual name without a regular expression, because the formulas of a large range read many names
    let i = 0;
    let column = 0;
    let row = 0;
    for (let c; (c = id.charCodeAt?.(i)) >= 65 && c <= 90; i++) {
        column = column * 26 + c - 64;
    }
    if (column) {
        for (let c; (c = id.charCodeAt(i)) >= 48 && c <= 57; i++) {
            row = row * 10 + c - 48;
        }
        if (row && i === id.length) {
            return [column - 1, row - 1];
        }
    }

    // Get the letters
    const t = /^[a-zA-Z]+/.exec(id);

    if (!t) {
        // The callers give cell names, which start with letters
        return id as unknown as number[];
    }

    // Base 26 calculation. The letters give 1 or more, so the code starts on zero.
    let code = 0;
    for (let i = 0; i < t[0].length; i++) {
        code += parseInt(t[0].charCodeAt(i) - 64) * Math.pow(26, t[0].length - 1 - i);
    }
    code--;

    // Number
    // parseInt converts the match to its text, or null to NaN
    let number = parseInt(/[0-9]+$/.exec(id) as unknown as string | null);
    if (number > 0) {
        number--;
    }

    return [code, number];
}

/** Whether a text is the name of a cell, for example "B3". getIdFromColumnName gives wrong coordinates for other texts. */
export function isCellName(name: string): boolean {
    return /^[A-Z]+[1-9][0-9]*$/.test(name);
}

/**
 * Convert the coordinates of a cell to its name
 * @param cellId - The coordinates, for example [1, 2].
 * @returns The cell name, for example "B3".
 */
export function getColumnNameFromId(cellId: (string | number)[]): string {
    return getColumnName(parseInt(cellId[0])) + (parseInt(cellId[1]) + 1);
}

/**
 * The new position of a row or column after a move of one row or column.
 * @param position - The old position.
 * @param from - The row or column that moved.
 * @param to - Its new position.
 */
export function movedIndex(position: number, from: number, to: number) {
    if (position === from) {
        return to;
    }
    if (from < to && position > from && position <= to) {
        return position - 1;
    }
    if (from > to && position >= to && position < from) {
        return position + 1;
    }
    return position;
}

/**
 * A row or column number, or a number of rows or columns, that an application gave. An application can give a text,
 * for example the value of data-y.
 * @returns The number without its fraction, NaN when a value is given but is not a number, or undefined when no value is given.
 */
export function toNumber(value: unknown): number | undefined {
    if (value == null) {
        return undefined;
    }
    if (typeof value === 'number') {
        return Math.trunc(value);
    }
    if (typeof value === 'string' && value.trim() !== '') {
        return Math.trunc(Number(value));
    }
    return NaN;
}

/**
 * Find rows or columns next to each other again, after a handler that can move, insert and delete some.
 * @param lines - The rows or columns.
 * @param all - The rows or columns of the table now.
 * @param getPosition - Gives the position that a row or column has, or had before it was deleted.
 * @returns The first position and the number of the ones to change: the first one that is left and the ones next to it.
 */
export function findLeft<T>(lines: T[], all: T[], getPosition: (line: T) => number): [first: number, count: number] {
    const places = lines.filter((line) => all[getPosition(line)] === line).map(getPosition);
    if (!places.length) {
        return [0, 0];
    }
    const left = new Set(places);
    let [first] = places;
    while (left.has(first - 1)) {
        first--;
    }
    let count = 1;
    while (left.has(first + count)) {
        count++;
    }
    return [first, count];
}
