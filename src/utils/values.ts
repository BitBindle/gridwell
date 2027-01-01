import type { Worksheet } from '../types/internal';
import type { Mask } from './mask.js';

// Whether a value is a formula, and the mask of a column. worksheet.cells uses them for the value that a cell shows, and
// the editor for the value that it edits.

/**
 * The value is a formula
 */
export function isFormula(value: unknown) {
    const v = `${value}`[0];
    return v === '=' || v === '#' ? true : false;
}

/**
 * Write the cell names of a formula in upper case, as the grid reads them: "=a1+Sum($b$2:b3)" becomes "=A1+Sum($B$2:B3)". Texts
 * in quotes, the names of functions and of other worksheets with their cells, and longer names, such as rate1, stay.
 */
export function upperCaseNames(formula: string) {
    return formula.replace(
        /("(?:[^"]|"")*(?:"|$)|(?:'(?:[^']|'')*'|(?<![\p{L}\p{M}\p{N}_.])[\p{L}\p{M}\p{N}_.]+)!(?:\$?[a-z]+\$?[0-9]+(?::\$?[a-z]+\$?[0-9]+)?)?|'(?:[^']|'')*')|(?<![\p{L}\p{M}\p{N}_.!$])\$?[a-z]{1,3}\$?0*[1-9][0-9]*(?![\p{L}\p{M}\p{N}_.!$]|\s*\()/giu,
        (match, kept?: string) => kept ?? match.toUpperCase()
    );
}

/**
 * The mask of a column: its mask or format, or its locale with the options of Intl.NumberFormat, and its decimal
 * separator.
 * @param o - The column.
 * @returns The mask, or null when the column has none.
 */
export function getMask(o: Worksheet['options']['columns'][number]): Mask | null {
    if (o.format || o.mask || o.locale) {
        const opt: Mask = {};
        if (o.mask) {
            opt.mask = o.mask;
        } else if (o.format) {
            opt.mask = o.format;
        } else {
            opt.locale = o.locale;
            // A column with a locale is a numeric column, whose options are those of Intl.NumberFormat
            opt.options = o.options as Intl.NumberFormatOptions | undefined;
        }

        if (o.decimal) {
            opt.decimal = o.decimal;
        }
        return opt;
    }

    return null;
}

/** Whether a value checks a checkbox or a radio. */
export function isChecked(value: unknown) {
    // eslint-disable-next-line eqeqeq -- 1, true and the texts "1", "true" and "TRUE" do
    return value == 1 || value == true || value == 'true' || value == 'TRUE';
}
