import { getColumnNameFromId } from './internalHelpers.js';

/**
 * The inputs of the checkbox and radio cells, with the accessible name that each one got: the name of its cell. The
 * application can give an input another name.
 */
const names = new WeakMap<Element, string>();

/** Give a new input of a checkbox or radio cell the name of the cell, for example "A1". */
export function nameInput(input: HTMLInputElement, td: HTMLTableCellElement) {
    const name = getColumnNameFromId([parseInt(td.getAttribute('data-x')), parseInt(td.getAttribute('data-y'))]);
    input.setAttribute('aria-label', name);
    names.set(input, name);
}

/** The input that the grid made for a checkbox or radio cell, or null. A render function can put it in another element. */
export function getInput(td: HTMLTableCellElement): HTMLInputElement | null {
    const first = td.firstElementChild;
    if (!first || names.has(first)) {
        return first as HTMLInputElement | null;
    }
    return Array.from(td.querySelectorAll('input')).find((input) => names.has(input)) ?? null;
}

/** Whether an input still has the name of a cell, and not one of the application. */
function hasCellName(input: HTMLInputElement) {
    return input.getAttribute('aria-label') === names.get(input);
}

/** After a cell moved: its input gets the name of the cell again. */
export function renameInput(td: HTMLTableCellElement) {
    const input = getInput(td);
    if (input && hasCellName(input)) {
        nameInput(input, td);
    }
}

/**
 * After the application rendered a cell: a title, a label in the cell or aria-labelledby names the input. aria-label would
 * hide the first two.
 */
export function keepOwnName(td: HTMLTableCellElement) {
    const input = getInput(td);
    if (input && hasCellName(input) && (input.title || input.hasAttribute('aria-labelledby') || td.querySelector('label'))) {
        input.removeAttribute('aria-label');
    }
}

/** The HTML of a cell, without the name that the grid gave its input. It is not a part of the value. */
export function getCellHtml(td: HTMLTableCellElement) {
    const input = getInput(td);
    if (!input || !hasCellName(input)) {
        return td.innerHTML;
    }
    if (td.firstChild === input) {
        // Faster than a copy for the cells that no render function changed
        return td.innerHTML.replace(` aria-label="${names.get(input)}"`, '');
    }
    const copy = td.cloneNode(true) as HTMLTableCellElement;
    const index = Array.from(td.querySelectorAll('input')).indexOf(input);
    copy.querySelectorAll('input')[index].removeAttribute('aria-label');
    return copy.innerHTML;
}
