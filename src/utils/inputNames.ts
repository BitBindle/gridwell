import { getColumnNameFromId } from './internalHelpers.js';

/**
 * The inputs of the checkbox and radio cells, with the accessible name that each one got: the name of its cell. The
 * application can give an input another name.
 */
const names = new WeakMap<Element, string>();

/** The cells that got such an input. An application can have inputs of its own in the cells of other columns. */
const inputCells = new WeakSet<HTMLTableCellElement>();

function getCellName(td: HTMLTableCellElement) {
    return getColumnNameFromId([parseInt(td.getAttribute('data-x')), parseInt(td.getAttribute('data-y'))]);
}

/** Give a new input of a checkbox or radio cell the name of the cell, for example "A1". */
export function nameInput(input: HTMLInputElement, td: HTMLTableCellElement) {
    const name = getCellName(td);
    input.setAttribute('aria-label', name);
    names.set(input, name);
    inputCells.add(td);
}

/** The input that the grid made for a checkbox or radio cell, or null. A render function can put it in another element. */
export function getInput(td: HTMLTableCellElement): HTMLInputElement | null {
    const first = td.firstElementChild;
    if (!first || names.has(first)) {
        return first as HTMLInputElement | null;
    }
    return Array.from(td.querySelectorAll('input')).find((input) => names.has(input)) ?? null;
}

/** The checkbox or radio that a cell shows: the input of the grid, or one that the application put in its place. Or null. */
export function getShownInput(td: HTMLTableCellElement): HTMLInputElement | null {
    return getInput(td) ?? td.querySelector('input');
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
    } else if (input) {
        // The name of the application can go away later
        names.set(input, getCellName(td));
    }
}

/** The copy of the input that the application made with the HTML of the cell, or null. It counts as the input of the grid now. */
function getCopiedInput(td: HTMLTableCellElement, movedName?: string): HTMLInputElement | null {
    if (!td.firstElementChild || (!movedName && !inputCells.has(td))) {
        return null;
    }
    const name = movedName ?? getCellName(td);
    const copy = td.querySelector<HTMLInputElement>(`input[type="checkbox"][aria-label="${name}"], input[type="radio"][aria-label="${name}"]`);
    if (copy) {
        names.set(copy, name);
    }
    return copy;
}

/** Whether an element in a label, or the label, gives the name of an input: with a text that shows, or with an attribute. */
function givesName(element: Element, input: HTMLInputElement): boolean {
    if (element === input || element.matches('[aria-hidden="true"], [hidden], style, script, template')) {
        return false;
    }
    const { style, value } = element as HTMLInputElement;
    if (style?.display === 'none' || style?.visibility === 'hidden') {
        return false;
    }
    return (
        ['aria-labelledby', 'aria-label', 'alt', 'title', 'placeholder'].some((name) => element.getAttribute(name)?.trim()) ||
        (element.matches('input:not([type="checkbox"], [type="radio"]), textarea') && value.trim() !== '') ||
        Array.from(element.childNodes).some((node) =>
            node instanceof Element ? givesName(node, input) : node.nodeType === Node.TEXT_NODE && node.textContent!.trim() !== ''
        )
    );
}

/** Whether a label in the cell names the input. */
function hasNamedLabel(td: HTMLTableCellElement, input: HTMLInputElement) {
    return Array.from(td.querySelectorAll('label')).some((label) => {
        // While the cell is not in the document, browsers give no labels for an input, and no input for the attribute "for"
        const isLabel = label.htmlFor && !td.isConnected ? label.htmlFor === input.id : label.control === input;
        return isLabel && givesName(label, input);
    });
}

/**
 * After the application rendered a cell: a title, a label in the cell or aria-labelledby names the input. aria-label would
 * hide the first two. An input that no longer has such a name gets the one of its cell again.
 * @param td - The cell.
 * @param movedName - The name of the first cell of a merged range, when the cell shows the input of this one.
 */
export function keepOwnName(td: HTMLTableCellElement, movedName?: string) {
    const input = getInput(td) ?? getCopiedInput(td, movedName);
    if (!input) {
        return;
    }
    if (input.title || input.hasAttribute('aria-labelledby') || hasNamedLabel(td, input)) {
        if (hasCellName(input)) {
            input.removeAttribute('aria-label');
        }
    } else if (!input.hasAttribute('aria-label') && names.has(input)) {
        input.setAttribute('aria-label', names.get(input)!);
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
