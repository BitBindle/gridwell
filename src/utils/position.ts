/** The side of an element where its popup opens, and the room on that side. */
export interface PopupSide {
    /** The popup opens over the element. */
    above: boolean;
    /** The height in pixels that the popup has on that side. */
    room: number;
}

/**
 * Tell on which side of an element its popup opens: under it, or over it when the popup does not fit under it and there
 * is more room over it. The room ends at the edges of the window and, for a popup without a fixed position, at the edges
 * of the ancestors that clip it, such as a container that scrolls.
 * @param anchor - The element that the popup opens from.
 * @param popup - The popup, an element with an absolute or a fixed position.
 * @param fixed - The popup has a fixed position, so that no ancestor clips it.
 * @param height - The height of the popup, when it is not the height of its element.
 */
export function getPopupSide(anchor: HTMLElement, popup: HTMLElement, fixed: boolean, height = popup.getBoundingClientRect().height): PopupSide {
    const rect = anchor.getBoundingClientRect();
    let top = 0;
    let bottom = window.innerHeight;

    if (!fixed) {
        // An ancestor clips the popup when it holds the containing block of the popup: the first ancestor with a position
        let holdsContainingBlock = false;
        for (let element = popup.parentElement; element && element !== document.body; element = element.parentElement) {
            const style = getComputedStyle(element);
            if (!holdsContainingBlock && style.position !== 'static') {
                holdsContainingBlock = true;
            }
            if (holdsContainingBlock && style.overflowY !== 'visible') {
                const bounds = element.getBoundingClientRect();
                top = Math.max(top, bounds.top);
                bottom = Math.min(bottom, bounds.bottom);
            }
        }
    }

    const below = bottom - rect.bottom;
    const over = rect.top - top;
    const above = height > below && over > below;
    return { above, room: Math.max(0, above ? over : below) };
}

/**
 * Whether an element has a layout. An element in a hidden container, for example in another tab, has no size and no scroll
 * position. The content of a closed details element does not show, but has a layout. True without checkVisibility, for
 * example in jsdom.
 */
export function isRendered(element: HTMLElement) {
    return typeof element.checkVisibility !== 'function' || element.checkVisibility() || element.getClientRects().length > 0;
}

/** The width of the left part of a cell that Columns.clip hides, in grid pixels, or 0 when the whole cell shows. */
export function clippedWidth(cell: HTMLElement) {
    // The application can copy the style of a clipped cell to another cell
    return cell.classList.contains('jss_clipped') ? parseFloat(cell.style.getPropertyValue('--jss-clipped')) || 0 : 0;
}

/** The elements without text of their own, whose inside does not change when the text before them moves. */
const replaced = new Set(['IMG', 'INPUT', 'BUTTON', 'SELECT', 'TEXTAREA', 'CANVAS', 'VIDEO', 'SVG']);

/** Whether an element in a clipped cell, or the cell, has only lines that can move to the right without another break. */
function isOneLine(element: Element) {
    const name = element.tagName.toUpperCase();
    if (element.parentElement?.closest('svg, select') || replaced.has(name)) {
        return true;
    }
    const { display, whiteSpace } = getComputedStyle(element);
    return name !== 'BR' && whiteSpace === 'nowrap' && ['inline', 'block', 'list-item', 'table-cell', 'none'].includes(display);
}

/**
 * Mark a clipped cell with content that cannot move into the part that shows, after a change of its content or its style: a
 * text that wraps or has several lines, or a layout such as a flex box. Such content keeps its place in the cell, because
 * the height of the row would change with the scroll.
 */
export function markClippedLines(cell: HTMLElement) {
    // The end of the edit marks the cell, and Columns.observeRows marks a cell that comes into the document
    if (cell.isConnected && cell.classList.contains('jss_clipped') && !cell.classList.contains('jss_editing')) {
        cell.classList.toggle('jss_clipped_lines', ![cell, ...cell.querySelectorAll('*')].every(isOneLine));
    }
}

/** The cell of getStyleText, which gets one style after the other. */
let styled: HTMLElement | null = null;

/** Whether a property of a cell is the place that the grid gives a frozen cell after a scroll. */
export function isPlace(cell: HTMLElement, property: string) {
    return (property === 'left' || property === '--jss-clipped') && cell.classList.contains('jss_freezed');
}

/** The style text of a cell, without the place of a frozen cell after a scroll, which belongs to the grid. */
export function getStyleText(cell: HTMLElement) {
    // A hook of the application can remove the style attribute of a cell
    const text = cell.getAttribute('style') || '';
    if (!text || !cell.classList.contains('jss_freezed')) {
        return text;
    }
    styled ??= document.createElement('td');
    styled.setAttribute('style', text);
    styled.style.left = '';
    styled.style.removeProperty('--jss-clipped');
    return styled.getAttribute('style') || '';
}

/** Replace the style text of a cell. A frozen cell keeps its place. */
export function setStyleText(cell: HTMLElement, text: string) {
    const { left } = cell.style;
    const clipped = cell.style.getPropertyValue('--jss-clipped');
    cell.setAttribute('style', text);
    if (cell.classList.contains('jss_freezed')) {
        cell.style.left = left;
        if (clipped) {
            cell.style.setProperty('--jss-clipped', clipped);
            markClippedLines(cell);
        }
    }
}
