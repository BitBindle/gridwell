import libraryBase from '../utils/libraryBase.js';
import { getEdit, getElement, startsEdit, type Edit } from './helpers.js';
import type { TargetEvent } from '../types/internal';

/** The edit at the start of each key. */
const edits = new WeakMap<Event, Edit | null>();

/** Keep the open editor before the key reaches it, because an editor with its own keys, such as a calendar, can close first. */
export function keyDownStart(event: Event) {
    edits.set(event, getEdit());
}

export function keyDownControls(e: TargetEvent<KeyboardEvent>) {
    // Keys on the worksheet tabs, on the button to add a worksheet, on the toolbar and on the context menu do not go to the
    // grid
    const keyPath = typeof e.composedPath === 'function' ? e.composedPath() : [];
    // The first node of the path can be a node without closest, such as the document. The code checks for closest.
    const keyTarget = (keyPath.length ? keyPath[0] : e.target) as HTMLElement;
    if (
        keyTarget &&
        typeof keyTarget.closest === 'function' &&
        keyTarget.closest('.jss_spreadsheet > .jtabs-headers-container, .jss_spreadsheet > .jss_toolbar, .jss_spreadsheet > .jss_contextmenu')
    ) {
        return;
    }

    const current = libraryBase.jspreadsheet.current;

    if (current) {
        // Keys on an element outside the spreadsheet, for example an input or a button next to the grid that has the focus
        // after Tab, also in an open shadow root, do not go to the grid. Keys with the focus on the body, where it falls when
        // the focused element is removed, still go to the grid, and so do keys on an element that the key removed, such as
        // a dropdown editor that Tab closed. An editor can have controls outside the spreadsheet, such as a jss_object
        // control, so this applies only when no editor is open.
        if (!current.editor.isOpen()) {
            if (
                keyTarget &&
                typeof keyTarget.closest === 'function' &&
                keyTarget.isConnected &&
                keyTarget !== document.body &&
                keyTarget !== document.documentElement &&
                !getElement(keyTarget)[0]
            ) {
                return;
            }
            // With ignoreObjectKeys, the keys on a jss_object control inside the grid, for example a chart that the
            // application puts over the cells, also stay out of the grid
            if (current.parent.config.ignoreObjectKeys === true && keyTarget && typeof keyTarget.closest === 'function' && keyTarget.closest('.jss_object')) {
                return;
            }
        }

        // The key is for the editor that it closed. An editor that a handler opened gets no line break from Enter and keeps
        // the focus at Tab.
        const before = edits.get(e as unknown as Event) ?? null;
        if (!startsEdit(before) && current.editor.isOpen()) {
            current.keyboard.editorKeys(e);
        }
        if (startsEdit(before)) {
            e.preventDefault();
            return;
        }

        if (!current.editor.isOpen() && current.selection.range) {
            current.keyboard.gridKeys(e);
        } else {
            if (e.target.classList.contains('jss_search')) {
                if (libraryBase.jspreadsheet.timeControl) {
                    clearTimeout(libraryBase.jspreadsheet.timeControl);
                }

                // The active worksheet when the timer runs
                libraryBase.jspreadsheet.timeControl = setTimeout(() => {
                    libraryBase.jspreadsheet.current!.search((e.target as HTMLInputElement).value);
                }, 200);
            }
        }
    }
}
