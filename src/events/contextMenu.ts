import { translate } from '../utils/dictionary.js';
import libraryBase from '../utils/libraryBase.js';
import version from '../utils/version.js';
import { getCellNameFromCoords } from '../utils/helpers.js';
import { getElementIndex, getRole } from './helpers.js';
import type { TargetEvent, Worksheet } from '../types/internal';
import { showAlert } from '../utils/dialogs.js';

function defaultContextMenu(worksheet: Worksheet, x: number, y: number, role: jspreadsheet.ContextMenuRole): jspreadsheet.ContextMenuItem[] {
    const items: jspreadsheet.ContextMenuItem[] = [];

    if (role === 'header') {
        // Insert a new column
        if (worksheet.options.allowInsertColumn !== false) {
            items.push({
                title: translate('Insert a new column before'),
                onclick() {
                    worksheet.insertColumn(1, parseInt(x), 1);
                },
            });
        }

        if (worksheet.options.allowInsertColumn !== false) {
            items.push({
                title: translate('Insert a new column after'),
                onclick() {
                    worksheet.insertColumn(1, parseInt(x), 0);
                },
            });
        }

        // Delete a column
        if (worksheet.options.allowDeleteColumn !== false) {
            items.push({
                title: translate('Delete selected columns'),
                onclick() {
                    worksheet.deleteColumn(worksheet.getSelectedColumns().length ? undefined : parseInt(x));
                },
            });
        }

        // Rename column
        if (worksheet.options.allowRenameColumn !== false) {
            items.push({
                title: translate('Rename this column'),
                onclick() {
                    worksheet.columns.rename(x);
                },
            });
        }

        // Sorting
        if (worksheet.options.columnSorting !== false) {
            // Line
            items.push({ type: 'line' });

            items.push({
                title: translate('Order ascending'),
                onclick() {
                    worksheet.orderBy(x, 0);
                },
            });
            items.push({
                title: translate('Order descending'),
                onclick() {
                    worksheet.orderBy(x, 1);
                },
            });
        }
    }

    if (role === 'row' || role === 'cell') {
        // Insert new row
        if (worksheet.options.allowInsertRow !== false) {
            items.push({
                title: translate('Insert a new row before'),
                onclick() {
                    worksheet.insertRow(1, parseInt(y), 1);
                },
            });

            items.push({
                title: translate('Insert a new row after'),
                onclick() {
                    worksheet.insertRow(1, parseInt(y));
                },
            });
        }

        if (worksheet.options.allowDeleteRow !== false) {
            items.push({
                title: translate('Delete selected rows'),
                onclick() {
                    worksheet.deleteRow(worksheet.getSelectedRows().length ? undefined : parseInt(y));
                },
            });
        }
    }

    if (role === 'cell') {
        if (worksheet.options.allowComments !== false) {
            items.push({ type: 'line' });

            const title = worksheet.records[y][x].element.getAttribute('title') || '';

            items.push({
                title: translate(title ? 'Edit comments' : 'Add comments'),
                onclick() {
                    const comment = prompt(translate('Comments'), title);
                    if (comment) {
                        worksheet.setComments(getCellNameFromCoords(x, y), comment);
                    }
                },
            });

            if (title) {
                items.push({
                    title: translate('Clear comments'),
                    onclick() {
                        worksheet.setComments(getCellNameFromCoords(x, y), '');
                    },
                });
            }
        }
    }

    // Line
    if (items.length !== 0) {
        items.push({ type: 'line' });
    }

    // Copy
    if (role === 'header' || role === 'row' || role === 'cell') {
        items.push({
            title: `${translate('Copy')}...`,
            shortcut: 'Ctrl + C',
            onclick() {
                worksheet.clipboard.copy(true);
            },
        });

        // Paste
        if (navigator?.clipboard) {
            items.push({
                title: `${translate('Paste')}...`,
                shortcut: 'Ctrl + V',
                onclick() {
                    if (worksheet.selection.range) {
                        navigator.clipboard.readText().then((text) => {
                            const area = worksheet.selection.getFilledArea();
                            if (text && area) {
                                worksheet.clipboard.paste(area[0], area[1], text);
                            }
                        });
                    }
                },
            });
        }
    }

    // Save
    // The application makes the file of the row source mode
    if (worksheet.parent.config.allowExport !== false && !worksheet.rowSource) {
        items.push({
            title: `${translate('Save as')}...`,
            shortcut: 'Ctrl + S',
            onclick() {
                worksheet.download();
            },
        });
    }

    // About
    if (worksheet.parent.config.about !== false) {
        items.push({
            title: translate('About'),
            onclick() {
                const about = worksheet.parent.config.about;
                showAlert(worksheet.parent.config, typeof about === 'string' ? about : version.print()[0]);
            },
        });
    }

    return items;
}

export function contextMenuControls(e: TargetEvent<PointerEvent>) {
    e = e || window.event;

    const current = libraryBase.jspreadsheet.current;

    if (current) {
        const spreadsheet = current.parent;

        if (current.editor.isOpen()) {
            e.preventDefault();
        } else {
            spreadsheet.contextMenu.contextmenu.close();

            const role = getRole(e.target);

            // Text from data-x and data-y, or an index. Number() converts them as a comparison does: null is 0.
            let x: string | number | null = null,
                y: string | number | null = null;

            if (role === 'cell') {
                let cellElement = e.target;
                while (cellElement.tagName !== 'TD') {
                    cellElement = cellElement.parentNode as HTMLElement;
                }

                y = cellElement.getAttribute('data-y');
                x = cellElement.getAttribute('data-x');

                // The user can select from the last cell to the first one
                const [x1, y1, x2, y2] = (current.selection.range ?? [NaN, NaN, NaN, NaN]).map(Number);
                const isInside =
                    Number(x) >= Math.min(x1, x2) && Number(x) <= Math.max(x1, x2) && Number(y) >= Math.min(y1, y2) && Number(y) <= Math.max(y1, y2);
                if (!isInside) {
                    current.selection.updateFromCoords(parseInt(x), parseInt(y), parseInt(x), parseInt(y), e);
                }
            } else if (role === 'row' || role === 'header') {
                if (role === 'row') {
                    y = e.target.getAttribute('data-y');
                } else {
                    x = e.target.getAttribute('data-x');
                }

                // A selection of whole rows that has the pressed row stays, also one of select-all or of
                // updateSelectionFromCoords. The same applies to whole columns and a header. Another selection, also a
                // cell selection with a cell of the row or column, changes as after a left press.
                const range = current.selection.range?.map(Number);
                const index = Number(role === 'row' ? y : x);
                const first = role === 'row' ? 1 : 0;
                const whole = role === 'row' ? current.selection.hasAllColumns() : current.selection.hasAllRows();
                const inside = range != null && whole && index >= Math.min(range[first], range[first + 2]) && index <= Math.max(range[first], range[first + 2]);
                // As a left press, the press makes the selection one of whole rows or columns, so that Delete and a press
                // with Shift act on the rows or columns. The anchor of the other axis goes, as after a left press.
                if (inside) {
                    if (role === 'row') {
                        current.selection.row = range[1];
                        current.selection.column = null;
                    } else {
                        current.selection.column = range[0];
                        current.selection.row = null;
                    }
                } else {
                    // A null index selects the whole row or column
                    const column = x == null ? null : parseInt(x);
                    const row = y == null ? null : parseInt(y);
                    current.selection.row = row;
                    current.selection.column = column;
                    current.selection.updateFromCoords(column, row, column, row, e);
                }
            } else if (role === 'nested') {
                // The indexes of the columns under the nested header
                const columns = e.target
                    .getAttribute('data-column')!
                    .split(',')
                    .map((column) => parseInt(column));

                x = getElementIndex(e.target) - 1;
                y = getElementIndex(e.target.parentElement!);

                if (
                    !current.selection.range ||
                    columns[0] !== parseInt(current.selection.range[0]) ||
                    columns[columns.length - 1] !== parseInt(current.selection.range[2]) ||
                    current.selection.range[1] != null ||
                    current.selection.range[3] != null
                ) {
                    current.selection.updateFromCoords(columns[0], null, columns[columns.length - 1], null, e);
                }
            } else if (role === 'select-all') {
                current.selection.selectAll();
            } else if (role === 'tabs') {
                x = getElementIndex(e.target);
            } else if (role === 'footer') {
                x = getElementIndex(e.target) - 1;
                y = getElementIndex(e.target.parentElement!);
            }

            // Table found
            let items = defaultContextMenu(current, parseInt(x), parseInt(y), role);

            if (typeof spreadsheet.config.contextMenu === 'function') {
                const result = spreadsheet.config.contextMenu(current, x, y, e, items, role, x, y);

                if (result) {
                    items = result;
                } else if (result === false) {
                    return;
                }
            }

            if (typeof spreadsheet.plugins === 'object') {
                for (const plugin of Object.values(spreadsheet.plugins)) {
                    if (typeof plugin.contextMenu === 'function') {
                        const result = plugin.contextMenu(
                            current,
                            x !== null ? parseInt(x) : null,
                            y !== null ? parseInt(y) : null,
                            e,
                            items,
                            role,
                            x !== null ? parseInt(x) : null,
                            y !== null ? parseInt(y) : null
                        );

                        if (result) {
                            items = result;
                        }
                    }
                }
            }

            // The id is depending on header and body
            spreadsheet.contextMenu.contextmenu.open(e, items);
            // Avoid the real one
            e.preventDefault();
        }
    }
}
