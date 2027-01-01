import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

describe('Use the columns method', () => {
    it('insertColumn and column is inserted in the position 0', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        [9, 9, 9, 9, 9, 9],
                        [9, 9, 9, 9, 9, 9],
                    ],
                },
            ],
        });

        const table = root.querySelector('tbody')!;
        const rows = table.children;

        expect(rows[0].children[1].innerHTML).to.include(9);

        // Insert [3, 3] column in the first column
        instance[0].insertColumn([3, 3], 0, 1);

        expect(rows[0].children[1].innerHTML).to.include(3);

        // Insert [2, 2] column in the first column
        instance[0].insertColumn([2, 2], 0, 1);

        expect(rows[0].children[1].innerHTML).to.include(2);
    });

    it('insertColumn and column is inserted in the position 1', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        [9, 9, 9, 9, 9, 9],
                        [9, 9, 9, 9, 9, 9],
                    ],
                },
            ],
        });

        const table = root.querySelector('tbody')!;
        const rows = table.children;

        expect(rows[0].children[2].innerHTML).to.include(9);

        // Insert [3, 3] column in the second column
        instance[0].insertColumn([3, 3], 0);

        expect(rows[0].children[1].innerHTML).to.include(9);
        expect(rows[0].children[2].innerHTML).to.include(3);

        // Insert [2, 2] column in the second column
        instance[0].insertColumn([2, 2], 0);

        expect(rows[0].children[1].innerHTML).to.include(9);
        expect(rows[0].children[2].innerHTML).to.include(2);
    });

    it('deleteColumn and column is removed in the given index', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        [3, 6, 9, 9, 9, 9],
                        [3, 6, 9, 9, 9, 9],
                    ],
                },
            ],
        });

        const table = root.querySelector('tbody')!;
        const rows = table.children;

        expect(rows[0].children[1].innerHTML).to.include(3);
        expect(rows[0].children[2].innerHTML).to.include(6);
        expect(rows[0].children[3].innerHTML).to.include(9);

        // Delete first column
        instance[0].deleteColumn(0);

        expect(rows[0].children[1].innerHTML).to.include(6);
        expect(rows[0].children[2].innerHTML).to.include(9);
        expect(rows[0].children[3].innerHTML).to.include(9);

        // Delete first column
        instance[0].deleteColumn(0);

        expect(rows[0].children[1].innerHTML).to.include(9);
        expect(rows[0].children[2].innerHTML).to.include(9);
        expect(rows[0].children[3].innerHTML).to.include(9);
    });

    it('deleteColumn and multiple column are removed starting from the given index', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        [3, 6, 9, 12, 15, 18],
                        [3, 6, 9, 12, 15, 18],
                    ],
                },
            ],
        });

        const table = root.querySelector('tbody')!;
        const rows = table.children;

        expect(rows[0].children[1].innerHTML).to.include(3);
        expect(rows[0].children[2].innerHTML).to.include(6);
        expect(rows[0].children[3].innerHTML).to.include(9);

        // Delete first two columns
        instance[0].deleteColumn(0, 2);

        expect(rows[0].children[1].innerHTML).to.include(9);
        expect(rows[0].children[2].innerHTML).to.include(12);
        expect(rows[0].children[3].innerHTML).to.include(15);

        // Delete first two columns
        instance[0].deleteColumn(0, 2);

        expect(rows[0].children[1].innerHTML).to.include(15);
        expect(rows[0].children[2].innerHTML).to.include(18);
    });

    it('hideColumn and showColumn', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        [3, 6, 9, 12, 15, 18],
                        [3, 6, 9, 12, 15, 18],
                    ],
                },
            ],
        });

        const table = root.querySelector('thead')!;
        const headers = table.children[0].children;

        expect(headers[1].innerHTML).to.include('A');
        expect(window.getComputedStyle(headers[1]).display).not.to.include('none');

        // Hides the first column 'A'
        instance[0].hideColumn(0);

        expect(headers[1].innerHTML).to.include('A');
        expect(window.getComputedStyle(headers[1]).display).to.include('none');
        expect(headers[2].innerHTML).to.include('B');
        expect(window.getComputedStyle(headers[2]).display).not.to.include('none');

        // Shows the column that was hidden
        instance[0].showColumn(0);

        expect(headers[1].innerHTML).to.include('A');
        expect(window.getComputedStyle(headers[1]).display).not.to.include('none');
        expect(headers[2].innerHTML).to.include('B');
        expect(window.getComputedStyle(headers[2]).display).not.to.include('none');
    });

    it('insertColumn history', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        [9, 9, 9, 9, 9, 9],
                        [9, 9, 9, 9, 9, 9],
                    ],
                },
            ],
        });

        const table = root.querySelector('tbody')!;
        const rows = table.children;

        expect(rows[0].children[1].innerHTML).to.include(9);

        // Insert [3, 3] column in the first column
        instance[0].insertColumn([3, 3], 0, 1);

        expect(rows[0].children[1].innerHTML).to.include(3);

        instance[0].undo();

        expect(rows[0].children[1].innerHTML).to.include(9);

        instance[0].redo();

        expect(rows[0].children[1].innerHTML).to.include(3);
    });

    it('deleteColumn history', () => {
        const instance = jspreadsheet(root, {
            tabs: true,
            worksheets: [
                {
                    minDimensions: [7, 7],
                    data: [
                        [1, 2, 3, 4],
                        [5, 6, 7, 8],
                    ],
                },
            ],
        });

        const table = root.querySelector('tbody')!;
        const rows = table.children;

        expect(rows[0].children[1].innerHTML).to.include(1);
        expect(rows[0].children[2].innerHTML).to.include(2);
        expect(rows[0].children[3].innerHTML).to.include(3);

        // Delete first column
        instance[0].deleteColumn(0);

        expect(rows[0].children[1].innerHTML).to.include(2);
        expect(rows[0].children[2].innerHTML).to.include(3);
        expect(rows[0].children[3].innerHTML).to.include(4);

        // @ts-expect-error -- the test passes an argument that undo does not take
        instance[0].undo(0);

        expect(rows[0].children[1].innerHTML).to.include(1);
        expect(rows[0].children[2].innerHTML).to.include(2);
        expect(rows[0].children[3].innerHTML).to.include(3);

        // @ts-expect-error -- the test passes an argument that redo does not take
        instance[0].redo(0);

        expect(rows[0].children[1].innerHTML).to.include(2);
        expect(rows[0].children[2].innerHTML).to.include(3);
        expect(rows[0].children[3].innerHTML).to.include(4);
    });

    it('hideColumn keeps a merged range visible when it covers a column that is not hidden', () => {
        const instance = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['Item', '', 'x', ''],
                        ['', '', '', ''],
                        ['', '', 'y', ''],
                    ],
                    mergeCells: { A1: [2, 1], C3: [2, 1] },
                },
            ],
        });

        const worksheet = instance[0];

        worksheet.hideColumn(1);
        worksheet.hideColumn(2);

        expect(worksheet.records[0][0].element.style.display).to.equal('');
        expect(worksheet.records[2][2].element.style.display).to.equal('');
        expect(worksheet.records[1][1].element.style.display).to.equal('none');
        expect(worksheet.records[1][2].element.style.display).to.equal('none');

        // The visible first cell spans only the columns that are not hidden, so the next cells keep their columns
        expect(worksheet.records[0][0].element.getAttribute('colspan')).to.equal('1');
        expect(worksheet.records[2][2].element.getAttribute('colspan')).to.equal('1');

        worksheet.showColumn([1, 2]);

        expect(worksheet.records[0][0].element.getAttribute('colspan')).to.equal('2');
        expect(worksheet.records[2][2].element.getAttribute('colspan')).to.equal('2');
    });

    it('hideColumn hides a merged range when each column that it covers is hidden', () => {
        const instance = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['Item', '', 'x'],
                        ['', '', ''],
                    ],
                    mergeCells: { A1: [2, 1] },
                },
            ],
        });

        const worksheet = instance[0];

        worksheet.hideColumn([0, 1]);

        expect(worksheet.records[0][0].element.style.display).to.equal('none');
    });

    it('setMerge gives the first cell only the columns that are not hidden', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ minDimensions: [4, 2] }],
        });

        const worksheet = instance[0];

        worksheet.hideColumn(1);
        worksheet.setMerge('A1', 3, 1);

        expect(worksheet.records[0][0].element.style.display).to.equal('');
        expect(worksheet.records[0][0].element.getAttribute('colspan')).to.equal('2');

        worksheet.showColumn(1);

        expect(worksheet.records[0][0].element.getAttribute('colspan')).to.equal('3');
    });

    it('keeps a merged range visible when one of its columns has the type hidden', () => {
        const instance = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['Item', 'b', 'c']],
                    columns: [{ type: 'hidden' }, {}, {}],
                    mergeCells: { A1: [2, 1] },
                },
            ],
        });

        const worksheet = instance[0];

        expect(worksheet.records[0][0].element.style.display).to.equal('');
        expect(worksheet.records[0][0].element.getAttribute('colspan')).to.equal('1');
    });

    it('removeMerge keeps the cells of a hidden column hidden', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ data: [['Item', '', 'x', 'y']], mergeCells: { A1: [2, 1] } }],
        });

        const worksheet = instance[0];

        worksheet.hideColumn(0);
        worksheet.removeMerge('A1');

        expect(worksheet.records[0][0].element.style.display).to.equal('none');
        expect(worksheet.records[0][1].element.style.display).to.equal('');

        worksheet.setMerge('A1', 2, 1);
        worksheet.hideColumn(1);
        worksheet.showColumn(0);
        worksheet.removeMerge('A1');

        expect(worksheet.records[0][0].element.style.display).to.equal('');
        expect(worksheet.records[0][1].element.style.display).to.equal('none');
    });

    it('selects each column of a merged range when one of its columns is hidden', () => {
        const instance = jspreadsheet(root, {
            worksheets: [{ minDimensions: [4, 2], mergeCells: { A1: [3, 1] } }],
        });

        const worksheet = instance[0];

        worksheet.hideColumn(1);
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);

        expect(worksheet.headers.map((header) => header.classList.contains('selected'))).to.eql([true, false, true, false]);

        worksheet.resetSelection();

        expect(worksheet.headers.map((header) => header.classList.contains('selected'))).to.eql([false, false, false, false]);
    });

    describe('A merged range whose first column has the type hidden', () => {
        const source = [
            { id: '1', name: 'One' },
            { id: '2', name: 'Two' },
        ];

        it('shows and edits the first cell with the options of the first visible column', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '', 'x']],
                        columns: [{ type: 'hidden' }, { type: 'dropdown', source }, { type: 'text' }],
                        mergeCells: { A1: [2, 1] },
                    },
                ],
            })[0];

            const cell = worksheet.records[0][0].element;
            expect(cell.style.display).to.equal('');
            expect(cell.classList.contains('jss_dropdown')).to.equal(true);
            expect(cell.textContent).to.equal('One');

            worksheet.openEditor(cell);
            expect(cell.querySelector('.jdropdown')).to.not.equal(null);
            worksheet.closeEditor(cell, false);

            worksheet.setValueFromCoords(0, 0, '2');
            expect(cell.textContent).to.equal('Two');
            expect(worksheet.options.data[0][0]).to.equal('2');
        });

        it('saves the text of the editor to the first cell', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['a', '']],
                        columns: [{ type: 'hidden' }, { type: 'text' }],
                        mergeCells: { A1: [2, 1] },
                    },
                ],
            })[0];

            const cell = worksheet.records[0][0].element;
            worksheet.openEditor(cell);
            (cell.children[0] as HTMLInputElement).value = 'b';
            worksheet.closeEditor(cell, true);

            expect(worksheet.options.data[0][0]).to.equal('b');
            expect(cell.textContent).to.equal('b');
        });

        it('renders the first cell again when setMerge, hideColumn, showColumn and removeMerge change the first visible column', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '', 'x']],
                        columns: [{ type: 'hidden' }, { type: 'dropdown', source }, { type: 'text' }],
                    },
                ],
            })[0];

            const cell = worksheet.records[0][0].element;

            worksheet.setMerge('A1', 3, 1);
            expect(cell.textContent).to.equal('One');

            worksheet.hideColumn(1);
            expect(cell.textContent).to.equal('1');
            expect(cell.classList.contains('jss_dropdown')).to.equal(false);

            worksheet.showColumn(1);
            expect(cell.textContent).to.equal('One');

            worksheet.removeMerge('A1');
            expect(cell.style.display).to.equal('none');
            expect(cell.textContent).to.equal('1');
            expect(cell.classList.contains('jss_dropdown')).to.equal(false);
        });

        it('keeps the readOnly state and the style of the first cell when hideColumn and showColumn change the first visible column', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '', 'x', 'y']],
                        columns: [{ type: 'hidden' }, { type: 'text' }, { type: 'text' }, { type: 'text' }],
                        mergeCells: { A1: [3, 1] },
                        style: { A1: 'text-align: left; white-space: nowrap;' },
                    },
                ],
            })[0];

            worksheet.setReadOnly('A1', true);

            worksheet.hideColumn(1);
            expect(worksheet.isReadOnly('A1')).to.equal(true);
            expect(worksheet.records[0][0].element.style.textAlign.trim()).to.equal('left');
            expect(worksheet.records[0][0].element.style.whiteSpace.trim()).to.equal('nowrap');

            worksheet.showColumn(1);
            expect(worksheet.isReadOnly('A1')).to.equal(true);
            expect(worksheet.records[0][0].element.style.textAlign.trim()).to.equal('left');
        });

        it('keeps the value of the hidden column when the first visible column is a checkbox column', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['id-7', '', 'x']],
                        columns: [{ type: 'hidden' }, { type: 'checkbox' }, { type: 'text' }],
                        mergeCells: { A1: [2, 1] },
                    },
                ],
            })[0];

            expect(worksheet.getValueFromCoords(0, 0)).to.equal('id-7');
            expect(worksheet.records[0][0].element.querySelector('input')).to.equal(null);
        });

        it('adds a new line with Alt+Enter when the first visible column has wordWrap', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['a', '', 'x']],
                        columns: [{ type: 'hidden' }, { type: 'text', wordWrap: true }, { type: 'text' }],
                        mergeCells: { A1: [2, 1] },
                    },
                ],
            })[0];

            const cell = worksheet.records[0][0].element;
            worksheet.updateSelectionFromCoords(0, 0, 0, 0);
            worksheet.openEditor(cell);
            const editor = cell.children[0] as HTMLTextAreaElement;
            editor.selectionStart = editor.selectionEnd = editor.value.length;
            editor.dispatchEvent(new window.KeyboardEvent('keydown', { bubbles: true, key: 'Enter', keyCode: 13, which: 13, altKey: true }));

            expect(worksheet.editor.cell).to.not.equal(null);
            expect(editor.value).to.equal('a\n');
            worksheet.closeEditor(cell, false);
        });

        it('uses the readOnly and align options of the first visible column when setMerge, hideColumn and showColumn change that column', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['v', '', '']],
                        columns: [{ type: 'hidden' }, { type: 'text', readOnly: true, align: 'left' }, { type: 'text', align: 'right' }],
                    },
                ],
            })[0];

            const cell = worksheet.records[0][0].element;

            worksheet.setMerge('A1', 3, 1);
            expect(worksheet.isReadOnly('A1')).to.equal(true);
            expect(cell.style.textAlign).to.equal('left');

            worksheet.hideColumn(1);
            expect(worksheet.isReadOnly('A1')).to.equal(false);
            expect(cell.style.textAlign).to.equal('right');

            worksheet.showColumn(1);
            expect(worksheet.isReadOnly('A1')).to.equal(true);
            expect(cell.style.textAlign).to.equal('left');
        });

        it('uses the options of the first visible column when deleteColumn and insertColumn move the range before hideColumn', () => {
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['a', 'v', '', '']],
                        columns: [{ type: 'text' }, { type: 'hidden' }, { type: 'text', readOnly: true, align: 'left' }, { type: 'text', align: 'right' }],
                        mergeCells: { B1: [3, 1] },
                    },
                ],
            })[0];

            worksheet.deleteColumn(0);
            worksheet.hideColumn(1);
            expect(worksheet.isReadOnly('A1')).to.equal(false);
            expect(worksheet.records[0][0].element.style.textAlign).to.equal('right');

            worksheet.showColumn(1);
            expect(worksheet.isReadOnly('A1')).to.equal(true);
            expect(worksheet.records[0][0].element.style.textAlign).to.equal('left');

            worksheet.insertColumn(1, 0, true);
            worksheet.hideColumn(2);
            expect(worksheet.isReadOnly('B1')).to.equal(false);
            expect(worksheet.records[0][1].element.style.textAlign).to.equal('right');
        });

        it('sends oncreatecell once for the first cell and keeps the changes of the handler', () => {
            const cells: HTMLTableCellElement[] = [];
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [['1', '', 'x']],
                        columns: [{ type: 'hidden' }, { type: 'text' }, { type: 'text' }],
                        mergeCells: { A1: [2, 1] },
                    },
                ],
                oncreatecell: (worksheet, td, x, y) => {
                    if (x === 0 && y === 0) {
                        cells.push(td);
                        const badge = document.createElement('span');
                        badge.className = 'badge';
                        td.appendChild(badge);
                    }
                },
            })[0];

            expect(cells.length).to.equal(1);
            expect(worksheet.records[0][0].element.querySelector('.badge')).to.not.equal(null);
        });
    });
});

describe('Insert columns', () => {
    it('gives onbeforeinsertcolumn the column that insertColumn inserts without arguments', () => {
        let columns: Parameters<NonNullable<Jspreadsheet.SpreadsheetOptions['onbeforeinsertcolumn']>>[1] | undefined;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b']] }],
            onbeforeinsertcolumn(instance, list) {
                columns = list;
            },
        })[0];

        worksheet.insertColumn();

        expect(columns!.length).to.eql(1);
        expect(columns![0].column).to.eql(2);
        expect(worksheet.getData()).to.eql([['a', 'b', '']]);
    });
});

describe('Drag a column header', () => {
    // The spreadsheet adds its event handlers after a promise
    const load = (options: Jspreadsheet.SpreadsheetOptions) =>
        new Promise<Worksheet>((resolve) => {
            const instance = jspreadsheet(root, { ...options, onload: () => resolve(instance[0]) });
        });

    // jsdom has no layout, so offsetX and offsetY are set: a press at the bottom edge of a header starts a drag
    const mouse = (element: Element, type: string) => {
        const event = new window.MouseEvent(type, { bubbles: true, buttons: 1 });
        Object.defineProperty(event, 'offsetX', { value: 0 });
        Object.defineProperty(event, 'offsetY', { value: 0 });
        element.dispatchEvent(event);
    };

    it('moves the column next to a header after column 9', async () => {
        const columns: Jspreadsheet.Column[] = [];
        for (let i = 0; i < 12; i++) {
            columns.push({ title: `C${i}` });
        }
        // Without column resize, the press at the edge is for a drag
        const worksheet = await load({ worksheets: [{ minDimensions: [12, 1], columns, columnResize: false }] });

        mouse(worksheet.headers[2], 'mousedown');
        // jsdom gives the header no width, so the pointer is on its right half
        mouse(worksheet.headers[10], 'mousemove');
        mouse(worksheet.headers[10], 'mouseup');

        expect(worksheet.getHeaders(true)).to.eql(['C0', 'C1', 'C3', 'C4', 'C5', 'C6', 'C7', 'C8', 'C9', 'C10', 'C2', 'C11']);
    });

    it('keeps the index of the dragged column as a number', async () => {
        const worksheet = await load({ worksheets: [{ minDimensions: [3, 1], columnResize: false }] });

        mouse(worksheet.headers[2], 'mousedown');

        expect(worksheet.pointer.dragging!.column).to.equal(2);
        expect(worksheet.pointer.dragging!.destination).to.equal(2);

        mouse(worksheet.headers[2], 'mouseup');
    });

    it('keeps the index of the resized column as a number', async () => {
        // jsdom gives the header no width, so a press is at its right edge, which resizes the column
        const worksheet = await load({ worksheets: [{ minDimensions: [3, 1] }] });

        mouse(worksheet.headers[2], 'mousedown');

        expect(worksheet.pointer.resizing!.column).to.equal(2);

        mouse(worksheet.headers[2], 'mouseup');
    });
});

describe('Delete columns with the keyboard', () => {
    // The spreadsheet adds its event handlers after a promise
    const load = (options: Jspreadsheet.SpreadsheetOptions) =>
        new Promise<Worksheet>((resolve) => {
            const instance = jspreadsheet(root, { ...options, onload: () => resolve(instance[0]) });
        });

    const mouse = (element: Element, type: string) => {
        const event = new window.MouseEvent(type, { bubbles: true, buttons: 1 });
        Object.defineProperty(event, 'offsetX', { value: 0 });
        Object.defineProperty(event, 'offsetY', { value: 0 });
        element.dispatchEvent(event);
    };

    let confirm: typeof global.confirm;
    beforeEach(() => {
        confirm = global.confirm;
    });
    afterEach(() => {
        global.confirm = confirm;
    });

    it('deletes the column whose header was pressed', async () => {
        const worksheet = await load({
            worksheets: [
                {
                    data: [
                        ['a', 'b', 'c'],
                        ['d', 'e', 'f'],
                    ],
                    columnResize: false,
                    columnDrag: false,
                },
            ],
        });

        const messages: (string | undefined)[] = [];
        global.confirm = (message) => {
            messages.push(message);
            return true;
        };

        mouse(worksheet.headers[1], 'mousedown');
        mouse(worksheet.headers[1], 'mouseup');
        document.dispatchEvent(new window.KeyboardEvent('keydown', { bubbles: true, key: 'Delete', keyCode: 46, which: 46 }));

        expect(messages).to.eql(['Are you sure to delete the selected columns?']);
        expect(worksheet.getData()).to.eql([
            ['a', 'c'],
            ['d', 'f'],
        ]);
    });
});

describe('Image columns', () => {
    it('shows a cell whose value is not text, and an image for image data', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        [5, 'data:image/png;base64,iVBORw0KGgo='],
                        [true, 'a'],
                    ],
                    columns: [{ type: 'image' }, { type: 'image' }],
                },
            ],
        })[0];

        expect(worksheet.getCell('A1').querySelector('img')).to.equal(null);
        expect(worksheet.getCell('A2').querySelector('img')).to.equal(null);
        expect(worksheet.getCell('B1').querySelector('img')!.getAttribute('src')).to.equal('data:image/png;base64,iVBORw0KGgo=');
        expect(worksheet.getCell('B2').querySelector('img')).to.equal(null);
        expect(worksheet.getData()).to.eql([
            [5, 'data:image/png;base64,iVBORw0KGgo='],
            [true, 'a'],
        ]);
    });
});

describe('Calendar columns', () => {
    it('shows a cell whose value is a year, and sets a year as the value', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['2020'], ['2021-05-01']],
                    columns: [{ type: 'calendar' }],
                },
            ],
        })[0];

        expect(worksheet.getCell('A1')).to.not.equal(undefined);
        expect(worksheet.getCell('A2').textContent).to.equal('2021-05-01');

        worksheet.setValueFromCoords(0, 1, '2022');

        expect(worksheet.getData()).to.eql([['2020'], ['2022']]);
    });
});

describe('Nested headers when columns change (issue #357)', () => {
    /** The title, the columns and the colspan of each nested header, from the options and from the table. */
    function nested(worksheet: Worksheet, row = 0) {
        const options = worksheet.options.nestedHeaders![row].map(({ title, colspan }) => `${title}${colspan}`);
        const cells = Array.from(worksheet.thead.children[row].children).slice(1) as HTMLTableCellElement[];
        expect(cells.map((cell) => cell.textContent)).to.eql(worksheet.options.nestedHeaders![row].map(({ title }) => title));
        expect(cells.map((cell) => cell.getAttribute('aria-colindex'))).to.eql(
            cells.map((cell) => `${Number(cell.getAttribute('data-column')!.split(',')[0]) + 2}`)
        );
        return [options.join(), cells.map((cell) => `${cell.getAttribute('data-column')}:${cell.colSpan}`).join(' ')];
    }

    function create(nestedHeaders: Jspreadsheet.NestedHeaderCell[][], options: Partial<Jspreadsheet.WorksheetOptions> = {}) {
        return jspreadsheet(root, { confirm: () => true, worksheets: [{ data: [['a', 'b', 'c', 'd']], nestedHeaders, ...options }] })[0];
    }

    const xy = () => [
        { title: 'X', colspan: 2 },
        { title: 'Y', colspan: 2 },
    ];

    /** Check the nested headers before a change, after it, after its undo and after its redo. */
    function check(worksheet: Worksheet, change: () => void, after: string[], row = 0) {
        const before = nested(worksheet, row);
        change();
        expect(nested(worksheet, row)).to.eql(after);
        worksheet.undo();
        expect(nested(worksheet, row)).to.eql(before);
        worksheet.redo();
        expect(nested(worksheet, row)).to.eql(after);
        worksheet.undo();
        expect(nested(worksheet, row)).to.eql(before);
    }

    it('widens the nested header of the column next to which the columns go', () => {
        const worksheet = create([xy()]);
        check(worksheet, () => worksheet.insertColumn(1, 0, true), ['X3,Y2', '0,1,2:3 3,4:2']);
        check(worksheet, () => worksheet.insertColumn(2, 1), ['X4,Y2', '0,1,2,3:4 4,5:2']);
        check(worksheet, () => worksheet.insertColumn(1, 2, true), ['X2,Y3', '0,1:2 2,3,4:3']);
        check(worksheet, () => worksheet.insertColumn(2), ['X2,Y4', '0,1:2 2,3,4,5:4']);
    });

    it('narrows the nested headers of the deleted columns, and removes one without columns', () => {
        const worksheet = create([xy(), [{ title: 'All', colspan: 4 }]]);
        check(worksheet, () => worksheet.deleteColumn(0), ['X1,Y2', '0:1 1,2:2']);
        check(worksheet, () => worksheet.deleteColumn(1, 2), ['X1,Y1', '0:1 1:1']);
        check(worksheet, () => worksheet.deleteColumn(0, 3), ['Y1', '0:1']);
        check(worksheet, () => worksheet.deleteColumn(1, 3), ['X1', '0:1']);
        check(worksheet, () => worksheet.deleteColumn(0, 3), ['All1', '0:1'], 1);
    });

    it('gives a removed nested header its place again', () => {
        const worksheet = create([[{ title: 'X' }, { title: 'Y' }, { title: 'Z', colspan: 2 }]]);
        check(worksheet, () => worksheet.deleteColumn(1), ['X1,Z2', '0:1 1,2:2']);
        check(worksheet, () => worksheet.deleteColumn(0, 3), ['Z1', '0:1']);
        worksheet.deleteColumn(1);
        worksheet.deleteColumn(0);
        worksheet.undo();
        worksheet.undo();
        expect(nested(worksheet)).to.eql(['X1,Y1,Z2', '0:1 1:1 2,3:2']);
    });

    it('keeps the order of the nested headers when shiftColumns inserts a column before the undo', () => {
        const worksheet = create([[{ title: 'X' }, { title: 'Y', colspan: 3 }]]);
        worksheet.deleteColumn(0);
        worksheet.shiftColumns(0, 1, true);
        expect(nested(worksheet)).to.eql(['Y4', '0,1,2,3:4']);
        worksheet.undo();
        expect(nested(worksheet)).to.eql(['X1,Y4', '0:1 1,2,3,4:4']);
    });

    it('does not count columns with the type hidden', () => {
        const columns = (): Jspreadsheet.Column[] => [{}, { type: 'hidden' }, {}, {}];
        const worksheet = create([[{ title: 'X' }, { title: 'Y', colspan: 2 }]], { columns: columns() });
        check(worksheet, () => worksheet.deleteColumn(1), ['X1,Y2', '0:1 1,2:2']);
        check(worksheet, () => worksheet.deleteColumn(1, 2), ['X1,Y1', '0:1 1:1']);
        check(worksheet, () => worksheet.insertColumn(1, 2, false, [{ type: 'hidden' }]), ['X1,Y2', '0:1 1,2,3,4:2']);
        check(worksheet, () => worksheet.deleteColumn(0), ['Y2', '0,1,2:2']);
    });

    it('widens no nested header for a column that has none', () => {
        const worksheet = create([[{ title: 'X', colspan: 2 }]]);
        check(worksheet, () => worksheet.insertColumn(1), ['X2', '0,1:2']);
        check(worksheet, () => worksheet.deleteColumn(2, 2), ['X2', '0,1:2']);
        check(worksheet, () => worksheet.deleteColumn(0, 2), ['', '']);
    });

    it('shows the second row when the first one has no nested headers, as after a delete', () => {
        const worksheet = create([[], xy()]);
        expect(nested(worksheet, 0)).to.eql(['', '']);
        expect(nested(worksheet, 1)).to.eql(['X2,Y2', '0,1:2 2,3:2']);
    });

    it('undoes a delete after the application replaced the nested headers of the options', () => {
        const worksheet = create([xy()]);
        worksheet.deleteColumn(0);
        worksheet.setConfig({
            nestedHeaders: [
                [
                    { title: 'X', colspan: 1 },
                    { title: 'Y', colspan: 2 },
                ],
            ],
        });
        worksheet.undo();
        expect(nested(worksheet)).to.eql(['X2,Y2', '0,1:2 2,3:2']);
        worksheet.setConfig({ nestedHeaders: [[...xy(), { title: 'Z' }]] });
        worksheet.deleteColumn(0);
        expect(worksheet.headers).to.have.length(3);
    });

    it('names the first column of a nested header after a move of a hidden column', () => {
        const worksheet = create([xy()], { data: [['a', 'b', 'c', 'd', 'e']], columns: [{}, {}, { type: 'hidden' }, {}, {}] });
        check(worksheet, () => worksheet.moveColumn(0, 3), ['X2,Y2', '0,1,2:2 3,4:2']);
    });

    it('ignores the options of more columns than it inserts', () => {
        const worksheet = create([xy()]);
        check(worksheet, () => worksheet.insertColumn(1, 0, false, [{}, {}, {}]), ['X3,Y2', '0,1,2:3 3,4:2']);
        expect(worksheet.options.columns).to.have.length(4);
    });

    describe('with nested headers over more columns than the table has', () => {
        const narrow = (options: Partial<Jspreadsheet.WorksheetOptions> = {}) => create([xy()], { data: [['a', 'b']], ...options });

        it('fills them with the columns of new data', () => {
            const worksheet = narrow({ data: [['']] });
            worksheet.setData([['a', 'b', 'c', 'd']]);
            expect(nested(worksheet)).to.eql(['X2,Y2', '0,1:2 2,3:2']);
            worksheet.setData([['a', 'b', 'c', 'd', 'e']]);
            expect(nested(worksheet)).to.eql(['X2,Y3', '0,1:2 2,3,4:3']);
        });

        it('fills them with more columns than they have', () => {
            const worksheet = narrow();
            worksheet.setData([['a', 'b', 'c', 'd', 'e']]);
            expect(nested(worksheet)).to.eql(['X2,Y3', '0,1:2 2,3,4:3']);
        });

        it('fills them with spare columns and with pasted columns', () => {
            expect(nested(narrow({ minSpareCols: 2 }))).to.eql(['X2,Y2', '0,1:2 2,3:2']);
            const worksheet = narrow();
            worksheet.paste(1, 0, '1\t2\t3');
            expect(nested(worksheet)).to.eql(['X2,Y2', '0,1:2 2,3:2']);
        });

        it('undoes and redoes only the widening', () => {
            const worksheet = narrow();
            const spans = () => worksheet.options.nestedHeaders![0].map(({ colspan }) => colspan);
            worksheet.insertColumn(1);
            worksheet.insertColumn(3);
            expect(nested(worksheet)).to.eql(['X2,Y4', '0,1:2 2,3,4,5:4']);
            worksheet.undo();
            expect(spans()).to.eql([2, 2]);
            worksheet.undo();
            expect(spans()).to.eql([2, 2]);
            expect((worksheet.thead.children[0].lastElementChild as HTMLElement).style.display).to.equal('none');
            worksheet.redo();
            worksheet.redo();
            expect(nested(worksheet)).to.eql(['X2,Y4', '0,1:2 2,3,4,5:4']);
        });

        it('widens the nested header of a column in the table', () => {
            const worksheet = narrow();
            worksheet.insertColumn(1, 0);
            expect(worksheet.options.nestedHeaders![0].map(({ colspan }) => colspan)).to.eql([3, 2]);
        });
    });

    it('keeps the nested headers of the application and of other worksheets', () => {
        const blank = { title: '', colspan: 1 };
        const row = [blank, { title: 'X', colspan: 2 }, blank];
        const first = create([row, row]);
        const second = create([row]);
        check(first, () => first.deleteColumn(3), ['1,X2', '0:1 1,2:2']);
        check(first, () => first.deleteColumn(0), ['X2,1', '0,1:2 2:1'], 1);
        first.deleteColumn(3);
        expect(nested(second)).to.eql(['1,X2,1', '0:1 1,2:2 3:1']);
        expect(row).to.eql([blank, { title: 'X', colspan: 2 }, blank]);
        expect(blank).to.eql({ title: '', colspan: 1 });
    });

    it('keeps the span of a nested header with a hidden column', () => {
        const worksheet = create([xy()]);
        worksheet.hideColumn(3);
        check(worksheet, () => worksheet.deleteColumn(0), ['X1,Y2', '0:1 1,2:1']);
        check(worksheet, () => worksheet.insertColumn(1, 2), ['X2,Y3', '0,1:2 2,3,4:2']);
    });
});

describe('Insert columns', () => {
    it('gives the events the new columns, renders them and puts them before or after the column', () => {
        const events: [string, unknown][] = [];
        const rendered: [Jspreadsheet.CellValue | undefined, number, number][] = [];
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', 'b'],
                        ['c', 'd'],
                    ],
                },
            ],
            onbeforeinsertcolumn: (instance, columns) => {
                events.push(['before', JSON.parse(JSON.stringify(columns))]);
            },
            oninsertcolumn: (instance, columns) => {
                events.push(['after', JSON.parse(JSON.stringify(columns))]);
            },
        })[0];

        worksheet.insertColumn(['x', 'y'], 0, true, [{ title: 'New', render: (td, value, x, y) => rendered.push([value, x, y]) }]);
        worksheet.insertColumn(2, 2, false);

        expect(worksheet.getData()).to.eql([
            ['x', 'a', 'b', '', ''],
            ['y', 'c', 'd', '', ''],
        ]);
        expect(rendered).to.eql([
            ['x', 0, 0],
            ['y', 0, 1],
        ]);
        expect(worksheet.headers.map((header) => header.textContent)).to.eql(['New', 'B', 'C', 'D', 'E']);
        expect(events).to.eql([
            ['before', [{ column: 0, options: { title: 'New' }, data: ['x', 'y'] }]],
            ['after', [{ column: 0, options: { title: 'New' }, data: ['x', 'y'] }]],
            [
                'before',
                [
                    { column: 3, options: {} },
                    { column: 4, options: {} },
                ],
            ],
            [
                'after',
                [
                    { column: 3, options: {} },
                    { column: 4, options: {} },
                ],
            ],
        ]);
        expect(worksheet.records.map((row) => row.map((cell) => cell.x))).to.eql([
            [0, 1, 2, 3, 4],
            [0, 1, 2, 3, 4],
        ]);
        expect(Array.from(worksheet.rows[0].element.children).slice(1)).to.eql(worksheet.records[0].map((cell) => cell.element));
    });
});

describe('A column of width 0', () => {
    it('keeps the width 0 of the options in the column and in getWidth', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ minDimensions: [4, 2], columns: [{ width: 80 }, { width: 0 }, {}, { width: '' }], defaultColWidth: 50 }],
        })[0];

        expect(worksheet.cols[1].colElement.getAttribute('width')).to.equal('0');
        expect(worksheet.getWidth(1)).to.equal(0);
        expect(worksheet.getWidth()).to.eql([80, 0, 50, 50]);
    });

    it('keeps a default width of 0', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [2, 1], defaultColWidth: 0 }] })[0];

        expect(worksheet.cols[0].colElement.getAttribute('width')).to.equal('0');
        expect(worksheet.getWidth()).to.eql([0, 0]);
    });

    it('sets a width of 0 and gives back a width of 0 with undo', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ minDimensions: [3, 1], columns: [{ width: 80 }, { width: 0 }, { width: 70 }] }],
        })[0];

        worksheet.setWidth(1, 50);
        worksheet.undo();
        expect(worksheet.getWidth(1)).to.equal(0);
        expect(worksheet.getWidth()).to.eql([80, 0, 70]);

        worksheet.setWidth([0, 1], [50, 40]);
        worksheet.undo();
        expect(worksheet.getWidth()).to.eql([80, 0, 70]);

        worksheet.setWidth(2, 0);
        expect(worksheet.getWidth(2)).to.equal(0);
        worksheet.undo();
        expect(worksheet.getWidth(2)).to.equal(70);

        // NaN is no width, so the columns keep their widths
        worksheet.setWidth(2, NaN);
        worksheet.setWidth([0, 1], [NaN, NaN]);
        expect(worksheet.getWidth()).to.eql([80, 0, 70]);
    });
});

describe('The keyboard and a column of width 0', () => {
    const range = (worksheet: Worksheet) => worksheet.selection.range!.map(Number);

    it('does not make a cell in a column of width 0 the first tab stop', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ minDimensions: [5, 2], columns: [{ width: 0 }, {}, { width: 0 }, {}, { width: 0 }] }],
        })[0];

        expect(Array.from(worksheet.table.querySelectorAll('[tabindex="0"]'))).to.eql([worksheet.records[0][1].element]);
    });

    it('moves over a column of width 0 with the arrow keys, Ctrl, Shift, Home and End', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ minDimensions: [5, 2], columns: [{ width: 0 }, {}, { width: 0 }, {}, { width: 0 }] }],
        })[0];

        worksheet.updateSelectionFromCoords(1, 0, 1, 0);
        worksheet.right();
        expect(range(worksheet)).to.eql([3, 0, 3, 0]);
        worksheet.right();
        expect(range(worksheet)).to.eql([3, 0, 3, 0]);
        worksheet.left();
        expect(range(worksheet)).to.eql([1, 0, 1, 0]);
        worksheet.left();
        expect(range(worksheet)).to.eql([1, 0, 1, 0]);

        worksheet.right(false, true);
        expect(range(worksheet)).to.eql([3, 0, 3, 0]);
        worksheet.left(false, true);
        expect(range(worksheet)).to.eql([1, 0, 1, 0]);

        worksheet.right(true);
        expect(range(worksheet)).to.eql([1, 0, 3, 0]);
        worksheet.right(true);
        expect(range(worksheet)).to.eql([1, 0, 3, 0]);

        worksheet.updateSelectionFromCoords(3, 0, 3, 0);
        worksheet.first();
        expect(range(worksheet)).to.eql([1, 0, 1, 0]);
        worksheet.last();
        expect(range(worksheet)).to.eql([3, 0, 3, 0]);
    });

    it('pastes into a column of width 0, so that paste fills the cells that copy reads', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ minDimensions: [4, 2], columns: [{}, { width: 0 }, {}, { width: 0 }] }],
        })[0];

        worksheet.paste(0, 0, '1\t2\t3\t4');

        expect(worksheet.getData()[0]).to.eql(['1', '2', '3', '4']);
    });

    it('pastes into a column of width 0 in the row source mode', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    minDimensions: [4, 1],
                    columns: [{}, { width: 0 }, {}, { width: 0 }],
                    rowSource: { count: 3, row: () => ['', '', '', ''] },
                },
            ],
        })[0];

        worksheet.paste(0, 0, '1\t2\t3\t4');

        expect([0, 1, 2, 3].map((x) => worksheet.getValueFromCoords(x, 0))).to.eql(['1', '2', '3', '4']);
    });

    it('stops on a merged range that starts in a column of width 0 and shows in the next column', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ minDimensions: [4, 1], columns: [{}, { width: 0 }, {}, {}], mergeCells: { B1: [2, 1] } }],
        })[0];

        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.right();
        expect(range(worksheet)).to.eql([1, 0, 1, 0]);
        worksheet.right();
        expect(range(worksheet)).to.eql([3, 0, 3, 0]);
    });

    it('moves over a merged range whose columns all have the width 0', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ minDimensions: [4, 1], columns: [{}, { width: 0 }, { width: 0 }, {}], mergeCells: { B1: [2, 1] } }],
        })[0];

        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.right();
        expect(range(worksheet)).to.eql([3, 0, 3, 0]);
        worksheet.left();
        expect(range(worksheet)).to.eql([0, 0, 0, 0]);
    });

    it('moves over a merged range whose other columns are hidden', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ minDimensions: [4, 1], columns: [{}, { width: 0 }, {}, {}], mergeCells: { B1: [2, 1] } }],
        })[0];
        worksheet.hideColumn(2);

        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.right();
        expect(range(worksheet)).to.eql([3, 0, 3, 0]);
        worksheet.left();
        expect(range(worksheet)).to.eql([0, 0, 0, 0]);
    });

    it('stops on a merged range that starts in a column of width 0 in the row source mode', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    minDimensions: [4, 1],
                    columns: [{}, { width: 0 }, {}, {}],
                    mergeCells: { B1: [2, 1] },
                    rowSource: { count: 10, row: (y) => [`a${y}`, `b${y}`, `c${y}`, `d${y}`] },
                },
            ],
        })[0];

        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.right();
        expect(range(worksheet)).to.eql([1, 0, 1, 0]);
        worksheet.right();
        expect(range(worksheet)).to.eql([3, 0, 3, 0]);
    });

    it('moves over a column of width 0 in the row source mode', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    minDimensions: [4, 1],
                    columns: [{}, { width: 0 }, {}, { width: 0 }],
                    rowSource: { count: 10, row: (y) => [`a${y}`, `b${y}`, `c${y}`, `d${y}`] },
                },
            ],
        })[0];

        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.right();
        expect(range(worksheet)).to.eql([2, 0, 2, 0]);
        worksheet.right(false, true);
        expect(range(worksheet)).to.eql([2, 0, 2, 0]);
        worksheet.left();
        expect(range(worksheet)).to.eql([0, 0, 0, 0]);
    });
});

describe('Set the widths of columns with an array', () => {
    it('setWidth keeps the width of a column that the array of widths has no width for (issue #47)', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [3, 2], defaultColWidth: 80 }] })[0];

        worksheet.setWidth([0, 1, 2], [100, 120]);

        expect(worksheet.getWidth(0)).to.equal(100);
        expect(worksheet.getWidth(1)).to.equal(120);
        expect(worksheet.getWidth(2)).to.equal(80);
        expect(worksheet.options.columns[2].width).to.not.be.an('array');

        worksheet.setWidth([0, 1], [90]);

        expect(worksheet.getWidth(0)).to.equal(90);
        expect(worksheet.getWidth(1)).to.equal(120);
        expect(worksheet.options.columns[1].width).to.equal(120);

        worksheet.undo();

        expect(worksheet.getWidth(0)).to.equal(100);
        expect(worksheet.getWidth(1)).to.equal(120);
    });
});

describe('The first cell of a merged range over a hidden column (issue #20)', () => {
    it('gives a formula its number with the decimal point of the first visible column', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['1,5', '', '=A1+1']],
                    columns: [{ type: 'hidden' }, { type: 'text', decimal: ',' }, { type: 'text' }],
                    mergeCells: { A1: [2, 1] },
                },
            ],
        })[0];

        expect(worksheet.getValueFromCoords(2, 0, true)).to.equal('2.5');
    });

    it('reads a pasted date with the format of the first visible column', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['', '', '']],
                    columns: [{ type: 'hidden' }, { type: 'calendar', options: { format: 'DD/MM/YYYY' } }, { type: 'text' }],
                    mergeCells: { A1: [2, 1] },
                },
            ],
        })[0];

        worksheet.paste(0, 0, '25/12/2024');

        expect(worksheet.getValueFromCoords(0, 0)).to.match(/^2024-12-25/);
    });

    it('moves the references of a formula that the fill handle copies when the first visible column is a text column', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['=C2', '', ''],
                        ['', '', '7'],
                    ],
                    columns: [{ type: 'text' }, { type: 'hidden' }, { type: 'text' }],
                    mergeCells: { B1: [2, 1] },
                },
            ],
        })[0];

        // Fill the merged range B1:C1 from A1
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.pointer.fill(worksheet.records[0][1].element, worksheet.records[0][1].element);

        expect(worksheet.getValueFromCoords(1, 0)).to.equal('=D2');
    });

    it('fills down from a merged range over a hidden first column with a double click on the corner (issue #127)', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['1', '', ''],
                        ['', '', ''],
                    ],
                    columns: [{ type: 'hidden' }, { type: 'text' }, { type: 'text' }],
                    mergeCells: { A1: [2, 1], A2: [2, 1] },
                },
            ],
        })[0];

        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.pointer.fillDown();

        expect(worksheet.getValueFromCoords(0, 1)).to.equal(2);
    });

    it('wraps a long text when hideColumn renders the first cell with the options of another column', () => {
        const long = 'a'.repeat(250);
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['1', '', 'x']],
                    columns: [{ type: 'hidden' }, { type: 'dropdown', source: [{ id: '1', name: long }] }, { type: 'text' }],
                    mergeCells: { A1: [3, 1] },
                },
            ],
        })[0];

        const cell = worksheet.records[0][0].element;
        expect(cell.style.whiteSpace).to.equal('pre-wrap');

        worksheet.hideColumn(1);
        expect(cell.textContent).to.equal('1');
        expect(cell.style.whiteSpace).to.equal('');

        worksheet.showColumn(1);
        expect(cell.style.whiteSpace).to.equal('pre-wrap');
    });

    it('sends oncreatecell when hideColumn and showColumn render the first cell again', () => {
        const calls: [HTMLTableCellElement, Jspreadsheet.CellValue][] = [];
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['1', '', 'x']],
                    columns: [{ type: 'hidden' }, { type: 'text' }, { type: 'text' }],
                    mergeCells: { A1: [3, 1] },
                },
            ],
            oncreatecell: (instance, td, x, y, value) => {
                if (x === 0 && y === 0) {
                    calls.push([td, value]);
                }
            },
        })[0];

        calls.length = 0;
        worksheet.hideColumn(1);
        worksheet.showColumn(1);

        const cell = worksheet.records[0][0].element;
        expect(calls).to.eql([
            [cell, '1'],
            [cell, '1'],
        ]);
    });
});

describe('The worksheet option wrapLongText', () => {
    const long = 'a'.repeat(250);

    it('wraps a long text by default', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [[long, 'b']] }] })[0];

        expect(worksheet.records[0][0].element.style.whiteSpace).to.equal('pre-wrap');
    });

    it('does not wrap a long text when it is false, also after setValue and a render of a merged cell', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        [long, 'b', 'c', 'd'],
                        ['1', '', 'x', ''],
                    ],
                    columns: [{ type: 'hidden' }, { type: 'dropdown', source: [{ id: '1', name: long }] }, { type: 'text', wordWrap: true }, { type: 'text' }],
                    mergeCells: { A2: [3, 1] },
                    wrapLongText: false,
                },
            ],
        })[0];

        expect(worksheet.records[0][0].element.style.whiteSpace).to.equal('');
        worksheet.setValueFromCoords(3, 0, long);
        expect(worksheet.records[0][3].element.style.whiteSpace).to.equal('');

        // The merged range shows the text of column 2, which wraps, and then the long text of column 1, which does not
        const merged = worksheet.records[1][0].element;
        worksheet.hideColumn(1);
        expect(merged.style.whiteSpace).to.equal('pre-wrap');
        worksheet.showColumn(1);
        expect(merged.style.whiteSpace).to.equal('');
    });

    it('keeps the wordWrap options of the worksheet and of a column when it is false', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b']], columns: [{ wordWrap: true }, {}], wrapLongText: false }],
        })[0];
        expect(worksheet.records[0][0].element.style.whiteSpace).to.equal('pre-wrap');
        expect(worksheet.records[0][1].element.style.whiteSpace).to.equal('');

        const all = jspreadsheet(document.createElement('div'), { worksheets: [{ data: [['a']], wordWrap: true, wrapLongText: false }] })[0];
        expect(all.records[0][0].element.style.whiteSpace).to.equal('pre-wrap');
    });
});

describe('Column numbers as texts', () => {
    function create() {
        return jspreadsheet(root, { worksheets: [{ data: [['a', 'b', 'c']] }] })[0];
    }

    it('inserts a column at a text column number, and the undo removes only that column', () => {
        const worksheet = create();

        worksheet.insertColumn(1, '0', true);
        expect(worksheet.getData()).to.eql([['', 'a', 'b', 'c']]);

        worksheet.undo();
        expect(worksheet.getData()).to.eql([['a', 'b', 'c']]);
    });

    it('inserts a text number of columns', () => {
        const worksheet = create();

        worksheet.insertColumn('2', 0);

        expect(worksheet.getData()).to.eql([['a', '', '', 'b', 'c']]);
    });

    it('does nothing for a column number that is not a number', () => {
        const worksheet = create();

        expect(worksheet.insertColumn(1, 'x')).to.equal(false);
        expect(worksheet.deleteColumn(NaN)).to.equal(false);
        expect(worksheet.deleteColumn('x')).to.equal(false);

        expect(worksheet.getData()).to.eql([['a', 'b', 'c']]);
    });

    it('inserts and deletes one column for a number of columns that is not a number, as with no number', () => {
        const worksheet = create();

        worksheet.insertColumn(NaN, 0);
        expect(worksheet.getData()).to.eql([['a', '', 'b', 'c']]);

        worksheet.deleteColumn(0, 'x');
        expect(worksheet.getData()).to.eql([['', 'b', 'c']]);

        worksheet.undo();
        worksheet.undo();
        expect(worksheet.getData()).to.eql([['a', 'b', 'c']]);
    });

    it('gives onbeforedeletecolumn the numbers of the columns of a text column number', () => {
        let columns: number[] | undefined;
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b', 'c']] }],
            onbeforedeletecolumn(instance, list) {
                columns = list;
            },
        })[0];

        worksheet.deleteColumn('1', '2');

        expect(columns).to.eql([1, 2]);
        expect(worksheet.getData()).to.eql([['a']]);
    });
});

describe('The filters and the columns', () => {
    it('keeps the filter cells and the filters with their columns after an insert, a move, a delete and the undo', () => {
        const data = [
            ['a1', 'b1', 'c1', 'd1'],
            ['a2', 'b2', 'c2', 'd2'],
        ];
        const worksheet = jspreadsheet(root, { worksheets: [{ data, columns: [{}, {}, {}, {}], filters: true }] })[0];
        const cells = () => Array.from(worksheet.filter!.children).slice(1) as HTMLElement[];
        const state = () =>
            cells().map((cell, x) => [cell.dataset.x, cell.getAttribute('aria-colindex'), cell.style.display, cell.textContent, worksheet.view.filters[x]]);
        const cell = (x: number, name = '\u00a0', display = '') => [`${x}`, `${x + 2}`, display, name, name === '\u00a0' ? null : [name]];

        worksheet.openFilter(2);
        const dropdown = worksheet.filter!.children[3].querySelector<HTMLElement & { dropdown: { setValue(value: string[]): void; close(): void } }>(
            '.jdropdown'
        )!.dropdown;
        dropdown.setValue(['c2']);
        dropdown.close();
        worksheet.hideColumn(1);
        const start = [cell(0), cell(1, undefined, 'none'), cell(2, 'c2'), cell(3)];
        expect(state()).to.eql(start);

        worksheet.insertColumn(1, 0, true);
        expect(state()).to.eql([cell(0), cell(1), cell(2, undefined, 'none'), cell(3, 'c2'), cell(4)]);
        worksheet.undo();
        expect(state()).to.eql(start);

        worksheet.moveColumn(1, 3);
        expect(state()).to.eql([cell(0), cell(1, 'c2'), cell(2), cell(3, undefined, 'none')]);
        worksheet.undo();
        expect(state()).to.eql(start);

        worksheet.deleteColumn(0, 1);
        expect(state()).to.eql([cell(0, undefined, 'none'), cell(1, 'c2'), cell(2)]);

        // Without its column, the filter hides no row. The undo gives both back.
        const shown = () => Array.from(worksheet.tbody.children, (row) => row.children[3].textContent);
        worksheet.undo();
        expect([state(), worksheet.view.results]).to.eql([start, [1]]);
        worksheet.deleteColumn(2, 1);
        expect(state()).to.eql([cell(0), cell(1, undefined, 'none'), cell(2)]);
        worksheet.orderBy(0, 1);
        expect(shown()).to.eql(['d2', 'd1']);
        worksheet.undo();
        worksheet.undo();
        expect([state(), worksheet.view.results, shown()]).to.eql([start, [1], ['c2']]);
        worksheet.redo();
        expect([worksheet.view.results, shown()]).to.eql([null, ['d1', 'd2']]);
    });

    it('does not give a filter back next to a newer filter that matches no row any more', () => {
        const data = [0, 1, 2].map((y) => ['a', 'b', 'c'].map((name) => `${name}${y}`));
        type List = HTMLElement & { dropdown: { setValue(value: string[]): void; close(): void } };
        const worksheet = jspreadsheet(root, { worksheets: [{ data, columns: [{}, {}, {}], filters: true }] })[0];
        const filter = (x: number, value: string) => {
            worksheet.openFilter(x);
            const { dropdown } = worksheet.filter!.children[x + 1].querySelector<List>('.jdropdown')!;
            dropdown.setValue([value]);
            dropdown.close();
        };
        filter(1, 'b1');
        worksheet.deleteColumn(1, 1);
        filter(1, 'c2');
        worksheet.setValue('B3', 'other');
        worksheet.orderBy(0, 0);
        worksheet.undo();
        worksheet.undo();
        worksheet.undo();
        expect(worksheet.view.filters).to.eql([null, null, ['c2']]);
    });

    it('keeps the open list of a filter with its column during changes of other columns', () => {
        const data = [
            ['q', 'x', 'x'],
            ['q', 'x', 'y'],
            ['q', 'y', 'x'],
        ];
        type List = HTMLElement & { dropdown: { setValue(value: string[]): void; close(): void; isOpened(): boolean } };
        const worksheet = jspreadsheet(root, { worksheets: [{ data, columns: [{}, {}, {}], filters: true }] })[0];
        const open = (x: number) => {
            worksheet.openFilter(x);
            return worksheet.filter!.querySelector<List>('.jdropdown')!;
        };
        const texts = () => Array.from(worksheet.filter!.children, (cell) => cell.textContent!.trim()).slice(1);

        const list = open(1);
        const focused = document.activeElement;
        expect(list.contains(focused)).to.equal(true);
        worksheet.shiftColumns(3, 1, true);
        expect(document.activeElement).to.equal(focused);
        list.dropdown.setValue(['x']);
        worksheet.shiftColumns(0, 1, false);
        list.dropdown.close();
        expect(texts()).to.eql(['x', '', '']);
        expect(worksheet.view.filters.slice(0, 3)).to.eql([['x'], null, null]);
        expect(worksheet.view.results).to.eql([0, 1]);

        // The list of a deleted column closes without a filter
        worksheet.resetFilters();
        const deleted = open(0);
        deleted.dropdown.setValue(['x']);
        worksheet.shiftColumns(0, 1, false);
        expect(deleted.dropdown.isOpened()).to.equal(false);
        deleted.dropdown.close();
        expect([texts(), worksheet.view.results]).to.eql([['', ''], null]);
    });

    it('shows the new cells of a column of the type hidden after showColumn', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b', 'c']], columns: [{}, { type: 'hidden' }, {}] }] })[0];
        worksheet.insertRow(1, 0);
        expect(worksheet.records[1][1].element.style.display).to.equal('none');
        worksheet.showColumn(1);
        worksheet.insertRow(1, 1);
        expect(worksheet.records.map((record) => record[1].element.style.display)).to.eql(['', '', '']);
        worksheet.setData([['1', '2', '3']]);
        expect(worksheet.records[0][1].element.style.display).to.equal('');
    });

    it('shows the first page after the delete of the column of a filter and its undo', () => {
        const data = Array.from({ length: 10 }, (_, y) => [`a${y}`, y % 2 ? 'odd' : 'even', 'c']);
        const worksheet = jspreadsheet(root, { worksheets: [{ data, columns: [{}, {}, {}], filters: true, pagination: 3 }] })[0];
        const shown = () => [worksheet.view.pageNumber, ...Array.from(worksheet.tbody.children, (row) => row.children[1].textContent)];
        worksheet.view.filters[1] = ['odd'];
        worksheet.view.closeFilter(1);
        worksheet.page(1);
        expect(shown()).to.eql([1, 'a7', 'a9']);
        worksheet.deleteColumn(1, 1);
        expect(shown()).to.eql([0, 'a0', 'a1', 'a2']);
        worksheet.page(2);
        worksheet.undo();
        expect(shown()).to.eql([0, 'a1', 'a3', 'a5']);
    });

    /** Filter a column with its list, as a user does. */
    const filterBy = (worksheet: Worksheet, column: number, values: string[]) => {
        worksheet.openFilter(column);
        const list = worksheet.filter!.children[column + 1].querySelector<HTMLElement & { dropdown: { setValue(value: string[]): void; close(): void } }>(
            '.jdropdown'
        )!.dropdown;
        list.setValue(values);
        list.close();
    };
    const letters = (rows: number, columns: number) =>
        Array.from({ length: rows }, (_, y) => Array.from({ length: columns }, (_, x) => `${String.fromCharCode(97 + x)}${y + 1}`));

    const modes: [string, Partial<Jspreadsheet.WorksheetOptions>][] = [
        ['no other option', {}],
        ['frozen columns and rows', { freezeColumns: 2, freezeRows: 1 }],
        ['pagination', { pagination: 2 }],
        ['lazy loading', { lazyLoading: true, tableOverflow: true }],
    ];
    for (const [mode, options] of modes) {
        it(`deletes a filtered column with a selected cell, and undoes and redoes it, with ${mode}`, () => {
            const events: string[] = [];
            // The columns and the state that the handler of the filter sees
            const seen: unknown[] = [];
            const worksheet = jspreadsheet(root, {
                onevent: (name) => {
                    events.push(name);
                },
                onupdateresult: (sheet) => {
                    seen.push([sheet.headers.map((header) => header.getAttribute('data-x')), sheet.selection.range]);
                },
                worksheets: [{ data: letters(4, 4), columns: [{}, {}, {}, {}], filters: true, ...options }],
            })[0];
            const indexes = () => worksheet.records[1].map(({ element, x }) => [element.dataset.x, x]);
            const numbers = (count: number) => Array.from({ length: count }, (_, x) => [`${x}`, x]);

            filterBy(worksheet, 1, ['b2']);
            worksheet.updateSelectionFromCoords(1, 1, 1, 1);
            events.length = 0;
            seen.length = 0;
            worksheet.deleteColumn(1, 1);
            expect(events.filter((name) => /column$|result/.test(name))).to.eql(['onbeforedeletecolumn', 'onupdateresult', 'ondeletecolumn']);
            expect(seen).to.eql([[['0', '1', '2'], null]]);
            expect([indexes(), worksheet.selection.range, worksheet.view.results]).to.eql([numbers(3), null, null]);

            worksheet.undo();
            expect([indexes(), worksheet.view.results]).to.eql([numbers(4), [1]]);
            worksheet.updateSelectionFromCoords(1, 1, 1, 1);
            worksheet.redo();
            expect([indexes(), worksheet.selection.range, worksheet.view.results]).to.eql([numbers(3), null, null]);
            expect([worksheet.parent.ignoreEvents, worksheet.history.ignore]).to.eql([false, false]);
        });

        it(`undoes the insert of a column that is filtered and selected, with ${mode}`, () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: letters(4, 4), columns: [{}, {}, {}, {}], filters: true, ...options }] })[0];
            worksheet.insertColumn(1, 1, true);
            worksheet.setValueFromCoords(1, 1, 'x');
            filterBy(worksheet, 1, ['x']);
            worksheet.updateSelectionFromCoords(1, 1, 1, 1);
            worksheet.undo();
            worksheet.undo();
            expect([worksheet.getData(), worksheet.selection.range, worksheet.view.results]).to.eql([letters(4, 4), null, null]);
            expect([worksheet.parent.ignoreEvents, worksheet.history.ignore]).to.eql([false, false]);
        });
    }

    it('deletes, undoes, redoes and sorts a filter that the user set after a search', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: letters(4, 4), columns: [{}, {}, {}, {}], filters: true, search: true }] })[0];
        const shown = () => Array.from(worksheet.tbody.children, (row) => row.children[1].textContent);
        const texts = () => Array.from(worksheet.filter!.children, (cell) => cell.textContent!.trim());
        worksheet.search('a');
        filterBy(worksheet, 1, ['b2']);
        worksheet.orderBy(0, 1);
        expect([texts(), shown()]).to.eql([['', '', 'b2', '', ''], ['a2']]);
        worksheet.deleteColumn(1, 1);
        expect([texts(), worksheet.view.results, shown()]).to.eql([['', '', '', ''], null, ['a4', 'a3', 'a2', 'a1']]);
        worksheet.undo();
        expect([texts(), shown()]).to.eql([['', '', 'b2', '', ''], ['a2']]);
        worksheet.redo();
        expect([texts(), worksheet.view.results]).to.eql([['', '', '', ''], null]);

        // The rows of a search since the delete stay
        worksheet.search('a3');
        worksheet.undo();
        expect([texts(), shown()]).to.eql([['', '', '', '', ''], ['a3']]);
    });

    it('deletes the filtered column of a selected merged range', () => {
        const worksheet = jspreadsheet(root, { confirm: () => true, worksheets: [{ data: letters(3, 4), columns: [{}, {}, {}, {}], filters: true }] })[0];
        filterBy(worksheet, 2, ['c1']);
        worksheet.setMerge('B1', 2, 1);
        worksheet.updateSelectionFromCoords(1, 0, 1, 0);
        worksheet.deleteColumn(2, 1);
        expect(worksheet.headers.map((header) => header.getAttribute('data-x'))).to.eql(['0', '1', '2']);
        expect(worksheet.view.results).to.equal(null);
    });

    it('undoes the insert of selected frozen columns', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: letters(3, 3), freezeColumns: 2 }] })[0];
        worksheet.insertColumn(1, 2, false);
        worksheet.updateSelectionFromCoords(3, 0, 3, 0);
        worksheet.undo();
        expect(worksheet.getData()).to.eql(letters(3, 3));
        expect(worksheet.parent.ignoreEvents).to.equal(false);
    });

    describe('the rows of a filter', () => {
        const create = () => jspreadsheet(root, { confirm: () => true, worksheets: [{ data: letters(5, 2), columns: [{}, {}], filters: true }] })[0];
        const shown = (worksheet: Worksheet) => Array.from(worksheet.tbody.children, (row) => Number(row.getAttribute('data-y')));

        it('keep their order after an insert of rows after the last one, and after the undo of a delete', () => {
            const worksheet = create();
            filterBy(worksheet, 0, ['a1', 'a3', 'a4']);
            worksheet.insertRow(2, 3, false);
            expect(shown(worksheet)).to.eql([0, 2, 3, 4, 5]);
            worksheet.undo();
            worksheet.deleteRow(2, 2);
            worksheet.undo();
            expect(shown(worksheet)).to.eql([0, 2, 3]);
        });

        it('stay in the table when the only one moves', () => {
            const worksheet = create();
            worksheet.moveRow(1, 4);
            filterBy(worksheet, 0, ['a2']);
            worksheet.undo();
            expect([worksheet.view.results, shown(worksheet)]).to.eql([[1], [1]]);
        });

        it('leave a tab stop in the grid when a hidden row gets the selection', () => {
            const worksheet = create();
            filterBy(worksheet, 0, ['a1']);
            worksheet.setMerge('A3', 2, 1);
            expect(worksheet.tbody.querySelectorAll('td[tabindex="0"]').length).to.equal(1);
        });

        it('all show after setData, without a text of the filter', () => {
            const worksheet = create();
            filterBy(worksheet, 0, ['a1']);
            worksheet.setData(letters(3, 2));
            expect(shown(worksheet)).to.eql([0, 1, 2]);
            expect(worksheet.filter!.textContent!.trim()).to.equal('');
            expect(worksheet.view.filters.some(Boolean)).to.equal(false);
        });

        it('all show after setData while the list of the filter is open, and a press then sets no filter', () => {
            const worksheet = create();
            for (const filtered of [false, true]) {
                if (filtered) {
                    filterBy(worksheet, 0, ['a1']);
                }
                worksheet.openFilter(0);
                worksheet.setData(letters(3, 2));
                const cell = worksheet.filter!.children[1] as HTMLElement;
                expect([cell.textContent!.trim(), cell.style.overflow, cell.classList.contains('jss_filter_open')]).to.eql(['', '', false]);
                document.body.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
                expect([shown(worksheet), worksheet.view.filters.some(Boolean)]).to.eql([[0, 1, 2], false]);
            }
        });

        it('stay hidden in a sort after a delete of all of them, and the undo shows them', () => {
            const worksheet = create();
            filterBy(worksheet, 0, ['a2']);
            worksheet.deleteRow(1, 1);
            expect(shown(worksheet)).to.eql([]);
            worksheet.orderBy(1, 1);
            expect(shown(worksheet)).to.eql([]);
            worksheet.undo();
            worksheet.undo();
            expect(shown(worksheet)).to.eql([1]);
        });

        it('stay when the list of another filter opens, which closes the first list', () => {
            const worksheet = create();
            filterBy(worksheet, 0, ['a1']);
            worksheet.openFilter(0);
            worksheet.openFilter(1);
            const open = () => [...worksheet.filter!.children].map((cell) => cell.classList.contains('jss_filter_open')).slice(1, 3);
            expect(open()).to.eql([false, true]);
            expect([shown(worksheet), worksheet.filter!.children[1].textContent]).to.eql([[0], 'a1']);
            worksheet.setData(letters(3, 2));
            expect(open()).to.eql([false, false]);
        });

        it('stay after a second openFilter for an open list', () => {
            const worksheet = create();
            worksheet.openFilter(0);
            worksheet.openFilter(0);
            worksheet.moveColumn(0, 1);
            expect(Array.from(worksheet.filter!.children, (cell) => cell.textContent!.trim())).to.eql(['', '', '']);
        });
    });

    it('shows the first page of the rows of a filter', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: letters(9, 2), columns: [{}, {}], filters: true, pagination: 3 }] })[0];
        worksheet.page(2);
        filterBy(worksheet, 1, ['b1', 'b2', 'b3', 'b4']);
        expect(worksheet.view.pageNumber).to.equal(0);
        expect(worksheet.pagination.children[0].textContent).to.contain('1 of 2');
    });

    it('keeps the rows of a search in a sort after the application emptied the input', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['b1'], ['a1'], ['a2']], search: true }] })[0];
        worksheet.search('1');
        worksheet.searchInput.value = '';
        worksheet.orderBy(0, 0);
        expect(Array.from(worksheet.tbody.children, (row) => row.children[1].textContent)).to.eql(['a1', 'b1']);
    });

    it('gives the focus to the grid when the column of an open filter list is moved or deleted', () => {
        for (const change of [(sheet: Worksheet) => sheet.moveColumn(2, 0), (sheet: Worksheet) => sheet.deleteColumn(2, 1)]) {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b', 'c']], columns: [{}, {}, {}], filters: true }] })[0];
            worksheet.updateSelectionFromCoords(0, 0, 0, 0);
            worksheet.openFilter(2);
            expect(worksheet.filter!.contains(document.activeElement)).to.equal(true);
            change(worksheet);
            expect(worksheet.tbody.contains(document.activeElement)).to.equal(true);
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });
});
