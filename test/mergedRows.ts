import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

const letters = ['a', 'b', 'c', 'd'];

function build(options: Partial<Jspreadsheet.WorksheetOptions>, spreadsheet: Partial<Jspreadsheet.SpreadsheetOptions> = {}, count = 400) {
    const data = Array.from({ length: count }, (_, y) => letters.map((letter) => `${letter}${y + 1}`));
    return jspreadsheet(root, { worksheets: [{ data, tableOverflow: true, ...options }], ...spreadsheet })[0];
}

/**
 * The cells that do not show under their own header, as a browser places the cells of a table: each cell takes the next
 * column that no cell with a rowspan from an earlier row takes. Also the places without a cell.
 */
function misplaced(worksheet: Worksheet) {
    const result: string[] = [];
    // The rows that the cell above still takes, by column
    let taken: number[] = [];
    for (const row of worksheet.tbody.querySelectorAll<HTMLElement>('tr:not(.jss_spacer)')) {
        // The browser gives a hidden row no place, so a rowspan does not count it
        if (row.style.display === 'none') {
            continue;
        }
        const next = taken.map((rows) => Math.max(0, rows - 1));
        let column = 0;
        for (const cell of Array.from(row.children).slice(1) as HTMLTableCellElement[]) {
            if (cell.style.display === 'none') {
                continue;
            }
            while (taken[column] > 0) {
                column++;
            }
            if (Number(cell.getAttribute('data-x')) !== column) {
                result.push(`${row.getAttribute('data-y')}: ${cell.textContent}`);
            }
            for (let i = 0; i < cell.colSpan; i++) {
                next[column++] = cell.rowSpan - 1;
            }
        }
        while (taken[column] > 0) {
            column++;
        }
        if (column !== worksheet.headers.length) {
            result.push(`${row.getAttribute('data-y')}: ${column} columns`);
        }
        taken = next;
    }
    return result;
}

const rowOf = (cell: HTMLElement) => Number((cell.parentNode as HTMLElement).getAttribute('data-y'));

describe('A merged range whose first row is not in the table (issue #289)', () => {
    it('shows the range in its first row in the table, and in its own first row again, with lazy loading', () => {
        const worksheet = build({ lazyLoading: true, mergeCells: { B5: [2, 146] } });
        const cell = worksheet.getCell('B5');
        // The first 100 rows are in the table
        expect([rowOf(cell), cell.rowSpan]).to.eql([4, 96]);

        worksheet.view.loadDown();
        const first = Number(worksheet.tbody.children[0].getAttribute('data-y'));
        expect(first).to.be.above(4);
        expect(worksheet.getCell('B5')).to.equal(cell);
        expect([rowOf(cell), cell.rowSpan, cell.textContent]).to.eql([first, 100, 'b5']);
        expect(misplaced(worksheet)).to.eql([]);

        worksheet.view.loadUp();
        worksheet.view.loadUp();
        expect(rowOf(cell)).to.equal(4);
        expect(misplaced(worksheet)).to.eql([]);

        worksheet.loadRow(140);
        expect([rowOf(cell), cell.rowSpan]).to.eql([130, 20]);
        expect(misplaced(worksheet)).to.eql([]);

        worksheet.loadRow(300);
        expect(rowOf(cell)).to.equal(4);
        expect(misplaced(worksheet)).to.eql([]);
    });

    it('spans only the rows in the table from a frozen row', () => {
        const worksheet = build({ lazyLoading: true, freezeRows: 2, mergeCells: { A2: [2, 150] } });

        worksheet.loadRow(120);

        // The frozen row 2, and the rows 111 to 151
        expect([rowOf(worksheet.getCell('A2')), worksheet.getCell('A2').rowSpan]).to.eql([1, 42]);
        expect(misplaced(worksheet)).to.eql([]);
    });

    it('selects the whole range from its cell in another row, and keeps the focus on it after a load', async () => {
        const worksheet = build({ lazyLoading: true, mergeCells: { B5: [2, 146] } });
        await new Promise((resolve) => setTimeout(resolve));
        const cell = worksheet.getCell('B5');
        worksheet.view.loadDown();

        cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, buttons: 1 }));
        cell.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
        expect(worksheet.getSelection()).to.eql([1, 4, 1, 4]);
        expect(worksheet.selection.bounds).to.eql([1, 4, 2, 149]);
        expect([document.activeElement, cell.tabIndex, cell.getAttribute('aria-selected')]).to.eql([cell, 0, 'true']);

        worksheet.view.loadUp();
        expect(rowOf(cell)).to.equal(4);
        expect(document.activeElement).to.equal(cell);

        worksheet.down();
        expect(worksheet.getSelection()).to.eql([1, 150, 1, 150]);
    });

    it('detaches the editor of the range when its cell goes to another row', () => {
        const detached: number[][] = [];
        const worksheet = build(
            { lazyLoading: true, mergeCells: { B5: [2, 146] } },
            {
                oneditordetach: (instance, cell, x, y) => {
                    detached.push([Number(x), Number(y)]);
                },
            }
        );
        const cell = worksheet.getCell('B5');
        worksheet.loadRow(80);
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLTextAreaElement).value = 'new';

        worksheet.view.loadUp();

        expect(detached).to.eql([[1, 4]]);
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect([worksheet.getValue('B5'), cell.textContent]).to.eql(['new', 'new']);
    });

    it('keeps the cells of each row after a change of the columns, the rows and the ranges', () => {
        const worksheet = build({ lazyLoading: true, mergeCells: { B5: [2, 146] } });
        worksheet.loadRow(80);

        worksheet.insertColumn(1, 0, true);
        worksheet.deleteColumn(1);
        worksheet.insertRow(2, 0, true);
        expect(worksheet.getMerge()).to.eql({ B7: [2, 146] });
        expect(misplaced(worksheet)).to.eql([]);

        worksheet.removeMerge('B7');
        expect(rowOf(worksheet.getCell('B7'))).to.equal(6);
        expect(misplaced(worksheet)).to.eql([]);

        // The first rows of the new ranges are not in the table
        worksheet.setMerge('A10', 2, 100);
        expect(rowOf(worksheet.getCell('A10'))).to.be.above(9);
        expect(misplaced(worksheet)).to.eql([]);
        worksheet.replaceMerges({ C3: [2, 200] });
        expect(rowOf(worksheet.getCell('C3'))).to.be.above(2);
        expect(misplaced(worksheet)).to.eql([]);
    });

    it('shows a range on each page that has rows of it', () => {
        const worksheet = build({ pagination: 10, mergeCells: { B8: [2, 6] } }, {}, 30);

        worksheet.page(1);
        expect([rowOf(worksheet.getCell('B8')), worksheet.getCell('B8').rowSpan]).to.eql([10, 3]);
        expect(misplaced(worksheet)).to.eql([]);

        // A build that shows the second page
        worksheet.setData(Array.from({ length: 30 }, () => ['', 'x', '', '']));
        expect(rowOf(worksheet.getCell('B8'))).to.equal(10);
        expect(misplaced(worksheet)).to.eql([]);

        worksheet.page(0);
        expect(rowOf(worksheet.getCell('B8'))).to.equal(7);
        expect(misplaced(worksheet)).to.eql([]);
    });

    it('shows a range in the rows of a filter, and in all its rows after the filter goes', () => {
        const worksheet = build({ filters: true, mergeCells: { B3: [2, 4] } }, {}, 10);

        // The filter leaves out the first row of the range, and a row in it
        worksheet.view.filters[0] = ['a1', 'a4', 'a6', 'a7', 'a8'];
        worksheet.view.closeFilter(0);
        expect(Array.from(worksheet.tbody.children, (row) => Number(row.getAttribute('data-y')))).to.eql([0, 3, 5, 6, 7]);
        expect([rowOf(worksheet.getCell('B3')), worksheet.getCell('B3').rowSpan]).to.eql([3, 2]);
        expect(misplaced(worksheet)).to.eql([]);

        worksheet.resetFilters();
        expect([rowOf(worksheet.getCell('B3')), worksheet.getCell('B3').rowSpan]).to.eql([2, 4]);
        expect(misplaced(worksheet)).to.eql([]);
    });

    // Rows 1 to 50 are not in the table with lazy loading and pagination, and row 3 is not with the filter
    const modes: [string, Partial<Jspreadsheet.WorksheetOptions>, (worksheet: Worksheet) => void][] = [
        ['lazy loading', { lazyLoading: true, mergeCells: { B5: [2, 146] } }, (worksheet) => worksheet.view.loadDown()],
        ['pagination', { pagination: 50, mergeCells: { B5: [2, 146] } }, (worksheet) => worksheet.page(1)],
        [
            'a filter',
            { filters: true, mergeCells: { B3: [2, 6] } },
            (worksheet) => {
                worksheet.view.results = worksheet.rows.map((_, y) => y).filter((y) => y !== 2);
                worksheet.view.updateResult();
            },
        ],
    ];
    for (const [mode, options, hideFirstRow] of modes) {
        it(`moves with Tab and the arrow keys to the cells next to the range in the row where it shows, with ${mode}`, async () => {
            const worksheet = build(options);
            await new Promise((resolve) => setTimeout(resolve));
            hideFirstRow(worksheet);
            const cell = worksheet.getCell(Object.keys(options.mergeCells!)[0]);
            const row = rowOf(cell);
            const key = (name: string, keyCode: number) =>
                document.dispatchEvent(new KeyboardEvent('keydown', { key: name, keyCode, which: keyCode, bubbles: true }));
            const type = (text: string) => {
                key(text[0], text.toUpperCase().charCodeAt(0));
                (worksheet.editor.cell!.querySelector('input, textarea') as HTMLInputElement).value = text;
            };
            cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, buttons: 1 }));
            cell.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));

            type('one');
            key('Tab', 9);
            expect(worksheet.selection.range).to.eql([3, row, 3, row]);
            expect(document.activeElement).to.equal(worksheet.records[row][3].element);
            type('two');
            key('Enter', 13);
            expect([cell.textContent, worksheet.getValueFromCoords(3, row)]).to.eql(['one', 'two']);
            expect(worksheet.editor.isOpen()).to.equal(false);

            worksheet.updateSelectionFromCoords(3, row, 3, row);
            key('ArrowLeft', 37);
            expect(document.activeElement).to.equal(cell);
            key('ArrowLeft', 37);
            expect(document.activeElement).to.equal(worksheet.records[row][0].element);
            key('ArrowRight', 39);
            key('ArrowRight', 39);
            expect(document.activeElement).to.equal(worksheet.records[row][3].element);
        });
    }

    for (const [mode, options, showRows] of modes.slice(0, 2)) {
        const actions: Record<string, (worksheet: Worksheet) => unknown> = {
            removeMerge: (worksheet) => worksheet.removeMerge('B5'),
            replaceMerges: (worksheet) => worksheet.replaceMerges({}),
            destroyMerge: (worksheet) => worksheet.destroyMerge(),
            insertRow: (worksheet) => worksheet.insertRow(1, 8),
            deleteRow: (worksheet) => worksheet.deleteRow(8, 1),
            moveRow: (worksheet) => worksheet.moveRow(8, 9),
            moveColumn: (worksheet) => worksheet.moveColumn(2, 3),
        };
        for (const [name, action] of Object.entries(actions)) {
            it(`keeps the focus and the tab stop in the grid after ${name} splits the range, with ${mode}`, async () => {
                const worksheet = build(structuredClone(options));
                await new Promise((resolve) => setTimeout(resolve));
                showRows(worksheet);
                const cell = worksheet.getCell('B5');
                cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, buttons: 1 }));
                cell.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
                expect(document.activeElement).to.equal(cell);

                action(worksheet);
                const stops = worksheet.table.querySelectorAll('[tabindex="0"]');
                expect(stops.length).to.equal(1);
                expect(document.activeElement).to.equal(stops[0]);
            });
        }
    }
});

describe('Hidden rows in a merged range (issue #293)', () => {
    /** Rows 3 to 6 of the columns B and C are merged. */
    function create(source: boolean, options: Partial<Jspreadsheet.WorksheetOptions> = {}) {
        const mergeCells: Record<string, [number, number]> = { B3: [2, 4] };
        if (!source) {
            return build({ mergeCells, ...options }, {}, 12);
        }
        const row = (y: number) => letters.map((letter) => `${letter}${y + 1}`);
        return jspreadsheet(root, { worksheets: [{ minDimensions: [4, 1], tableOverflow: true, rowSource: { count: 12, row }, mergeCells, ...options }] })[0];
    }
    const place = (worksheet: Worksheet) => {
        const cell = worksheet.getCell('B3') as HTMLTableCellElement;
        return [rowOf(cell), cell.rowSpan, cell.textContent];
    };

    for (const source of [false, true]) {
        const mode = source ? 'with a row source' : 'without a row source';

        it(`spans only the rows that show, and starts in the first of them, ${mode}`, () => {
            const worksheet = create(source);
            const cell = worksheet.getCell('B3');

            worksheet.hideRow(3);
            expect(place(worksheet)).to.eql([2, 3, 'b3']);
            expect(misplaced(worksheet)).to.eql([]);

            worksheet.hideRow(2);
            expect(place(worksheet)).to.eql([4, 2, 'b3']);
            expect(misplaced(worksheet)).to.eql([]);

            worksheet.showRow(3);
            expect(place(worksheet)).to.eql([3, 3, 'b3']);
            expect(misplaced(worksheet)).to.eql([]);

            worksheet.hideRow([3, 4, 5]);
            expect(misplaced(worksheet)).to.eql([]);

            worksheet.showRow([2, 3, 4, 5]);
            expect(place(worksheet)).to.eql([2, 4, 'b3']);
            expect(worksheet.getCell('B3')).to.equal(cell);
            expect(misplaced(worksheet)).to.eql([]);
            expect(worksheet.getMerge('B3')).to.eql([2, 4]);
        });

        it(`places a range that is merged over hidden rows, and splits it again, ${mode}`, () => {
            const worksheet = create(source, { mergeCells: {} });
            worksheet.hideRow([2, 4]);

            worksheet.setMerge('B3', 2, 4);
            expect(place(worksheet)).to.eql([3, 2, 'b3']);
            expect(misplaced(worksheet)).to.eql([]);

            worksheet.removeMerge('B3');
            expect(rowOf(worksheet.getCell('B3'))).to.equal(2);
            expect(misplaced(worksheet)).to.eql([]);
            worksheet.showRow([2, 4]);
            expect(misplaced(worksheet)).to.eql([]);
        });

        it(`moves with the keys over a range whose first row is hidden, and edits its first cell, ${mode}`, () => {
            const worksheet = create(source);
            worksheet.hideRow(2);
            const active = () => worksheet.selection.activeCell!.textContent;

            worksheet.updateSelectionFromCoords(1, 1, 1, 1);
            worksheet.down();
            expect(active()).to.equal('b3');
            expect(worksheet.selection.range).to.eql([1, 2, 1, 2]);

            // The cell next to it in the first row that shows
            worksheet.right();
            expect(active()).to.equal('d4');
            worksheet.left();
            worksheet.left();
            expect(active()).to.equal('a4');
            worksheet.right();
            worksheet.down();
            expect(active()).to.equal('b7');
            worksheet.up();
            worksheet.up();
            expect(active()).to.equal('b2');

            const cell = worksheet.getCell('B3');
            worksheet.openEditor(cell);
            (cell.querySelector('input, textarea') as HTMLInputElement).value = 'new';
            worksheet.closeEditor(cell, true);
            expect(worksheet.getValue('B3')).to.equal('new');
            expect(cell.textContent).to.equal('new');
        });
    }

    it('keeps the focus on the range when its first row is hidden and shown', async () => {
        for (const source of [false, true]) {
            const worksheet = create(source);
            await new Promise((resolve) => setTimeout(resolve));
            const cell = worksheet.getCell('B3');
            cell.dispatchEvent(new window.MouseEvent('mousedown', { bubbles: true, buttons: 1 }));
            cell.dispatchEvent(new window.MouseEvent('mouseup', { bubbles: true }));
            expect(document.activeElement).to.equal(cell);

            worksheet.hideRow(2);
            expect([document.activeElement, worksheet.selection.activeCell]).to.eql([cell, cell]);
            worksheet.showRow(2);
            expect([document.activeElement, worksheet.selection.activeCell]).to.eql([cell, cell]);
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('saves and closes the editor of a range when hideRow hides its first row', () => {
        const worksheet = create(false);
        const cell = worksheet.getCell('B3');
        worksheet.openEditor(cell);
        (cell.querySelector('input, textarea') as HTMLInputElement).value = 'edit';

        worksheet.hideRow(2);

        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(place(worksheet)).to.eql([3, 3, 'edit']);
    });

    it('shows a range in the window when all its frozen rows are hidden', () => {
        const row = (y: number) => letters.map((letter) => `${letter}${y + 1}`);
        const worksheet = jspreadsheet(root, {
            worksheets: [
                { minDimensions: [4, 1], tableOverflow: true, freezeRows: 2, rowSource: { count: 5000, buffer: 10, row }, mergeCells: { B2: [2, 3000] } },
            ],
        })[0];
        worksheet.scrollToRow(2000);
        worksheet.hideRow(1);

        const [from] = worksheet.rowWindow()!;
        expect(worksheet.records[from][1].element.textContent).to.equal('b2');
        expect(misplaced(worksheet)).to.eql([]);

        worksheet.showRow(1);
        expect(worksheet.records[from][1].element.textContent).to.equal('');
        expect(misplaced(worksheet)).to.eql([]);
    });
});

describe('Delete in a merged range', () => {
    it('clears the first cell once, with one change', () => {
        const changes: unknown[][] = [];
        const [worksheet] = jspreadsheet(root, {
            onchange: (_, __, ...args) => changes.push(args),
            worksheets: [{ data: [['a', 'b', 'c'], ['d'], ['e']], minDimensions: [3, 3], mergeCells: { A1: [2, 3] } }],
        });
        jspreadsheet.current = worksheet;
        worksheet.updateSelectionFromCoords(0, 0, 2, 0);
        changes.length = 0;

        document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Delete', keyCode: 46, which: 46, bubbles: true }));

        // The range, and the cells C1 to C3, because the selection grows over the range
        expect(changes.map((change) => change.slice(0, 3).map(String))).to.eql([
            ['0', '0', ''],
            ['2', '0', ''],
            ['2', '1', ''],
            ['2', '2', ''],
        ]);
        expect(worksheet.getData()[0]).to.eql(['', '', '']);
    });
});

describe('Space on a merged checkbox', () => {
    it('toggles the value once, with one change, also with more cells selected', () => {
        const changes: unknown[] = [];
        const [worksheet] = jspreadsheet(root, {
            onchange: (_, __, x, y, value) => changes.push([Number(x), Number(y), value]),
            worksheets: [{ data: [[true], [false], [false]], columns: [{ type: 'checkbox' }], mergeCells: { A1: [1, 2] } }],
        });
        jspreadsheet.current = worksheet;
        const space = () => document.dispatchEvent(new KeyboardEvent('keydown', { key: ' ', keyCode: 32, which: 32, bubbles: true }));

        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        changes.length = 0;
        space();
        expect(changes).to.eql([[0, 0, false]]);
        expect(worksheet.getValue('A1')).to.equal(false);

        worksheet.undo();
        expect(worksheet.getValue('A1')).to.equal(true);

        worksheet.updateSelectionFromCoords(0, 0, 0, 2);
        changes.length = 0;
        space();
        expect(changes).to.eql([
            [0, 0, false],
            [0, 2, true],
        ]);
    });
});
