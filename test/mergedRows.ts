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
    for (const row of worksheet.tbody.children) {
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
        it(`keeps the focus and the tab stop in the grid after an action splits the range, with ${mode}`, async () => {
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
                const worksheet = build(structuredClone(options));
                await new Promise((resolve) => setTimeout(resolve));
                showRows(worksheet);
                const cell = worksheet.getCell('B5');
                cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, buttons: 1 }));
                cell.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
                expect(document.activeElement, name).to.equal(cell);

                action(worksheet);
                const stops = worksheet.table.querySelectorAll('[tabindex="0"]');
                expect(stops.length, name).to.equal(1);
                expect(document.activeElement, name).to.equal(stops[0]);
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
            }
        });
    }
});
