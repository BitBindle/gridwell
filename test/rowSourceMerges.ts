import { expect } from 'chai';

import formula from '@jspreadsheet/formula';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

// jsdom has no layout, so the view has a height of 1 pixel, and the window holds a row and the buffer around it. The
// merged range B5 has the rows 4 to 2004, and the window reaches at most 1,000 rows up to the first row of a range.
function build(
    source: Partial<Jspreadsheet.RowSource> = {},
    options: Partial<Jspreadsheet.WorksheetOptions> = {},
    spreadsheet: Partial<Jspreadsheet.SpreadsheetOptions> = {}
) {
    return jspreadsheet(root, {
        worksheets: [
            {
                minDimensions: [4, 1],
                tableOverflow: true,
                rowSource: { count: 12000, buffer: 20, row: (y) => [`a${y}`, `b${y}`, `c${y}`, `d${y}`], ...source },
                mergeCells: { B5: [2, 2001] },
                ...options,
            },
        ],
        ...spreadsheet,
    })[0];
}

/** The td of column x in row y of the table. The record of a covered cell gives the first cell of its range. */
function td(worksheet: Worksheet, x: number, y: number) {
    return worksheet.tbody.querySelector<HTMLTableCellElement>(`td[data-x="${x}"][data-y="${y}"]`)!;
}

/** The cells of column B that show a merged range and the cells they span, as [row, text, colspan, rowspan]. */
function shown(worksheet: Worksheet) {
    return Array.from(worksheet.tbody.querySelectorAll<HTMLTableCellElement>('td[data-x="1"][data-merged]'))
        .filter((cell) => cell.style.display !== 'none')
        .map((cell) => [Number(cell.getAttribute('data-y')), cell.textContent, cell.colSpan, cell.rowSpan]);
}

function press(cell: HTMLElement) {
    cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, buttons: 1 }));
    cell.dispatchEvent(new MouseEvent('mouseup', { bubbles: true }));
}

function key(keyCode: number, name: string) {
    document.dispatchEvent(new KeyboardEvent('keydown', { key: name, keyCode, which: keyCode, bubbles: true }));
}

describe('A merged range whose first row is far above the window of the row source mode (issue #290)', () => {
    it('moves with Tab and the arrow keys left and right along the row that shows the range', async () => {
        const worksheet = build();
        await new Promise((resolve) => setTimeout(resolve));
        for (const [keyCode, name, x] of [
            [9, 'Tab', 3],
            [39, 'ArrowRight', 3],
            [37, 'ArrowLeft', 0],
        ] as const) {
            worksheet.scrollToRow(1500);
            press(td(worksheet, 1, 1480));
            expect(worksheet.getSelection()).to.eql([1, 4, 1, 4]);
            key(keyCode, name);
            expect(worksheet.getSelection()).to.eql([x, 1480, x, 1480]);
        }
    });

    it('shows the range in its first row in the window', () => {
        const worksheet = build();

        worksheet.scrollToRow(1500);
        expect(worksheet.rowWindow()).to.eql([1480, 1521]);
        expect(shown(worksheet)).to.eql([[1480, 'b4', 2, 42]]);
        expect(td(worksheet, 2, 1480).style.display).to.equal('none');
        expect(td(worksheet, 1, 1481).style.display).to.equal('none');
        expect(worksheet.getMerge()).to.eql({ B5: [2, 2001] });
        // The cell keeps its own value
        expect(worksheet.getValueFromCoords(1, 1480)).to.equal('b1480');

        // The range ends in the window
        worksheet.scrollToRow(2010);
        expect(shown(worksheet)).to.eql([[1990, 'b4', 2, 15]]);
        expect(td(worksheet, 1, 2005).textContent).to.equal('b2005');

        worksheet.scrollToRow(3000);
        expect(shown(worksheet)).to.eql([]);

        worksheet.scrollToRow(1500);
        worksheet.scrollToRow(500);
        expect(shown(worksheet)[0].slice(0, 3)).to.eql([4, 'b4', 2]);
        expect(td(worksheet, 1, 480).textContent).to.equal('b480');
    });

    it('shows a part without text in the window for a range that starts in a frozen row', () => {
        const worksheet = build({}, { freezeRows: 6 });

        worksheet.scrollToRow(1500);

        expect(shown(worksheet)).to.eql([
            [4, 'b4', 2, 2],
            [worksheet.rowWindow()![0], '', 2, 42],
        ]);
        worksheet.updateSelectionFromCoords(1, 1500, 1, 1500);
        expect(worksheet.selection.range).to.eql([1, 4, 1, 4]);
        expect(worksheet.selection.activeCell).to.equal(td(worksheet, 1, 4));
    });

    it('starts the part at the first row that shows, also after the application hides or shows rows', () => {
        const worksheet = build({ runs: [{ first: 1470, last: 1485, hidden: true }] });
        worksheet.scrollToRow(1500);
        const last = worksheet.rowWindow()![1];
        expect(shown(worksheet)).to.eql([[1486, 'b4', 2, last - 1485]]);

        worksheet.hideRow([1486, 1487]);
        expect(shown(worksheet)[0].slice(0, 2)).to.eql([1488, 'b4']);

        worksheet.showRow(1487);
        expect(shown(worksheet)[0].slice(0, 2)).to.eql([1487, 'b4']);
        expect(td(worksheet, 1, 1488).style.display).to.equal('none');
    });

    it('selects the range from its part, and gives the part the focus and the name of the first cell', async () => {
        const worksheet = build();
        await new Promise((resolve) => setTimeout(resolve));
        worksheet.scrollToRow(1500);
        const part = td(worksheet, 1, 1480);

        press(part);

        expect(worksheet.selection.range).to.eql([1, 4, 1, 4]);
        expect(worksheet.selection.bounds).to.eql([1, 4, 2, 2004]);
        expect([document.activeElement, worksheet.selection.activeCell, part.tabIndex]).to.eql([part, part, 0]);
        expect([part.getAttribute('aria-label'), part.getAttribute('aria-selected')]).to.eql(['B5 b4', 'true']);
        expect(part.classList.contains('highlight-selected')).to.equal(true);

        // Another part takes the selection and the focus, also while the row of the first part stays in the window
        worksheet.scrollToRow(1495);
        worksheet.scrollToRow(1475);
        const [top] = worksheet.rowWindow()!;
        expect(top).to.be.below(1480);
        const next = td(worksheet, 1, top);
        expect(td(worksheet, 1, 1480)).to.equal(part);
        expect([document.activeElement, worksheet.selection.activeCell]).to.eql([next, next]);
        expect([part.className, part.tabIndex, part.getAttribute('aria-selected')]).to.eql(['', -1, null]);
        expect(root.querySelectorAll('.highlight-selected').length).to.equal(1);
        expect(root.querySelectorAll('.highlight').length).to.equal(1);

        // The first cell takes them back
        worksheet.scrollToRow(100);
        expect(document.activeElement).to.equal(td(worksheet, 1, 4));

        worksheet.scrollToRow(1500);
        key(40, 'ArrowDown');
        expect(worksheet.selection.range).to.eql([1, 2005, 1, 2005]);
        key(38, 'ArrowUp');
        expect(worksheet.selection.range).to.eql([1, 4, 1, 4]);
    });

    it('clears the first cell with Delete, and not the covered cell', async () => {
        const changes: unknown[][] = [];
        const worksheet = build({}, {}, { onchange: (instance, cell, x, y, value) => changes.push([x, y, value]) });
        await new Promise((resolve) => setTimeout(resolve));
        worksheet.scrollToRow(1500);
        press(td(worksheet, 1, 1480));

        key(46, 'Delete');

        expect([...new Set(changes.map((change) => change.join()))]).to.eql(['1,4,']);
        expect(worksheet.getValueFromCoords(1, 4)).to.equal('');

        // A larger selection leaves the first cell, as its other rows outside the window
        changes.length = 0;
        worksheet.scrollToRow(1500);
        worksheet.updateSelectionFromCoords(0, 1500, 1, 1500);
        const covered = td(worksheet, 1, 1480);
        key(46, 'Delete');
        expect(changes.some(([x, y]) => Number(x) === 1 && Number(y) === Number(covered.getAttribute('data-y')))).to.equal(false);
        expect(changes.some(([x, y]) => Number(x) === 0 && Number(y) === 1500)).to.equal(true);
    });

    it('shows the text again after refreshRows of its first row, and after a change of the ranges', () => {
        let text = 'loading';
        const worksheet = build({ row: (y) => ['', y === 4 ? text : `b${y}`, '', ''] });
        worksheet.scrollToRow(1500);
        expect(shown(worksheet)[0][1]).to.equal('loading');

        text = 'loaded';
        worksheet.refreshRows(0, 10);
        expect(shown(worksheet)[0][1]).to.equal('loaded');
        worksheet.refreshRows(1480, 1480);
        expect(shown(worksheet)).to.eql([[1480, 'loaded', 2, 42]]);

        worksheet.setValueFromCoords(1, 1480, 'own');
        expect(shown(worksheet)[0][1]).to.equal('loaded');
        worksheet.removeMerge('B5');
        expect(shown(worksheet)).to.eql([]);
        expect([1480, 1481].map((y) => td(worksheet, 1, y).textContent)).to.eql(['own', 'b1481']);

        worksheet.scrollToRow(1500);
        worksheet.replaceMerges({ B2: [1, 3000] });
        expect(shown(worksheet)[0].slice(1, 3)).to.eql(['b1', 1]);
    });

    it('shows the result of a formula of the first cell again after a change of a cell that it names', () => {
        jspreadsheet.setFormulaEngine(formula);
        const worksheet = build({ row: (y) => ['2', y === 4 ? '=A1501+1' : '', '', ''] });
        worksheet.scrollToRow(1500);
        expect(shown(worksheet)[0][1]).to.equal('3');

        worksheet.setValue('A1501', '5');

        expect(shown(worksheet)[0][1]).to.equal('6');
    });

    it('shows the input of a checkbox of the first cell, and keeps the own values of the rows', () => {
        const worksheet = build(
            { row: (y) => ['', y === 4, `c${y}`, ''] },
            { columns: [{}, { type: 'checkbox' }, {}, {}], textOverflow: true, mergeCells: { B5: [2, 2001] } }
        );

        worksheet.scrollToRow(1500);

        const part = td(worksheet, 1, 1480);
        expect(part.querySelector('input')).to.not.equal(null);
        expect(worksheet.getValueFromCoords(1, 1480)).to.equal(false);
        expect(worksheet.options.data[4]).to.equal(undefined);
    });
});

describe('The checkbox or radio of a merged range whose first cell has no place in the window (issue #332)', () => {
    for (const type of ['checkbox', 'radio'] as const) {
        for (const value of [true, false]) {
            it(`shows a ${type} that is ${value ? '' : 'not '}checked and disabled while the first row is above the window`, () => {
                const worksheet = build({ row: (y) => ['', y === 4 && value, '', ''] }, { columns: [{}, { type }, {}, {}] });
                worksheet.scrollToRow(1500);
                const input = td(worksheet, 1, 1480).querySelector('input')!;
                expect([input.type, input.checked, input.disabled, input.getAttribute('aria-label')]).to.eql([type, value, true, 'B5']);

                // Space changes no cell, and not the covered one
                worksheet.updateSelectionFromCoords(1, 1480, 1, 1480);
                worksheet.editor.setCheckRadioValue();
                expect(worksheet.getValueFromCoords(1, 1480)).to.equal(false);
                expect(td(worksheet, 1, 1480).querySelector('input')!.checked).to.equal(value);
            });
        }

        it(`shows a ${type} that is disabled while the first column is outside the column window`, () => {
            const columns = Array.from({ length: 200 }, () => ({ type, width: 100 }));
            const worksheet = build(
                { row: (y) => Array.from({ length: 200 }, (_, x) => x === 1 && y === 4), columnWindow: true },
                { columns, mergeCells: { B5: [180, 1] } }
            );
            const shown = () => worksheet.rows[4].element.querySelector<HTMLInputElement>('td[data-merged] input')!;
            expect([shown().checked, shown().disabled]).to.eql([true, false]);
            worksheet.scrollToColumn(150);
            expect(worksheet.records[4][1]).to.equal(undefined);
            expect([shown().checked, shown().disabled, shown().getAttribute('aria-label')]).to.eql([true, true, 'B5']);
        });

        it(`gives the covered ${type} cells their own inputs again after the range goes`, () => {
            const worksheet = build({ row: () => ['', false, '', ''] }, { columns: [{}, { type }, {}, {}] });
            worksheet.scrollToRow(1500);
            worksheet.removeMerge('B5');
            td(worksheet, 1, 1480).querySelector('input')!.click();
            expect(worksheet.getValueFromCoords(1, 1480)).to.equal(true);
        });
    }

    it('is checked when a cell that the range covers is checked too', () => {
        const worksheet = build({ row: (y) => ['', y === 2 || y === 3, '', ''] }, { columns: [{}, { type: 'radio' }, {}, {}], mergeCells: { B3: [1, 3] } });
        expect(worksheet.getValue('B3')).to.equal(true);
        expect(td(worksheet, 1, 2).querySelector('input')!.checked).to.equal(true);
    });

    it('stays checked when the covered rows come in the window in several steps', async () => {
        const columns: Jspreadsheet.Column[] = [{ type: 'radio' }, {}, {}, {}];
        const first = build({ row: (y) => [y < 500, '', '', ''] }, { columns, mergeCells: { A1: [1, 500] } });
        for (const y of [0, 30, 150, 0]) {
            first.scrollToRow(y);
            await new Promise((resolve) => setTimeout(resolve));
            expect(first.getValue('A1')).to.equal(true);
            expect(td(first, 0, 0).querySelector('input')!.checked).to.equal(true);
            expect(Object.values(first.options.data!).filter((row) => (row as unknown[])[0] === true).length).to.equal(1);
        }
        root.innerHTML = '';
        const second = build({ row: (y) => [y === 0 || y === 505, '', '', ''] }, { columns, freezeRows: 2, mergeCells: { A500: [1, 20] } });
        for (const y of [0, 500, 1400, 0]) {
            second.scrollToRow(y);
            expect(second.getValue('A1')).to.equal(true);
            expect(td(second, 0, 0).querySelector('input')!.checked).to.equal(true);
        }
    });

    it('is checked above the window when the covered rows of the window are checked too', () => {
        for (const isChecked of [(y: number) => y < 5000, (y: number) => y === 0 || y === 2050]) {
            const worksheet = build(
                { count: 6000, row: (y) => [isChecked(y), '', '', ''] },
                { columns: [{ type: 'radio' }, {}, {}, {}], mergeCells: { A1: [1, 5000] } }
            );
            for (const y of [2000, 3000, 2000]) {
                worksheet.scrollToRow(y);
                expect(worksheet.tbody.querySelector<HTMLInputElement>('input.jss_outside')!.checked).to.equal(true);
            }
            root.innerHTML = '';
        }
    });

    it('is unchecked when a row with a checked radio comes into the window', () => {
        const worksheet = build(
            { row: (y) => ['', y === 4 || y === 1480, '', ''] },
            { columns: [{}, { type: 'radio' }, {}, {}], mergeCells: { B5: [1, 1470] } }
        );
        worksheet.scrollToRow(1400);
        const moved = () => worksheet.tbody.querySelector<HTMLInputElement>('input.jss_outside')!;
        expect(moved().checked).to.equal(true);
        worksheet.scrollToRow(1470);
        expect(td(worksheet, 1, 1480).querySelector('input')!.checked).to.equal(true);
        expect(moved()?.checked ?? false).to.equal(false);
    });

    it('scrolls a radio column whose cells show a text in place of the input', () => {
        const render = (cell: HTMLTableCellElement, value: unknown) => {
            cell.textContent = value === true ? 'yes' : 'no';
        };
        const worksheet = build({ row: (y) => ['', y === 8 || y === 22, '', ''] }, { columns: [{}, { type: 'radio', render }, {}, {}] });
        for (const y of [10, 20, 30]) {
            worksheet.scrollToRow(y);
            expect(td(worksheet, 1, y).textContent).to.equal('no');
        }
    });

    it('is unchecked when another radio of the column is checked', () => {
        const worksheet = build({ row: (y) => ['', y === 4, '', ''] }, { columns: [{}, { type: 'radio' }, {}, {}], mergeCells: { B5: [1, 1480] } });
        worksheet.scrollToRow(1480);
        const moved = () => worksheet.tbody.querySelector<HTMLInputElement>('input.jss_outside')!;
        expect(moved().checked).to.equal(true);
        worksheet.setValue('B1490', true);
        expect(moved().checked).to.equal(false);
        expect(td(worksheet, 1, 1489).querySelector('input')!.checked).to.equal(true);
    });

    for (const type of ['checkbox', 'radio'] as const) {
        it(`keeps the state of a ${type} when a handler refuses a click`, () => {
            const worksheet = build(
                { row: (y) => ['', y === 4, '', ''] },
                { columns: [{}, { type }, {}, {}], mergeCells: { B5: [1, 1480] } },
                { onbeforechange: () => false }
            );
            worksheet.scrollToRow(1480);
            const other = td(worksheet, 1, 1489).querySelector('input')!;
            other.click();
            expect(other.checked).to.equal(false);
            expect(worksheet.tbody.querySelector<HTMLInputElement>('input.jss_outside')!.checked).to.equal(true);

            // The cell of a range whose first row is only hidden
            worksheet.scrollToRow(0);
            worksheet.hideRow(4);
            const shown = worksheet.tbody.querySelector<HTMLInputElement>('td[data-merged] input')!;
            expect([shown.checked, shown.disabled]).to.eql([true, false]);
            shown.click();
            expect(shown.checked).to.equal(true);
        });
    }

    it('has the name of a label that the render function makes with the HTML of the cell', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    rowSource: { count: 6000, buffer: 5, row: (y) => [`a${y}`, y === 1] },
                    columns: [
                        {},
                        {
                            type: 'checkbox',
                            render: (cell) => {
                                if (!cell.querySelector('label')) {
                                    cell.innerHTML = `<label>${cell.innerHTML} Paid</label>`;
                                }
                            },
                        },
                    ],
                    tableOverflow: true,
                    mergeCells: { B2: [1, 5000] },
                },
            ],
        });
        worksheet.scrollToRow(4000);
        const shown = worksheet.tbody.querySelector('input.jss_outside')!;
        expect(shown.parentElement!.textContent!.trim()).to.equal('Paid');
        expect(shown.hasAttribute('aria-label')).to.equal(false);
    });
});
