import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

// jsdom has no layout, so the view has a width of 1 pixel, and the column window holds the column at the left edge of
// the view and the buffer. The worksheet has 200 columns of 100 pixels.
const columnCount = 200;

function build(
    source: Partial<Jspreadsheet.RowSource> = {},
    options: Partial<Jspreadsheet.WorksheetOptions> = {},
    spreadsheet: Partial<Jspreadsheet.SpreadsheetOptions> = {}
) {
    const calls: { y: number; columns?: number[] }[] = [];
    const [worksheet] = jspreadsheet(root, {
        worksheets: [
            {
                minDimensions: [columnCount, 1],
                tableOverflow: true,
                rowSource: {
                    count: 1000,
                    buffer: 5,
                    columnWindow: true,
                    row: (y, columns) => {
                        calls.push({ y, columns: columns && [...columns] });
                        const values: Jspreadsheet.CellValue[] = [];
                        for (const x of columns || Array.from({ length: columnCount }, (_, i) => i)) {
                            values[x] = `${x}:${y}`;
                        }
                        return values;
                    },
                    ...source,
                },
                ...options,
            },
        ],
        ...spreadsheet,
    });
    return { worksheet, calls };
}

/** The row of the source where column 0 has the value red. */
function redFirst(y: number, columns?: number[]) {
    const values: Jspreadsheet.CellValue[] = [];
    for (const x of columns || range(0, columnCount - 1)) {
        values[x] = x === 0 ? 'red' : `${x}:${y}`;
    }
    return values;
}

/** The columns with a cell in row y, in the order of the table. */
function cellColumns(worksheet: Worksheet, y: number) {
    return Array.from(worksheet.rows[y].element.querySelectorAll('td[data-x]')).map((td) => Number(td.getAttribute('data-x')));
}

/** The columns with a header, in the order of the table. */
function headerColumns(worksheet: Worksheet) {
    return Array.from(worksheet.headerContainer.querySelectorAll('td[data-x]')).map((td) => Number(td.getAttribute('data-x')));
}

function range(from: number, to: number) {
    return Array.from({ length: to - from + 1 }, (_, i) => from + i);
}

function key(keyCode: number, name: string) {
    document.dispatchEvent(new KeyboardEvent('keydown', { key: name, keyCode, which: keyCode, bubbles: true }));
}

describe('The column window of the row source mode', () => {
    it('moves the window to a column over rows of the window without a row record', () => {
        const { worksheet } = build({ runs: [{ first: 2, last: 900, hidden: true }] });

        worksheet.scrollToColumn(150);

        expect(worksheet.records[5]).to.equal(undefined);
        expect(worksheet.records[1][150].element.textContent).to.equal('150:1');
        expect(worksheet.records[1][5]).to.equal(undefined);
    });

    it('makes cells only for the columns of the window, and asks the row source only for these columns', () => {
        const { worksheet, calls } = build();

        expect(worksheet.columnWindow()).to.eql([0, 10]);
        expect(cellColumns(worksheet, 0)).to.eql(range(0, 10));
        expect(headerColumns(worksheet)).to.eql(range(0, 10));
        expect(worksheet.headers.length).to.equal(columnCount);
        expect(worksheet.records[0][50]).to.equal(undefined);
        expect(calls[0].columns).to.eql(range(0, 10));
        expect(worksheet.getValueFromCoords(3, 2)).to.equal('3:2');

        // Two spacer cells give the row the width of all columns
        const spacers = worksheet.colgroupContainer.querySelectorAll('col.jss_colspacer');
        expect(spacers.length).to.equal(2);
        expect(Number(spacers[0].getAttribute('width')) + Number(spacers[1].getAttribute('width'))).to.equal((columnCount - 11) * 100);
        expect(worksheet.rows[0].element.querySelectorAll('td.jss_colspacer').length).to.equal(2);
    });

    it('moves the window to a column, and gives the new columns to oncolumnwindow and oncolumnsattached', () => {
        const windows: number[][] = [];
        const attachedRanges: [number, number][][] = [];
        const { worksheet, calls } = build(
            {},
            {},
            {
                oncolumnwindow: (instance, from, to, first, last) => windows.push([from, to, first, last]),
                oncolumnsattached: (instance, ranges, rows) => attachedRanges.push([...ranges, ...rows]),
            }
        );
        calls.length = 0;
        windows.length = 0;
        attachedRanges.length = 0;

        worksheet.scrollToColumn(150);

        // A column wider than the view goes to the left edge of the view
        expect(worksheet.columnWindow()).to.eql([140, 160]);
        expect(windows).to.eql([[140, 160, 150, 150]]);
        expect(attachedRanges).to.eql([
            [
                [140, 160],
                [0, 5],
            ],
        ]);
        expect(cellColumns(worksheet, 3)).to.eql(range(140, 160));
        expect(headerColumns(worksheet)).to.eql(range(140, 160));
        expect(calls.map((call) => call.columns)).to.eql(range(0, 5).map(() => range(140, 160)));
        expect(worksheet.getValueFromCoords(150, 3)).to.equal('150:3');
        expect(worksheet.records[3][5]).to.equal(undefined);

        // getData gives empty values for the columns without a cell
        const row = worksheet.getData()[3];
        expect(row.length).to.equal(columnCount);
        expect(row[5]).to.equal('');
        expect(row[150]).to.equal('150:3');

        // A column that shows does not move the window
        worksheet.scrollToColumn(150);
        expect(windows.length).to.equal(1);
    });

    it('gives the rows that a scroll attaches the values of the columns of the window', () => {
        const { worksheet } = build({}, { freezeColumns: 1 });
        worksheet.scrollToColumn(150);

        worksheet.scrollToRow(500);

        const record = worksheet.records[500];
        expect(record[0].element.textContent).to.equal('0:500');
        expect(record[150].element.textContent).to.equal('150:500');
        expect(worksheet.options.data[500][150]).to.equal('150:500');
        expect(record[5]).to.equal(undefined);
    });

    it('attaches rows on a scroll when a column outside the window is hidden', () => {
        const { worksheet } = build({}, { freezeColumns: 1 });
        worksheet.hideColumn(3);
        worksheet.scrollToColumn(150);

        worksheet.scrollToRow(500);

        expect(worksheet.records[500][150].element.textContent).to.equal('150:500');
        expect(worksheet.records[500][3]).to.equal(undefined);
    });

    it('keeps the frozen columns in each row', () => {
        const { worksheet } = build({}, { freezeColumns: 2 });

        worksheet.scrollToColumn(100);

        const [from, to] = worksheet.columnWindow()!;
        expect(from).to.be.above(2);
        expect(cellColumns(worksheet, 0)).to.eql([0, 1, ...range(from, to)]);
        expect(headerColumns(worksheet)).to.eql([0, 1, ...range(from, to)]);
        expect(worksheet.getValueFromCoords(1, 0)).to.equal('1:0');
    });

    it('keeps a change of a cell of the window, and ignores a change of a cell outside it', () => {
        const { worksheet } = build();

        worksheet.setValueFromCoords(2, 1, 'changed');
        worksheet.setValueFromCoords(100, 1, 'outside');

        expect(worksheet.getValueFromCoords(2, 1)).to.equal('changed');
        expect(worksheet.records[1][100]).to.equal(undefined);
        expect(worksheet.getData()[1][100]).to.equal('');
    });

    it('gives the selection classes to the cells that the window adds, and leaves out the other cells in getSelected', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(2, 1, 150, 2);

        expect(worksheet.getSelected().length).to.equal(2 * 9);
        expect(worksheet.getSelected(true).length).to.equal(2 * 149);

        worksheet.scrollToColumn(150);
        expect(worksheet.records[1][148].element.classList.contains('highlight')).to.equal(true);
        expect(worksheet.records[1][150].element.classList.contains('highlight-right')).to.equal(true);
        expect(worksheet.records[1][155].element.classList.contains('highlight')).to.equal(false);
        expect(worksheet.headers[148].classList.contains('selected')).to.equal(true);
    });

    it('scrolls the window with the arrow keys, and gives the tab stop to the selected cell', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(10, 1, 10, 1);

        key(39, 'ArrowRight');

        expect(worksheet.selection.range).to.eql([11, 1, 11, 1]);
        expect(worksheet.columnWindow()![1]).to.be.at.least(11);
        const cell = worksheet.records[1][11].element;
        expect(cell.classList.contains('highlight-selected')).to.equal(true);
        expect(cell.tabIndex).to.equal(0);

        key(35, 'End');
        expect(worksheet.selection.range![0]).to.equal(columnCount - 1);
        expect(worksheet.columnWindow()![1]).to.equal(columnCount - 1);
        expect(worksheet.records[1][columnCount - 1].element.tabIndex).to.equal(0);
    });

    it('starts the window at the first cell of a merged range left of it, or shows the text of a range that starts further left', () => {
        const { worksheet } = build();
        worksheet.setMerge('C3', 50, 2);

        worksheet.scrollToColumn(60);

        // The range from column 2 is 48 columns left of the window, so the window starts at its first cell
        const [from] = worksheet.columnWindow()!;
        expect(from).to.equal(2);
        expect(worksheet.records[2][2].element.getAttribute('colspan')).to.equal('50');

        worksheet.setMerge('A5', 150, 1);
        worksheet.scrollToColumn(145);

        // The range from column 0 is 135 columns left of the window: its part in the window merges, and shows its text
        const [start] = worksheet.columnWindow()!;
        expect(start).to.equal(135);
        const cell = worksheet.records[4][135].element;
        expect(cell.getAttribute('colspan')).to.equal('15');
        expect(cell.textContent).to.equal('0:4');
        expect(worksheet.getValueFromCoords(135, 4)).to.equal('135:4');

        // The cell shows its own value when the range goes
        worksheet.removeMerge('A5');
        expect(worksheet.records[4][135].element.textContent).to.equal('135:4');
    });

    it('gives a cell that shows the text of a merged range the wrap of the first column of the range (issue #211)', () => {
        const { worksheet } = build({}, { columns: [{ wordWrap: true }] });
        worksheet.setMerge('A5', 150, 1);
        worksheet.scrollToColumn(145);

        // Column 0 wraps and column 135 does not, so the cell that shows the text of column 0 wraps
        const cell = worksheet.records[4][135].element;
        expect(cell.textContent).to.equal('0:4');
        expect(cell.style.whiteSpace).to.equal('pre-wrap');

        // The cell gets the wrap of its own column again when the range goes
        worksheet.removeMerge('A5');
        expect(cell.textContent).to.equal('135:4');
        expect(cell.style.whiteSpace).to.equal('');
    });

    it('gives a cell that shows a long text of a merged range the wrap of the long text, and takes it away again (issue #211)', () => {
        const long = 'x'.repeat(250);
        const { worksheet } = build({
            row: (y, columns) => {
                const values: Jspreadsheet.CellValue[] = [];
                for (const x of columns || range(0, columnCount - 1)) {
                    values[x] = x === 0 ? long : `${x}:${y}`;
                }
                return values;
            },
        });
        worksheet.setMerge('A5', 150, 1);
        worksheet.scrollToColumn(145);

        const cell = worksheet.records[4][135].element;
        expect(cell.textContent).to.equal(long);
        expect(cell.style.whiteSpace).to.equal('pre-wrap');

        // A change of the cell keeps the text of the range and its wrap
        worksheet.setValueFromCoords(135, 4, 'short');
        expect(cell.textContent).to.equal(long);
        expect(cell.style.whiteSpace).to.equal('pre-wrap');

        worksheet.removeMerge('A5');
        expect(cell.textContent).to.equal('short');
        expect(cell.style.whiteSpace).to.equal('');
    });

    it('gives the cell its own white-space again when the range goes, also from setStyle on a dropdown cell (issue #211)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { wordWrap: true };
        columns[135] = { type: 'dropdown', source: ['a'] };
        const { worksheet } = build({}, { columns });
        worksheet.scrollToColumn(145);
        // The dropdown cell has a white-space from setStyle, which showValue does not set again
        worksheet.setStyle('EF5', 'white-space', 'nowrap');
        worksheet.setMerge('A5', 150, 1);

        const cell = worksheet.records[4][135].element;
        expect(cell.textContent).to.equal('0:4');
        expect(cell.style.whiteSpace).to.equal('pre-wrap');

        worksheet.removeMerge('A5');
        expect(cell.style.whiteSpace).to.equal('nowrap');
        expect(worksheet.getStyle('EF5')).to.include('white-space: nowrap');
    });

    it('gives a calendar cell that showed the text of a merged range its own wrap again (issue #211)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { wordWrap: true };
        columns[136] = { type: 'calendar' };
        const { worksheet } = build({}, { columns });
        worksheet.setMerge('A5', 150, 1);
        worksheet.scrollToColumn(146);

        const [from] = worksheet.columnWindow()!;
        expect(from).to.equal(136);
        const cell = worksheet.records[4][136].element;
        expect(cell.style.whiteSpace).to.equal('pre-wrap');

        worksheet.removeMerge('A5');
        expect(cell.style.whiteSpace).to.equal('');
    });

    it('gives a cell that shows the text of a merged range the alignment and the color of the first column, and its own again when the range goes (issue #246)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { align: 'left', type: 'color' };
        const { worksheet } = build({ row: redFirst }, { columns });
        worksheet.setMerge('A5', 150, 1);
        worksheet.scrollToColumn(145);

        const cell = worksheet.records[4][135].element;
        expect(cell.textContent).to.equal('red');
        expect(cell.style.textAlign).to.equal('left');
        expect(cell.style.color).to.equal('red');

        worksheet.removeMerge('A5');
        expect(cell.textContent).to.equal('135:4');
        expect(cell.style.textAlign).to.equal('center');
        expect(cell.style.color).to.equal('');
    });

    it('gives a cell that shows the text of a merged range the options of the next column when the first column is hidden (issue #257)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { type: 'hidden' };
        columns[1] = { type: 'color', align: 'left' };
        const { worksheet } = build({ row: redFirst }, { columns });
        worksheet.setMerge('A5', 150, 1);
        const first = worksheet.records[4][0].element;
        expect(first.style.textAlign).to.equal('left');
        expect(first.style.color).to.equal('red');

        worksheet.scrollToColumn(145);
        const cell = worksheet.records[4][135].element;
        expect(cell.textContent).to.equal('red');
        expect(cell.style.textAlign).to.equal('left');
        expect(cell.style.color).to.equal('red');
        expect(worksheet.cells.getColumnIndex(0, 4)).to.equal(1);
        expect(worksheet.cells.getColumnIndex(0, 5)).to.equal(0);

        worksheet.removeMerge('A5');
        expect(cell.textContent).to.equal('135:4');
        expect(cell.style.textAlign).to.equal('center');
        expect(cell.style.color).to.equal('');
        expect(worksheet.cells.getColumnIndex(0, 4)).to.equal(0);
    });

    for (const columnWindow of [true, false]) {
        it(`gives a first cell in a hidden column its own column again when its merged range goes, with columnWindow ${columnWindow} (issue #257)`, () => {
            const columns: Jspreadsheet.Column[] = [];
            columns[0] = { type: 'hidden' };
            columns[1] = { readOnly: true, align: 'left' };
            const { worksheet } = build({ columnWindow }, { columns });
            const cell = () => worksheet.records[4][0].element;

            for (const remove of [() => worksheet.removeMerge('A5'), () => worksheet.replaceMerges({}), () => worksheet.destroyMerge()]) {
                worksheet.setMerge('A5', 3, 1);
                expect(worksheet.isReadOnly('A5')).to.equal(true);
                expect(cell().style.textAlign).to.equal('left');

                remove();
                expect(worksheet.cells.getColumnIndex(0, 4)).to.equal(0);
                expect(worksheet.isReadOnly('A5')).to.equal(false);
                expect(cell().style.textAlign).to.equal('center');
                worksheet.setValue('A5', 'new');
                expect(worksheet.getValue('A5')).to.equal('new');
            }
        });
    }

    it('keeps the alignment from setStyle when the columns have the same alignment, and gives back the color from setStyle (issue #246)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { type: 'color' };
        const { worksheet } = build({ row: redFirst }, { columns });
        worksheet.scrollToColumn(145);
        worksheet.setStyle('EF5', 'text-align', 'right');
        worksheet.setStyle('EF5', 'color', 'blue');
        worksheet.setMerge('A5', 150, 1);

        const cell = worksheet.records[4][135].element;
        expect(cell.textContent).to.equal('red');
        expect(cell.style.textAlign).to.equal('right');
        expect(cell.style.color).to.equal('red');

        worksheet.removeMerge('A5');
        expect(cell.style.textAlign).to.equal('right');
        expect(cell.style.color).to.equal('blue');
    });

    it('keeps the alignment and the color from a setStyle while the cell shows the text of a merged range (issue #246)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { align: 'left', type: 'color' };
        const { worksheet } = build({ row: redFirst }, { columns });
        worksheet.setMerge('A5', 150, 1);
        worksheet.scrollToColumn(145);
        worksheet.setStyle('EF5', 'text-align', 'right');
        worksheet.setStyle('EF5', 'color', 'blue');

        worksheet.removeMerge('A5');

        const cell = worksheet.records[4][135].element;
        expect(cell.textContent).to.equal('135:4');
        expect(cell.style.textAlign).to.equal('right');
        expect(cell.style.color).to.equal('blue');
    });

    it('keeps a value from setStyle that is the same as the value of the first column (issue #246)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { type: 'color' };
        const { worksheet } = build({ row: redFirst }, { columns });
        worksheet.scrollToColumn(145);
        worksheet.setStyle('EF5', 'color', 'blue');
        worksheet.setMerge('A5', 150, 1);
        worksheet.setStyle('EF5', 'color', 'green');
        worksheet.setStyle('EF5', 'color', 'red');

        const cell = worksheet.records[4][135].element;
        expect(cell.style.color).to.equal('red');

        worksheet.removeMerge('A5');
        expect(cell.textContent).to.equal('135:4');
        expect(cell.style.color).to.equal('red');
    });

    it('gives the cell its own color after the undo of a setStyle while the cell shows the text of a merged range (issue #246)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { align: 'left', type: 'color' };
        const { worksheet } = build({ row: redFirst }, { columns });
        worksheet.setMerge('A5', 150, 1);
        worksheet.scrollToColumn(145);
        worksheet.setStyle('EF5', 'color', 'blue');
        worksheet.undo();

        worksheet.removeMerge('A5');
        const cell = worksheet.records[4][135].element;
        expect(cell.style.color).to.equal('');
        expect(worksheet.getStyle('EF5', 'color')).to.equal('');
    });

    it('keeps a resetStyle while the cell shows the text of a merged range (issue #246)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { type: 'color', render: 'square' };
        const { worksheet } = build({ row: redFirst }, { columns });
        worksheet.scrollToColumn(145);
        worksheet.setStyle('EF5', 'color', 'blue');
        worksheet.setMerge('A5', 150, 1);
        worksheet.resetStyle({ EF5: '' });

        worksheet.removeMerge('A5');
        expect(worksheet.records[4][135].element.style.color).to.equal('');
    });

    it('keeps a pasted style while the cell shows the text of a merged range, and gives back its own style on undo (issue #246)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { align: 'left', type: 'color' };
        const { worksheet } = build({ row: redFirst }, { columns });
        worksheet.setMerge('A5', 150, 1);
        worksheet.scrollToColumn(145);
        worksheet.clipboard.keep('x', ['text-align: left; color: red;']);
        worksheet.paste(135, 4, 'x');

        const cell = worksheet.records[4][135].element;
        worksheet.removeMerge('A5');
        expect(cell.style.textAlign).to.equal('left');
        expect(cell.style.color).to.equal('red');

        worksheet.undo();
        worksheet.undo();
        expect(cell.textContent).to.equal('135:4');
        expect(cell.style.textAlign).to.equal('center');
        expect(cell.style.color).to.equal('');
    });

    it('gives the cell the style of the first column again when the merged ranges apply again, and the value from setStyle after (issue #246)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[0] = { align: 'left', type: 'color' };
        const { worksheet } = build({ row: redFirst }, { columns });
        worksheet.setMerge('A5', 150, 1);
        worksheet.scrollToColumn(145);
        worksheet.setStyle('EF5', 'text-align', 'right');
        worksheet.setStyle('EF5', 'color', 'blue');

        worksheet.setMerge('A3', 150, 1);
        const cell = worksheet.records[4][135].element;
        expect(cell.style.textAlign).to.equal('left');
        expect(cell.style.color).to.equal('red');

        worksheet.removeMerge('A5');
        expect(cell.style.textAlign).to.equal('right');
        expect(cell.style.color).to.equal('blue');
    });

    it('gives a cell of a color column no color while it shows the text of another column, and its color again after (issue #246)', () => {
        const columns: Jspreadsheet.Column[] = [];
        columns[135] = { type: 'color' };
        const { worksheet } = build({}, { columns });
        worksheet.scrollToColumn(145);
        worksheet.setValueFromCoords(135, 4, 'purple');
        const cell = worksheet.records[4][135].element;
        expect(cell.style.color).to.equal('purple');

        worksheet.setMerge('A5', 150, 1);
        expect(cell.textContent).to.equal('0:4');
        expect(cell.style.color).to.equal('');

        worksheet.removeMerge('A5');
        expect(cell.style.color).to.equal('purple');
    });

    it('reads the widths and the hidden columns again after setWidth, hideColumn and refreshColumns', () => {
        const { worksheet } = build();
        const spacerWidth = () => {
            const spacers = worksheet.colgroupContainer.querySelectorAll('col.jss_colspacer');
            return Number(spacers[0].getAttribute('width')) + Number(spacers[1].getAttribute('width'));
        };
        expect(spacerWidth()).to.equal(189 * 100);

        worksheet.setWidth(100, 300);
        expect(spacerWidth()).to.equal(188 * 100 + 300);

        worksheet.hideColumn(120);
        expect(spacerWidth()).to.equal(187 * 100 + 300);

        worksheet.showColumn(120);
        worksheet.cols[130].colElement.setAttribute('width', '50');
        worksheet.refreshColumns();
        expect(spacerWidth()).to.equal(187 * 100 + 300 + 50);
    });

    it('keeps the scroll area below maxScrollWidth, and maps a scroll position to a column in proportion', () => {
        const { worksheet } = build({ maxScrollWidth: 10000 });
        const spacers = worksheet.colgroupContainer.querySelectorAll('col.jss_colspacer');
        const width = () =>
            Number(spacers[0].getAttribute('width')) +
            Number(spacers[1].getAttribute('width')) +
            (worksheet.columnWindow()![1] - worksheet.columnWindow()![0] + 1) * 100;
        expect(width()).to.be.at.most(10000);

        worksheet.scrollToColumn(150);
        expect(worksheet.columnWindow()![0]).to.be.at.most(150);
        expect(worksheet.columnWindow()![1]).to.be.at.least(150);
        expect(width()).to.be.at.most(10000);
    });

    it('gives the focus of an open editor to the table when its column leaves the window', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(2, 1, 2, 1);
        worksheet.openEditor(worksheet.records[1][2].element);
        (worksheet.records[1][2].element.querySelector('textarea, input') as HTMLElement).focus();

        worksheet.scrollToColumn(150);

        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.records[1][2]).to.equal(undefined);
        expect(document.activeElement).to.equal(worksheet.table);
    });

    it('asks oneditordetach before the focus goes to the table when the column of the editor leaves the window', () => {
        const events: string[] = [];
        const { worksheet } = build(
            {},
            {},
            {
                oneditordetach: (instance, td, x, y) => {
                    events.push(`detach ${x},${y}`);
                    return true;
                },
                oneditionend: (instance, td, x, y, value, save) => {
                    events.push(`end ${x},${y} ${save}`);
                },
                onchange: (instance, td, x, y) => {
                    events.push(`change ${x},${y}`);
                },
            }
        );
        worksheet.updateSelectionFromCoords(2, 1, 2, 1);
        worksheet.openEditor(worksheet.records[1][2].element);
        const input = worksheet.records[1][2].element.querySelector('textarea, input') as HTMLTextAreaElement;
        input.value = 'typed';
        // The editor input has the focus, so the move of the focus to the table must not save the edit
        input.focus();

        worksheet.scrollToColumn(150);

        expect(worksheet.editor.isOpen()).to.equal(false);
        // No change event: the edit is not saved
        expect(events).to.eql(['detach 2,1', 'end 2,1 false']);
        expect(document.activeElement).to.equal(worksheet.table);
    });

    it('stops the text of a new cell at a right neighbour with a value when textOverflow is on', () => {
        const { worksheet } = build({}, { textOverflow: true });

        worksheet.scrollToColumn(150);
        // The window moves left, so the new cells come before the cells that it kept, from column 140
        worksheet.scrollToColumn(135);

        const [from] = worksheet.columnWindow()!;
        expect(from).to.equal(125);
        for (let x = from; x < 140; x++) {
            expect(worksheet.records[2][x].element.style.overflow, `column ${x}`).to.equal('hidden');
        }
    });

    it('turns off the nested headers', () => {
        const { worksheet } = build({}, { nestedHeaders: [[{ title: 'All', colspan: columnCount }]] });

        expect(worksheet.options.nestedHeaders).to.equal(undefined);
        expect(worksheet.thead.querySelectorAll('tr').length).to.equal(1);
    });

    it('reads the comments, styles and data of the window, and sets the style, comments and read-only state of its cells', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(0, 0, columnCount - 1, 3);

        worksheet.setStyle({ B2: 'color: red', EA2: 'color: blue' });
        worksheet.setComments({ B2: 'note', EA2: 'far' });
        worksheet.setReadOnly('EA2', true);
        worksheet.setReadOnly('B2', true);

        expect(worksheet.getStyle('B2')).to.contain('color: red');
        expect(worksheet.getComments('B2')).to.equal('note');
        expect(worksheet.isReadOnly(1, 1)).to.equal(true);
        expect(Object.keys(worksheet.getStyle() as Record<string, string>)).to.not.contain('EA2');
        expect(Object.keys(worksheet.getComments() as Record<string, string>)).to.eql(['B2']);
        expect(worksheet.getColumnData(150, true).every((value) => value === '')).to.equal(true);
    });

    it('gives the row source only the columns of the window after resetRows, and renders the window again', () => {
        const { worksheet, calls } = build();
        worksheet.scrollToColumn(150);
        calls.length = 0;

        worksheet.resetRows({ count: 10 });

        expect(worksheet.columnWindow()).to.eql([140, 160]);
        expect(calls.length).to.be.above(0);
        for (const call of calls) {
            expect(call.columns).to.eql(range(140, 160));
        }
        expect(cellColumns(worksheet, 0)).to.eql(range(140, 160));
    });

    it('selects and edits the first cell of a merged range from each part of the range', () => {
        const { worksheet } = build({}, { freezeColumns: 2 });
        worksheet.setMerge('A3', 10, 1);

        // The part in the window of a range that crosses the edge of the frozen columns does not show a value
        const tail = worksheet.records[2][2].element;
        expect(tail.getAttribute('colspan')).to.equal('8');
        expect(tail.textContent).to.equal('');
        expect(worksheet.getValueFromCoords(2, 2)).to.equal('2:2');

        worksheet.updateSelectionFromCoords(2, 2, 2, 2);
        expect(worksheet.selection.range).to.eql([0, 2, 0, 2]);
        worksheet.openEditor(tail);
        expect(worksheet.editor.isOpen()).to.equal(true);
        expect([worksheet.editor.x, worksheet.editor.y]).to.eql([0, 2]);
        worksheet.closeEditor(worksheet.editor.cell!, false);

        // A range that starts more than 100 columns left of the window
        worksheet.setMerge('C5', 150, 1);
        worksheet.scrollToColumn(145);
        const [from] = worksheet.columnWindow()!;
        expect(from).to.equal(135);
        const part = worksheet.records[4][135].element;
        expect(part.textContent).to.equal('2:4');

        worksheet.updateSelectionFromCoords(135, 4, 135, 4);
        expect(worksheet.selection.range).to.eql([2, 4, 2, 4]);
        worksheet.openEditor(part);
        expect(worksheet.editor.isOpen()).to.equal(true);
        expect([worksheet.editor.x, worksheet.editor.y]).to.eql([2, 4]);
        expect(worksheet.editor.cell).to.equal(worksheet.records[4][2].element);
    });

    it('brings the selected cell into the window before F2, Space or a character opens the editor', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(10, 1, 10, 1);
        worksheet.scrollToColumn(150);
        expect(worksheet.records[1][10]).to.equal(undefined);

        key(113, 'F2');

        expect(worksheet.editor.isOpen()).to.equal(true);
        expect(worksheet.editor.cell).to.equal(worksheet.records[1][10].element);
        worksheet.closeEditor(worksheet.editor.cell!, false);

        worksheet.scrollToColumn(150);
        key(32, ' ');
        expect(worksheet.editor.isOpen()).to.equal(true);
        expect(worksheet.editor.cell).to.equal(worksheet.records[1][10].element);
        worksheet.closeEditor(worksheet.editor.cell!, false);

        // A row outside the window of rows
        worksheet.scrollToRow(900);
        expect(worksheet.records[1]).to.equal(undefined);
        key(65, 'a');
        expect(worksheet.editor.isOpen()).to.equal(true);
        expect(worksheet.editor.cell).to.equal(worksheet.records[1][10].element);
    });

    it('scrolls a column to the right edge of the row numbers and the frozen columns, which do not scroll away (issue #291)', () => {
        const { worksheet } = build({}, { freezeColumns: 2 });

        worksheet.scrollToColumn(50);
        expect(worksheet.content.scrollLeft).to.equal(4800);
        worksheet.scrollToColumn(2);
        expect(worksheet.content.scrollLeft).to.equal(0);

        // The window follows each pixel of the scroll. Column 14 is at the edge after 1,200 pixels.
        worksheet.content.scrollLeft = 1200;
        worksheet.content.dispatchEvent(new window.Event('scroll'));
        expect(worksheet.columnWindow()).to.eql([4, 24]);
    });

    it('renders the window again after a change of the zoom', () => {
        const { worksheet } = build();
        Object.defineProperty(worksheet.content, 'clientWidth', { configurable: true, get: () => 600 });
        worksheet.refreshColumns();
        const [, before] = worksheet.columnWindow()!;

        worksheet.setZoom(0.25);

        // At 25 %, the view holds four times as many columns
        const [, after] = worksheet.columnWindow()!;
        expect(after).to.be.above(before + 3);
    });

    it('keeps a selection of columns, rows or cells that starts in a merged range as the caller gives it', () => {
        const { worksheet } = build();
        worksheet.setMerge('A1', 2, 2);

        worksheet.updateSelectionFromCoords(1, null, 1, null);
        expect(worksheet.getSelectedColumns()).to.eql([1]);

        worksheet.updateSelectionFromCoords(null, 1, null, 1);
        expect(worksheet.getSelectedRows(true)).to.eql([1]);

        worksheet.updateSelectionFromCoords(1, 1, 3, 3);
        expect(worksheet.selection.range).to.eql([1, 1, 3, 3]);
    });

    it('keeps the text rule of a merged part after a change of its cell', () => {
        const { worksheet } = build({}, { freezeColumns: 2 });
        worksheet.setMerge('A3', 10, 1);
        const tail = () => worksheet.records[2][2].element.textContent;

        worksheet.setValueFromCoords(2, 2, 'X');
        expect(worksheet.getValueFromCoords(2, 2)).to.equal('X');
        expect(tail()).to.equal('');
        worksheet.undo();
        expect(tail()).to.equal('');
        worksheet.setRowData(2, ['r0', 'r1', 'r2']);
        expect(tail()).to.equal('');

        worksheet.setMerge('C5', 150, 1);
        worksheet.scrollToColumn(145);
        worksheet.setValueFromCoords(135, 4, 'Z');
        expect(worksheet.records[4][135].element.textContent).to.equal('2:4');
    });

    it('selects and edits the first cell of a merged range whose first row is far above the window (issue #290)', () => {
        const { worksheet } = build({ count: 5000 });
        worksheet.setMerge('A1', 2, 2000);
        worksheet.scrollToRow(1500);
        const cell = worksheet.records[1500][1].element;

        worksheet.updateSelectionFromCoords(1, 1500, 1, 1500);
        expect(worksheet.selection.range).to.eql([0, 0, 0, 0]);
        worksheet.resetRows();
        expect(worksheet.selection.range).to.eql([0, 0, 0, 0]);
        expect(worksheet.records[0]).to.equal(undefined);

        worksheet.openEditor(cell);
        expect([worksheet.editor.x, worksheet.editor.y]).to.eql([0, 0]);
        expect(worksheet.editor.cell).to.equal(worksheet.records[0][0].element);
    });

    it('shows the text of a merged range that starts above the window of rows and left of the window of columns (issue #290)', () => {
        const { worksheet, calls } = build({ count: 5000 }, { freezeColumns: 1 });
        worksheet.setMerge('A5', 10, 2000);
        worksheet.setMerge('L5', 150, 2000);
        worksheet.scrollToRow(1500);
        const [top] = worksheet.rowWindow()!;

        // The part in the frozen columns shows the text, and the part in the window shows none
        expect(worksheet.records[top][0].element.textContent).to.equal('0:4');
        expect(worksheet.records[top][1].element.textContent).to.equal('');
        expect(worksheet.records[top][1].element.colSpan).to.equal(9);

        worksheet.scrollToColumn(145);
        const [left] = worksheet.columnWindow()!;
        const part = worksheet.records[top][left].element;
        expect([part.textContent, part.rowSpan]).to.eql(['11:4', worksheet.rowWindow()![1] - top + 1]);
        expect(calls.some((call) => call.y === 4 && call.columns!.join() === '11')).to.equal(true);

        worksheet.scrollToColumn(180);
        expect(worksheet.records[top][worksheet.columnWindow()![0]].element.textContent).to.equal(`${worksheet.columnWindow()![0]}:${top}`);
    });

    it('shows no value in a part of one cell in the window of a range that starts in a frozen column', () => {
        const { worksheet } = build({}, { freezeColumns: 2 });
        worksheet.setMerge('B3', 2, 1);

        expect(worksheet.records[2][1].element.textContent).to.equal('1:2');
        expect(worksheet.records[2][2].element.textContent).to.equal('');
        worksheet.removeMerge('B3');
        expect(worksheet.records[2][2].element.textContent).to.equal('2:2');
    });

    it('does not clear the covered cell in the window with Delete on a range that starts in a frozen column', () => {
        const { worksheet } = build({}, { freezeColumns: 2 });
        worksheet.setMerge('A3', 10, 1);
        worksheet.updateSelectionFromCoords(0, 2, 0, 2);

        key(46, 'Delete');

        expect([worksheet.getValueFromCoords(0, 2), worksheet.getValueFromCoords(2, 2)]).to.eql(['', '2:2']);
    });

    it('keeps the editor of the first cell of a merged range open after a press on its part in the window', () => {
        const { worksheet } = build({}, { freezeColumns: 2 });
        worksheet.setMerge('A3', 10, 1);
        worksheet.updateSelectionFromCoords(0, 2, 0, 2);
        worksheet.openEditor(worksheet.records[2][0].element);

        worksheet.records[2][2].element.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, buttons: 1 }));

        expect(worksheet.editor.isOpen()).to.equal(true);
        expect([worksheet.editor.x, worksheet.editor.y]).to.eql([0, 2]);
    });

    it('keeps the input of a checkbox or radio cell that a merged part covers', () => {
        const columns = Array.from({ length: columnCount }, (_, x): Jspreadsheet.Column =>
            x === 2 || x === 135 ? { type: 'checkbox' } : x === 3 ? { type: 'radio' } : {}
        );
        const { worksheet } = build({}, { freezeColumns: 2, columns });
        worksheet.setMerge('A3', 10, 1);
        worksheet.setMerge('A4', 10, 1);
        expect(worksheet.records[2][2].element.textContent).to.equal('');

        worksheet.setValueFromCoords(2, 2, true);
        expect(worksheet.records[2][2].element.textContent).to.equal('');
        worksheet.removeMerge('A3');
        expect(worksheet.records[2][2].element.querySelector('input')!.checked).to.equal(true);

        worksheet.setMerge('C5', 150, 1);
        worksheet.scrollToColumn(145);
        worksheet.scrollToColumn(170);
        worksheet.scrollToColumn(150);
        expect(worksheet.records[3][150]).to.not.equal(undefined);
    });

    it('keeps the text rule of a merged part with a render of the column', () => {
        const render = (cell: HTMLTableCellElement, value: Jspreadsheet.CellValue | undefined) => {
            cell.textContent = `R(${value})`;
        };
        const columns = Array.from({ length: columnCount }, (): Jspreadsheet.Column => ({ render }));
        const { worksheet } = build({}, { freezeColumns: 2, columns });
        worksheet.setMerge('A3', 10, 1);
        worksheet.setValueFromCoords(2, 2, 'V');
        expect(worksheet.records[2][2].element.textContent).to.equal('');

        worksheet.setMerge('C5', 150, 1);
        worksheet.scrollToColumn(145);
        expect(worksheet.records[4][135].element.textContent).to.equal('R(2:4)');
        worksheet.setValueFromCoords(135, 4, 'V2');
        expect(worksheet.records[4][135].element.textContent).to.equal('R(2:4)');
    });

    it('builds the window again after setFreeze changes only the frozen columns', () => {
        const { worksheet } = build({}, { freezeColumns: 2 });

        worksheet.setFreeze(undefined, 4);
        expect(worksheet.columnWindow()![0]).to.equal(4);
        worksheet.scrollToColumn(100);
        expect(cellColumns(worksheet, 0).slice(0, 4)).to.eql([0, 1, 2, 3]);
        expect(headerColumns(worksheet).slice(0, 4)).to.eql([0, 1, 2, 3]);

        worksheet.setFreeze(undefined, 0);
        expect(cellColumns(worksheet, 0)[0]).to.be.above(50);
    });
});

describe('The formulas in the column window', () => {
    it('calculates a formula with the columns that came in with it, and again when a column that it names comes in', () => {
        const formulas: Record<number, string> = { 0: '=CV1+1', 99: '=CW2', 100: '=CV1' };
        const { worksheet } = build(
            {
                row: (y, columns) => {
                    const values: Jspreadsheet.CellValue[] = [];
                    for (const x of columns!) {
                        // The formulas are in the second row of the columns 99 and 100, and of the frozen column
                        values[x] = y === 1 && formulas[x] ? formulas[x] : x + y;
                    }
                    return values;
                },
            },
            { freezeColumns: 1 }
        );
        const text = (x: number) => worksheet.records[1][x].element.textContent;
        expect(text(0)).to.equal('1');
        worksheet.scrollToColumn(100);
        // CV1 is column 99 of the first row
        expect([text(0), text(99), text(100)]).to.eql(['100', '99', '99']);
        worksheet.scrollToColumn(1);
        expect(text(0)).to.equal('100');
    });
});
