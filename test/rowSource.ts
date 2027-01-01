// @ts-expect-error -- the tests have no types of Node.js
import { readFileSync } from 'node:fs';

import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

// jsdom has no layout, so the view has a height of 1 pixel, and the window holds the first rows and the buffer
function build(
    source: Partial<Jspreadsheet.RowSource> = {},
    options: Partial<Jspreadsheet.WorksheetOptions> = {},
    spreadsheet: Partial<Jspreadsheet.SpreadsheetOptions> = {}
) {
    const calls: number[] = [];
    const [worksheet] = jspreadsheet(root, {
        worksheets: [
            {
                minDimensions: [3, 1],
                tableOverflow: true,
                rowSource: {
                    count: 100000,
                    buffer: 20,
                    row: (y) => {
                        calls.push(y);
                        return [`a${y}`, `b${y}`, `c${y}`];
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

function attached(worksheet: Worksheet) {
    return Array.from(worksheet.tbody.querySelectorAll('tr[data-y]')).map((row) => Number(row.getAttribute('data-y')));
}

describe('The row source mode', () => {
    it('makes records only for the rows of the window, and gives the table the row count', () => {
        const { worksheet, calls } = build();

        expect(attached(worksheet)).to.eql(Array.from({ length: 21 }, (row, y) => y));
        expect(calls.length).to.equal(21);
        expect(worksheet.rows.length).to.equal(100000);
        expect(worksheet.records[50000]).to.equal(undefined);
        expect(worksheet.getValueFromCoords(1, 3)).to.equal('b3');
        expect(worksheet.table.getAttribute('aria-rowcount')).to.equal('100001');
        expect(worksheet.rows[3].element.getAttribute('aria-rowindex')).to.equal('5');
        expect(worksheet.rowWindow()).to.eql([0, 20]);
    });

    it('moves the window to a row, and gives the new rows to onrowwindow and onrowsattached', () => {
        const windows: number[][] = [];
        const attachedRanges: [number, number][][] = [];
        const { worksheet } = build(
            {},
            {},
            {
                onrowwindow: (instance, from, to) => windows.push([from, to]),
                onrowsattached: (instance, ranges) => attachedRanges.push(ranges),
            }
        );

        worksheet.scrollToRow(50000);

        expect(worksheet.rowWindow()![0]).to.be.at.most(50000);
        expect(worksheet.rowWindow()![1]).to.be.at.least(50000);
        expect(worksheet.getValueFromCoords(0, 50000)).to.equal('a50000');
        expect(worksheet.records[0]).to.equal(undefined);
        expect(windows[windows.length - 1]).to.eql(worksheet.rowWindow());
        expect(attachedRanges[attachedRanges.length - 1]).to.eql([worksheet.rowWindow()]);
    });

    it('keeps the frozen rows and merges the part of a range in the window', () => {
        const { worksheet } = build({}, { freezeRows: 2, mergeCells: { B5: [2, 3] } });

        expect(attached(worksheet).slice(0, 3)).to.eql([0, 1, 2]);
        expect(worksheet.getCell('B5').getAttribute('colspan')).to.equal('2');
        expect(worksheet.getCell('B5').getAttribute('rowspan')).to.equal('3');
        expect((worksheet.rows[5].element.children[3] as HTMLElement).style.display).to.equal('none');

        worksheet.scrollToRow(90000);
        expect(attached(worksheet).slice(0, 2)).to.eql([0, 1]);
        expect(worksheet.records[4]).to.equal(undefined);
        expect(worksheet.options.mergeCells).to.eql({});
        expect(worksheet.getMerge()).to.eql({ B5: [2, 3] });
    });

    it('moves the selection with the keys over hidden rows and merged ranges, also outside the window', () => {
        const { worksheet } = build({ runs: [{ first: 3, last: 9999, hidden: true }] }, { mergeCells: { A10001: [1, 3] } });
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);

        worksheet.down();
        expect(worksheet.selection.range).to.eql([0, 2, 0, 2]);
        worksheet.down();
        expect(worksheet.selection.range).to.eql([0, 10000, 0, 10000]);
        worksheet.down();
        expect(worksheet.selection.range).to.eql([0, 10003, 0, 10003]);
        worksheet.up();
        expect(worksheet.selection.range).to.eql([0, 10000, 0, 10000]);

        worksheet.down(false, true);
        expect(worksheet.selection.range).to.eql([0, 99999, 0, 99999]);
        expect(worksheet.records[99999][0].element.classList.contains('highlight-selected')).to.equal(true);
        expect(worksheet.selection.activeCell).to.equal(worksheet.records[99999][0].element);
    });

    it('grows a selection over the merged ranges of the source', () => {
        const { worksheet } = build({}, { mergeCells: { B50001: [2, 2] } });

        worksheet.updateSelectionFromCoords(0, 50000, 1, 50000);

        expect(worksheet.selection.bounds).to.eql([0, 50000, 2, 50001]);
    });

    it('leaves out the merged ranges of the options that do not fit, with a message on the console', () => {
        const errors: unknown[][] = [];
        const consoleError = console.error;
        console.error = (...args: unknown[]) => {
            errors.push(args);
        };
        try {
            const { worksheet } = build({}, { mergeCells: { A1: [2, 2], B2: [2, 2], C5: [2, 2], A10: [0, 2] } });

            // A span below 1 is 1, as in the other modes
            expect(worksheet.getMerge()).to.eql({ A1: [2, 2], A10: [1, 2] });
            expect(errors).to.have.length(1);
            expect(String(errors[0][0])).to.contain('B2, C5');
        } finally {
            console.error = consoleError;
        }
    });

    it('keeps the heights and the hidden rows in its layout', () => {
        const { worksheet } = build({ defaultHeight: 24 });

        worksheet.setHeight(2, 50);
        expect(worksheet.getHeight(2)).to.equal('50px');
        expect(worksheet.rows[2].element.style.height).to.equal('50px');
        expect(worksheet.getHeight(70000)).to.equal('24px');
        worksheet.undo();
        expect(worksheet.getHeight(2)).to.equal('24px');

        worksheet.hideRow(4);
        expect(worksheet.rows[4].element.style.display).to.equal('none');
        expect(worksheet.rowOffset(5)).to.equal(4 * 24);
        worksheet.showRow(4);
        expect(worksheet.rowOffset(5)).to.equal(5 * 24);
    });

    it('asks the height hook, and fits the rows again', () => {
        const heights: Record<number, number> = { 1: 40 };
        const { worksheet } = build({ defaultHeight: 20, height: (y) => heights[y] || 20 });

        expect(worksheet.rows[1].element.style.height).to.equal('40px');
        expect(worksheet.rowOffset(2)).to.equal(60);

        heights[1] = 70;
        worksheet.fitRows([1]);
        expect(worksheet.rowOffset(2)).to.equal(90);
    });

    it('makes rows again from the source with refreshRows and resetRows', () => {
        let prefix = 'a';
        const { worksheet } = build({ row: (y) => [`${prefix}${y}`, '', ''] });

        prefix = 'n';
        worksheet.refreshRows(2, 3);
        expect([worksheet.getValueFromCoords(0, 1), worksheet.getValueFromCoords(0, 2), worksheet.getValueFromCoords(0, 4)]).to.eql(['a1', 'n2', 'a4']);

        worksheet.updateSelectionFromCoords(0, 3, 0, 3);
        worksheet.resetRows({ count: 10, merges: { A1: [2, 2] } });
        expect(worksheet.rows.length).to.equal(10);
        expect(worksheet.getValueFromCoords(0, 4)).to.equal('n4');
        expect(worksheet.getCell('A1').getAttribute('rowspan')).to.equal('2');
        expect(worksheet.selection.range).to.eql([0, 3, 0, 3]);
        expect(worksheet.table.getAttribute('aria-rowcount')).to.equal('11');
    });

    it('does nothing for an insert, a delete, a move or a sort of rows or columns', () => {
        const { worksheet } = build();

        expect(worksheet.insertRow()).to.equal(false);
        expect(worksheet.deleteRow(0)).to.equal(false);
        expect(worksheet.insertColumn()).to.equal(false);
        expect(worksheet.deleteColumn(0)).to.equal(false);
        expect(worksheet.orderBy(0, 1)).to.equal(false);
        worksheet.moveRow(0, 2);
        worksheet.moveColumn(0, 2);

        expect(worksheet.getValueFromCoords(0, 0)).to.equal('a0');
        expect(worksheet.rows.length).to.equal(100000);
    });

    it('gives oncopy an empty text and the selected range, and copies the text of the handler', () => {
        const copies: unknown[][] = [];
        const { worksheet } = build(
            {},
            {},
            {
                oncopy: (instance, range, text) => {
                    copies.push([range, text]);
                    return 'from the application';
                },
            }
        );
        worksheet.updateSelectionFromCoords(0, 2, 1, 60000);
        // jsdom has no copy command
        const execCommand = document.execCommand;
        document.execCommand = () => true;
        try {
            worksheet.copy();
        } finally {
            document.execCommand = execCommand;
        }

        expect(copies).to.eql([[[0, 2, 1, 60000], '']]);
        expect(worksheet.clipboard.textarea.value).to.equal('from the application');
    });

    it('writes the value of a row in the window, and ignores a row outside it', () => {
        const { worksheet } = build();

        worksheet.setValueFromCoords(0, 3, 'new');
        worksheet.setValueFromCoords(0, 60000, 'ignored');

        expect(worksheet.getValueFromCoords(0, 3)).to.equal('new');
        expect(worksheet.records[60000]).to.equal(undefined);
    });

    it('detaches an open editor of a row that leaves the window', () => {
        const { worksheet } = build();
        const cell = worksheet.getCell('A2');
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLTextAreaElement).value = 'typed';

        worksheet.scrollToRow(80000);

        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.records[1]).to.equal(undefined);
    });

    it('gives the frozen columns of new rows their place after a horizontal scroll', () => {
        const { worksheet } = build({}, { freezeColumns: 1, columns: [{ width: 100 }] });
        Object.defineProperty(worksheet.content, 'scrollLeft', { value: 400, writable: true });
        worksheet.columns.updateFreezePosition();

        worksheet.scrollToRow(70000);

        const cell = worksheet.records[70000][0].element;
        expect(cell.classList.contains('jss_freezed')).to.equal(true);
        expect(cell.style.left).to.equal(worksheet.records[worksheet.rowWindow()![0]][0].element.style.left);
        expect(cell.style.left).to.not.equal('');
    });

    it('hides the cells of a hidden column in the rows that a scroll attaches, also after a hook removes their style', () => {
        const { worksheet } = build(
            {},
            {},
            {
                formatValue: (instance, x, y, value, cell) => {
                    if (cell && x === 1) {
                        cell.removeAttribute('style');
                    }
                },
            }
        );
        worksheet.hideColumn(1);

        worksheet.scrollToRow(70000);

        const record = worksheet.records[70000];
        expect(record[1].element.style.display).to.equal('none');
        expect(record[0].element.style.display).to.equal('');
        expect(record[2].element.textContent).to.equal('c70000');
    });

    it('gives the rows of overlapping runs their own heights, and splits a run for one row', () => {
        const { worksheet } = build({
            defaultHeight: 20,
            runs: [
                { first: 5, last: 10, height: 40 },
                { first: 8, last: 12, hidden: true },
                { first: 100, last: 50, height: 30 },
            ],
        });

        expect(worksheet.rowOffset(5)).to.equal(100);
        expect(worksheet.rowOffset(8)).to.equal(100 + 3 * 40);
        expect(worksheet.rowOffset(13)).to.equal(100 + 3 * 40);

        worksheet.showRow(10);
        expect(worksheet.rowOffset(11)).to.equal(100 + 3 * 40 + 20);
        worksheet.setHeight(6, 25);
        expect(worksheet.rowOffset(7)).to.equal(100 + 40 + 25);
        expect(worksheet.getHeight()).to.include.members(['40px', '25px']);
    });

    it('scales the scroll position above the largest scroll height', () => {
        const { worksheet } = build({ defaultHeight: 20, maxScrollHeight: 10000 });

        worksheet.scrollToRow(99999);

        expect(worksheet.content.scrollTop).to.be.at.most(10000);
        expect(worksheet.rowWindow()![1]).to.equal(99999);
        expect(worksheet.getValueFromCoords(0, 99999)).to.equal('a99999');
    });

    it('gives a far scroll a small window first, and all rows of the buffer after a short time', async () => {
        const { worksheet } = build({ buffer: 100, defaultHeight: 20 });
        Object.defineProperty(worksheet.content, 'scrollTop', { value: 20 * 50000, writable: true });

        worksheet.content.dispatchEvent(new window.Event('scroll'));
        const [from, to] = worksheet.rowWindow()!;
        expect(to - from).to.be.below(100);

        // The window fills 100 ms after the last far scroll
        await new Promise((resolve) => setTimeout(resolve, 150));
        const [fullFrom, fullTo] = worksheet.rowWindow()!;
        expect(fullTo - fullFrom).to.be.at.least(200);
    });

    it('renders the window when the view changes its size, and stops the observer with destroy', async () => {
        const observers: { callback: () => void; disconnected: boolean }[] = [];
        const original = (window as unknown as { ResizeObserver?: unknown }).ResizeObserver;
        const Observer = class {
            callback: () => void;
            disconnected = false;
            constructor(callback: () => void) {
                this.callback = callback;
                observers.push(this);
            }
            observe() {}
            disconnect() {
                this.disconnected = true;
            }
        };
        (globalThis as unknown as { ResizeObserver: unknown }).ResizeObserver = Observer;
        try {
            const windows: number[][] = [];
            const { worksheet } = build({}, {}, { onrowwindow: (instance, from, to) => windows.push([from, to]) });
            const observer = observers.find((item) => item.callback.toString().includes('render'))!;
            Object.defineProperty(worksheet.content, 'scrollTop', { value: 20 * 30000, writable: true });

            const before = windows.length;
            observer.callback();
            expect(windows.length).to.equal(before + 1);

            // The spreadsheet is in its element after its build
            await new Promise((resolve) => setTimeout(resolve));
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement);
            expect(observer.disconnected).to.equal(true);
        } finally {
            (globalThis as unknown as { ResizeObserver: unknown }).ResizeObserver = original;
        }
    });

    it('keeps the focus in the grid when the row of the focus leaves the window, and gives it back', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(0, 2, 0, 2);
        worksheet.getCell('A3').focus();

        worksheet.scrollToRow(60000);
        expect(document.activeElement).to.equal(worksheet.table);

        worksheet.scrollToRow(2);
        expect(document.activeElement).to.equal(worksheet.getCell('A3'));
    });

    it('starts the window at the first row of a merged range above it, and attaches the hidden rows of a range', () => {
        const { worksheet } = build({ runs: [{ first: 60011, last: 60012, hidden: true }] }, { mergeCells: { A59900: [1, 200], B60010: [1, 5] } });

        worksheet.scrollToRow(60005);

        // The window would start at row 59985, and the range starts at row 59899
        expect(worksheet.rowWindow()![0]).to.equal(59899);
        // The hidden rows 60011 and 60012 do not count
        expect(Number(worksheet.getCell('A59900').getAttribute('rowspan'))).to.equal(worksheet.rowWindow()![1] - 59899 + 1 - 2);
        expect(worksheet.rows[60010].element).to.not.equal(undefined);
        expect(worksheet.rows[60011].element.style.display).to.equal('none');
        expect(worksheet.getCell('B60010').getAttribute('rowspan')).to.equal('3');
    });

    it('keeps the first row after the frozen rows in the window when a frozen row is hidden, shown or gets another height', () => {
        const { worksheet } = build({}, { freezeRows: 2 });
        worksheet.scrollToRow(500);
        worksheet.scrollToRow(2);
        expect(worksheet.rowWindow()![0]).to.equal(2);

        worksheet.hideRow(1);
        expect(worksheet.rowWindow()![0]).to.equal(2);
        expect(worksheet.rows[2].element.isConnected).to.equal(true);

        worksheet.showRow(1);
        expect(worksheet.rowWindow()![0]).to.equal(2);

        worksheet.setHeight(1, 5);
        expect(worksheet.rowWindow()![0]).to.equal(2);
    });

    it('shows a new value of a merged range in the window when its frozen rows are hidden', () => {
        const { worksheet } = build({}, { freezeRows: 2, mergeCells: { B2: [2, 20000] } });
        worksheet.hideRow(1);
        worksheet.scrollToRow(10000);
        const from = worksheet.rowWindow()![0];
        expect(from).to.be.above(2);
        const first = worksheet.records[from][1].element;
        expect(first.textContent).to.equal('b1');
        worksheet.setValue('B2', 'new');
        expect(first.textContent).to.equal('new');
        worksheet.showRow(1);
        expect(worksheet.getCell('B2').textContent).to.equal('new');
    });

    it('has each row once after setFreeze gives fewer or more frozen rows', () => {
        const { worksheet } = build({}, { freezeRows: 3 });
        const first = () => Array.from(worksheet.tbody.querySelectorAll('tr[data-y]'), (row) => Number(row.getAttribute('data-y'))).slice(0, 5);

        worksheet.setFreeze(1);
        expect(first()).to.eql([0, 1, 2, 3, 4]);
        expect(Array.from(worksheet.tbody.querySelectorAll('.jss_frozen_row'), (row) => row.getAttribute('data-y'))).to.eql(['0']);

        worksheet.setFreeze(0);
        expect(first()).to.eql([0, 1, 2, 3, 4]);

        worksheet.setFreeze(2);
        expect(first()).to.eql([0, 1, 2, 3, 4]);
    });

    it('has the rows after the frozen rows when setFreeze changes their number and the content cannot scroll', () => {
        for (const rows of [3, 0, 1]) {
            const { worksheet } = build({ count: 8 }, { freezeRows: 3 });
            Object.defineProperty(worksheet.content, 'scrollTop', { get: () => 0, set() {} });
            worksheet.setFreeze(rows);
            const attached = Array.from(worksheet.tbody.querySelectorAll('tr[data-y]'), (row) => Number(row.getAttribute('data-y')));
            expect(attached).to.eql([0, 1, 2, 3, 4, 5, 6, 7]);
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('has no spacer between the frozen rows and the row after them when the browser rounds the scroll position', () => {
        const { worksheet } = build({}, { freezeRows: 3, mergeCells: { B1: [1, 1000] } });
        worksheet.resetRows();
        // With a zoom, the browser can give another position than the one that was set
        Object.defineProperty(worksheet.content, 'scrollTop', { get: () => 1, set() {} });
        worksheet.resetRows();

        const rows = Array.from(worksheet.tbody.rows).filter((row) => row.style.display !== 'none');
        const [from, to] = worksheet.rowWindow()!;
        expect(from).to.equal(3);
        expect(rows[3].getAttribute('data-y')).to.equal('3');
        // The merged range has all rows of the table, so no cell of the last row moves under another header
        expect(worksheet.getCell('B1').rowSpan).to.equal(to + 1);
    });

    it('replaces the merged ranges of the source with replaceMerges', () => {
        const { worksheet } = build({ runs: [{ first: 4, last: 4, hidden: true }] }, { mergeCells: { A2: [2, 2] } });

        expect(worksheet.replaceMerges({ B3: [1, 3] })).to.eql([]);

        expect(worksheet.getCell('A2').getAttribute('colspan')).to.equal(null);
        expect(worksheet.getCell('B3').getAttribute('rowspan')).to.equal('2');
        expect(worksheet.rows[4].element.style.display).to.equal('none');
    });

    it('turns off the options that read or change all rows', () => {
        const { worksheet } = build({}, { minSpareRows: 2, minSpareCols: 1, footers: [['=SUM(A1:A3)', '', '']], columnDrag: true, rowDrag: true });

        worksheet.setValueFromCoords(0, 3, 'x');

        expect(worksheet.options.minSpareRows).to.equal(0);
        expect(worksheet.options.selectionCopy).to.equal(false);
        expect(worksheet.options.columnDrag).to.equal(false);
        expect(worksheet.options.allowInsertRow).to.equal(false);
        expect(worksheet.tfoot ?? null).to.equal(null);
        expect(worksheet.headers.length).to.equal(3);
    });

    it('calculates a formula of the window, and drops the formula cells of rows that leave it', () => {
        const { worksheet } = build({ row: (y) => (y === 10 ? ['', '=A1*2', ''] : [y === 0 ? 5 : '', '', '']) }, { freezeRows: 1 });
        expect(worksheet.getValueFromCoords(1, 10, true)).to.equal('10');

        worksheet.scrollToRow(80000);
        expect(Object.keys(worksheet.formulas.chain)).to.eql([]);
        worksheet.setValueFromCoords(0, 0, 7);

        worksheet.scrollToRow(10);
        expect(worksheet.getValueFromCoords(1, 10, true)).to.equal('14');
    });

    it('pastes up to the last row, and gives the values of the window to a copy with returnData', () => {
        const { worksheet } = build({ count: 100 });
        worksheet.scrollToRow(99);

        worksheet.paste(0, 98, 'p\nq\nr');
        expect([worksheet.getValueFromCoords(0, 98), worksheet.getValueFromCoords(0, 99)]).to.eql(['p', 'q']);
        expect(worksheet.rows.length).to.equal(100);

        worksheet.updateSelectionFromCoords(0, 98, 1, 99);
        expect(worksheet.clipboard.copy(true, ',', true)).to.equal('p,b98\r\nq,b99\r\n');
        worksheet.download();
        worksheet.pointer.fillDown();
        expect(worksheet.getSelected().length).to.equal(4);
        worksheet.updateSelectionFromCoords(0, 2, 1, 60);
        expect(worksheet.getSelected().every(Boolean)).to.equal(true);
    });

    it('changes the frozen rows with setFreeze', () => {
        const { worksheet } = build();
        worksheet.scrollToRow(80000);

        worksheet.setFreeze(3);

        expect(attached(worksheet).slice(0, 3)).to.eql([0, 1, 2]);
        expect(worksheet.rows[2].element.classList.contains('jss_frozen_row')).to.equal(true);
        expect(worksheet.records[80000]).to.not.equal(undefined);
    });

    it('keeps the merged ranges of setMerge, removeMerge and destroyMerge when the window moves', () => {
        const { worksheet } = build({}, { mergeCells: { B5: [2, 2] } });

        worksheet.setMerge('A10', 2, 2);
        worksheet.removeMerge('B5');
        worksheet.scrollToRow(80000);
        worksheet.scrollToRow(0);

        expect(worksheet.getMerge()).to.eql({ A10: [2, 2] });
        expect(worksheet.getCell('B5').getAttribute('colspan')).to.equal(null);

        worksheet.destroyMerge();
        worksheet.scrollToRow(80000);
        worksheet.scrollToRow(0);
        expect(worksheet.getMerge()).to.eql({});
    });

    it('has one tab stop: the active cell, or the table while the active cell is outside the window', () => {
        const { worksheet } = build();
        const stops = () => Array.from(root.querySelectorAll('[tabindex="0"]')).filter((element) => worksheet.element.contains(element));

        worksheet.updateSelectionFromCoords(0, 3, 0, 3);
        expect(stops()).to.eql([worksheet.getCell('A4')]);

        worksheet.scrollToRow(80000);
        expect(stops()).to.eql([worksheet.table]);
    });

    it('gives the focus of an open editor to the table when its row leaves the window', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        const cell = worksheet.getCell('A2');
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLTextAreaElement).focus();

        worksheet.scrollToRow(80000);
        expect(document.activeElement).to.equal(worksheet.table);

        worksheet.scrollToRow(1);
        expect(document.activeElement).to.equal(worksheet.getCell('A2'));
    });

    it('lets a run that starts inside an earlier run win for its rows', () => {
        const { worksheet } = build({
            count: 10,
            defaultHeight: 20,
            runs: [
                { first: 0, last: 4, height: 30 },
                { first: 0, last: 1, height: 40 },
                { first: 0, last: 1, height: 50 },
            ],
        });

        expect(worksheet.rowOffset(2)).to.equal(100);
        expect(worksheet.rowOffset(5)).to.equal(190);
        expect(worksheet.rowOffset(10)).to.equal(290);
    });

    it('keeps the scroll area below the limit of sticky positioning in Firefox', () => {
        const { worksheet } = build({ count: 1048576, defaultHeight: 20, maxScrollHeight: 50000000 });

        worksheet.scrollToRow(1048575);

        expect(worksheet.content.scrollTop).to.be.below(8000000);
    });

    it('resizes a column with the mouse', async () => {
        const { worksheet } = build({}, { columns: [{ width: 100 }, { width: 100 }, { width: 100 }] });
        // The spreadsheet adds its event handlers after its build
        await new Promise((resolve) => setTimeout(resolve));
        const header = worksheet.headers[1];
        header.getBoundingClientRect = () => ({ left: 0, top: 0, right: 100, bottom: 20, width: 100, height: 20 }) as DOMRect;
        function mouse(type: string, offsetX: number, pageX: number) {
            const event = new window.MouseEvent(type, { bubbles: true, cancelable: true, buttons: 1 });
            Object.defineProperty(event, 'offsetX', { value: offsetX });
            Object.defineProperty(event, 'pageX', { value: pageX });
            header.dispatchEvent(event);
        }

        mouse('mousedown', 98, 98);
        mouse('mousemove', 0, 148);
        mouse('mouseup', 0, 148);

        expect(worksheet.getWidth(1)).to.equal(150);
        expect(worksheet.rows.length).to.equal(100000);
    });

    it('sets a radio cell of the window', () => {
        const { worksheet } = build({ row: () => [false, '', ''] }, { columns: [{ type: 'radio' }, {}, {}] });

        worksheet.setValueFromCoords(0, 3, true);

        expect(worksheet.getValueFromCoords(0, 3)).to.equal(true);
    });

    it('merges the selection with setMerge, and refuses a range of one cell or a range that crosses another range', () => {
        const alerts: string[] = [];
        const { worksheet } = build({}, { mergeCells: { A2: [2, 2] } }, { alert: (message) => alerts.push(message) });

        worksheet.setMerge('B3', 2, 2);
        worksheet.setMerge('C10', 1, 1);
        expect(worksheet.getMerge()).to.eql({ A2: [2, 2] });
        expect(alerts).to.eql(['There is a conflict with another merged cell', 'Invalid merged properties']);

        worksheet.updateSelectionFromCoords(0, 5, 1, 5000);
        worksheet.setMerge();
        expect(worksheet.getMerge('A6')).to.eql([2, 4996]);

        // The merged ranges outside the window stay in getMerge
        worksheet.scrollToRow(80000);
        expect(worksheet.getMerge()).to.eql({ A2: [2, 2], A6: [2, 4996] });
    });

    it('removes many merged ranges at once with destroyMerge', () => {
        const mergeCells: Record<string, [number, number]> = {};
        for (let k = 0; k < 2000; k++) {
            mergeCells[`A${k * 3 + 1}`] = [2, 2];
        }
        const events: string[] = [];
        const { worksheet } = build({}, { mergeCells }, { onunmerge: (instance, cellName) => events.push(cellName) });

        worksheet.destroyMerge();

        expect(worksheet.getMerge()).to.eql({});
        expect(events.length).to.equal(2000);
    });

    it('gives many single rows inside one run their own state', () => {
        const runs: Jspreadsheet.RowRun[] = [{ first: 0, last: 99999, height: 30 }];
        for (let k = 1; k <= 5000; k++) {
            runs.push({ first: k * 10, last: k * 10, hidden: true });
        }
        const { worksheet } = build({ defaultHeight: 20, runs });

        expect(worksheet.rowOffset(100000)).to.equal((100000 - 5000) * 30);
        expect(worksheet.rowOffset(11)).to.equal(10 * 30);
    });

    it('shows no Save as item in the context menu', async () => {
        let titles: (string | undefined)[] = [];
        const { worksheet } = build({}, {}, { contextMenu: (instance, x, y, e, items) => void (titles = items.map((item) => item.title)) });
        await new Promise((resolve) => setTimeout(resolve));

        worksheet.getCell('A2').dispatchEvent(new window.MouseEvent('contextmenu', { bubbles: true, cancelable: true }));

        expect(titles.length).to.be.above(0);
        expect(titles).to.not.include('Save as...');
    });

    it('refuses with replaceMerges and setMerge the merged ranges that the other modes refuse', () => {
        const alerts: string[] = [];
        const { worksheet } = build({ count: 50 }, { mergeCells: { A2: [2, 2], B3: [2, 2] } }, { alert: (message) => alerts.push(message) });
        expect(worksheet.getMerge()).to.eql({ A2: [2, 2] });

        const refused = worksheet.replaceMerges({
            foo: [2, 2],
            A1: [1, 1],
            B2: [2, 2],
            C2: [2, 2],
            // @ts-expect-error -- spans that are not whole numbers
            A5: [2.5, 'x'],
            C8: [5, 1],
            A49: [1, 5],
        });
        expect(refused.sort()).to.eql(['A1', 'A49', 'A5', 'C2', 'C8', 'foo']);
        expect(worksheet.getMerge()).to.eql({ B2: [2, 2] });

        worksheet.setMerge('a1', 2, 2);
        worksheet.setMerge('C5', 3, 1);
        worksheet.setMerge('A48', 1, 10);
        expect(alerts).to.eql(['Invalid merged properties', 'Invalid merged properties', 'Invalid merged properties']);
        expect(worksheet.getMerge()).to.eql({ B2: [2, 2] });

        // A window move after the refused ranges works
        worksheet.scrollToRow(40);
        worksheet.scrollToRow(0);
        expect(worksheet.getCell('B2').getAttribute('rowspan')).to.equal('2');
    });

    it('leaves out the merged ranges that do not fit the new row count of resetRows', () => {
        const { worksheet } = build({ count: 50 }, { mergeCells: { A2: [2, 2], A9: [2, 5], A40: [2, 2] } });

        // The current ranges that do not fit are named (issue #230)
        expect(worksheet.resetRows({ count: 10 })).to.eql(['A9', 'A40']);

        expect(worksheet.getMerge()).to.eql({ A2: [2, 2] });
        worksheet.updateSelectionFromCoords(0, 9, 0, 9);
        expect(worksheet.selection.bounds).to.eql([0, 9, 0, 9]);
    });

    it('returns the new merged ranges of resetRows that it leaves out, as replaceMerges does (issue #230)', () => {
        const { worksheet } = build({ count: 100 }, { mergeCells: { C20: [1, 2] } });

        // A9 goes past the new row count, B1 crosses A1, D1 is a range of one cell, and the key X is not a cell name
        const refused = worksheet.resetRows({ count: 10, merges: { A1: [2, 2], A9: [2, 5], B1: [2, 1], D1: [1, 1], X: [2, 2] } });

        expect(refused).to.eql(['A9', 'B1', 'D1', 'X']);
        expect(worksheet.getMerge()).to.eql({ A1: [2, 2] });
        expect(worksheet.resetRows()).to.eql([]);

        // A current range with the same spans stays, also after an earlier key that crosses it
        expect(worksheet.resetRows({ merges: { B1: [2, 2], A1: [2, 2] } })).to.eql(['B1']);
        expect(worksheet.getMerge()).to.eql({ A1: [2, 2] });
    });

    it('returns an empty list from resetRows outside the row source mode', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ minDimensions: [2, 2] }] })[0];
        expect(worksheet.resetRows({ count: 1 })).to.eql([]);
        expect(worksheet.rows.length).to.equal(2);
    });

    it('keeps the order of the keys and the unchanged ranges in replaceMerges, with the events of the other modes', () => {
        const events: string[] = [];
        const { worksheet } = build(
            {},
            { mergeCells: { A2: [2, 2], C5: [1, 2] } },
            {
                onmerge: (instance, merges) => events.push(`merge ${Object.keys(merges).join(',')}`),
                onunmerge: (instance, cellName) => events.push(`unmerge ${cellName}`),
            }
        );

        // A2 does not change, so A1 crosses it. B5 is before C6 in the order of the keys.
        expect(worksheet.replaceMerges({ A1: [1, 2], A2: [2, 2], B5: [2, 2], C6: [1, 2] }).sort()).to.eql(['A1', 'C6']);
        expect(worksheet.getMerge()).to.eql({ A2: [2, 2], B5: [2, 2] });
        expect(events).to.eql(['unmerge C5', 'merge B5']);
    });

    it('merges a span below 1 as one cell in setMerge, and refuses a cell that a range has', () => {
        const alerts: string[] = [];
        const { worksheet } = build({}, {}, { alert: (message) => alerts.push(message) });

        worksheet.setMerge('A1', 0, 2);
        worksheet.setMerge('A10', 2, -1);
        expect(worksheet.getMerge()).to.eql({ A1: [1, 2], A10: [2, 1] });

        worksheet.setMerge('A1', 2, 2);
        expect(alerts).to.eql(['Cell already merged']);
    });

    it('moves the selection, the tab stop and an open editor out of the cells that a new merged range hides', () => {
        const { worksheet } = build();
        const stops = () => Array.from(root.querySelectorAll('[tabindex="0"]')).filter((element) => worksheet.element.contains(element));

        // setMerge selects the first cell of the range, also for a selection from the bottom right
        worksheet.updateSelectionFromCoords(1, 5, 0, 2);
        worksheet.setMerge();
        expect(worksheet.getMerge()).to.eql({ A3: [2, 4] });
        expect(worksheet.selection.range?.slice(0, 2)).to.eql([0, 2]);
        expect(stops()).to.eql([worksheet.getCell('A3')]);

        // replaceMerges selects the first cell of a range that hides the selected cell, and closes its editor without a save
        worksheet.updateSelectionFromCoords(1, 9, 1, 9);
        const cell = worksheet.records[9][1].element;
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLTextAreaElement).value = 'typed';
        worksheet.replaceMerges({ A3: [2, 4], A9: [2, 2] });
        expect(worksheet.editor.isOpen()).to.equal(false);
        expect(worksheet.getValueFromCoords(1, 9)).to.equal('b9');
        expect(worksheet.selection.range?.slice(0, 2)).to.eql([0, 8]);
        expect(stops()).to.eql([worksheet.getCell('A9')]);
    });

    it('moves the tab stop out of a hidden active cell that is not the selected cell', () => {
        const { worksheet } = build();
        const stops = () => Array.from(root.querySelectorAll('[tabindex="0"]')).filter((element) => worksheet.element.contains(element));
        const visible = () => stops().every((element) => (element as HTMLElement).style.display !== 'none');

        // No cell is selected, and the active cell stays
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        worksheet.resetSelection();
        worksheet.replaceMerges({ A2: [2, 2] });
        expect(stops()).to.have.length(1);
        expect(visible()).to.equal(true);

        // The selected row is outside the window
        worksheet.replaceMerges({});
        worksheet.updateSelectionFromCoords(1, 5, 1, 5);
        worksheet.updateSelectionFromCoords(1, 499, 1, 499);
        worksheet.replaceMerges({ A5: [2, 2] });
        expect(visible()).to.equal(true);

        // The selection moves to a cell outside the window, and the same change hides the active cell
        worksheet.replaceMerges({});
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        worksheet.updateSelectionFromCoords(1, 499, 1, 499);
        worksheet.replaceMerges({ A2: [2, 2], A499: [2, 2] });
        expect(worksheet.selection.range).to.eql([0, 498, 0, 498]);
        expect(visible()).to.equal(true);
    });

    it('selects the first cell of a new merged range of resetRows that hides the selected cell, as replaceMerges does', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);

        worksheet.resetRows({ merges: { A2: [2, 2] } });

        expect(worksheet.selection.range).to.eql([0, 1, 0, 1]);
        expect(worksheet.getSelected(true)).to.eql(['A2']);
    });

    it('keeps the tab stop out of a hidden row after resetRows and after the window comes back', () => {
        const { worksheet } = build();
        const stops = () =>
            Array.from(root.querySelectorAll('[tabindex="0"]'))
                .filter((element) => worksheet.element.contains(element))
                .map((element) => (element.tagName === 'TD' ? `${element.getAttribute('data-x')},${element.getAttribute('data-y')}` : element.tagName));

        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        worksheet.resetRows({ runs: [{ first: 2, last: 2, hidden: true }] });
        expect(stops()).to.eql(['0,0']);

        worksheet.resetRows({ runs: [] });
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        worksheet.hideRow(2);
        worksheet.scrollToRow(900);
        expect(stops()).to.eql(['TABLE']);
        worksheet.scrollToRow(0);
        expect(stops()).to.eql(['0,0']);

        // A frozen row
        const frozen = build({}, { freezeRows: 2 }).worksheet;
        frozen.updateSelectionFromCoords(1, 0, 1, 0);
        frozen.resetRows({ runs: [{ first: 0, last: 0, hidden: true }] });
        const stop = Array.from(root.querySelectorAll<HTMLElement>('[tabindex="0"]')).filter((element) => frozen.element.contains(element));
        expect(stop.map((element) => `${element.getAttribute('data-x')},${element.getAttribute('data-y')}`)).to.eql(['0,1']);
    });

    it('does not take the focus from the body when the window brings back a hidden selected row', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        worksheet.records[2][1].element.focus();
        // The focus is in the grid at the selection
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        worksheet.hideRow(2);
        // A browser drops the focus of a cell that hides
        (document.activeElement as HTMLElement).blur();
        expect(document.activeElement).to.equal(document.body);

        worksheet.scrollToRow(900);
        worksheet.scrollToRow(0);

        expect(document.activeElement).to.equal(document.body);
        expect(worksheet.records[0][0].element.tabIndex).to.equal(0);
    });

    it('gives the focus to the new tab stop when resetRows hides the row of the focused cell', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        worksheet.records[2][1].element.focus();

        worksheet.resetRows({ runs: [{ first: 2, last: 2, hidden: true }] });

        expect(document.activeElement).to.equal(worksheet.records[0][0].element);

        // A frozen row
        const frozen = build({}, { freezeRows: 2 }).worksheet;
        frozen.updateSelectionFromCoords(1, 0, 1, 0);
        frozen.records[0][1].element.focus();
        frozen.resetRows({ runs: [{ first: 0, last: 0, hidden: true }] });
        expect(document.activeElement).to.equal(frozen.records[1][0].element);
    });

    it('moves the focus from a frozen row to the next cell when its row was outside the window', async () => {
        const { worksheet } = build({}, { freezeRows: 2 });
        await new Promise((resolve) => setTimeout(resolve));
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.records[1][0].element.focus();
        worksheet.scrollToRow(10000);
        expect(worksheet.records[2]).to.equal(undefined);
        worksheet.element.dispatchEvent(new window.KeyboardEvent('keydown', { key: 'ArrowDown', keyCode: 40, which: 40, bubbles: true }));
        expect(worksheet.getSelection()).to.eql([0, 2, 0, 2]);
        expect(document.activeElement).to.equal(worksheet.records[2][0].element);
    });

    it('moves the focus from a frozen row to the next cell in a shadow root', async () => {
        const host = document.createElement('div');
        document.body.append(host);
        try {
            const shadowRoot = host.attachShadow({ mode: 'open' });
            const container = document.createElement('div');
            shadowRoot.append(container);
            const [worksheet] = jspreadsheet(container, {
                root: shadowRoot,
                worksheets: [{ minDimensions: [3, 1], tableOverflow: true, freezeRows: 2, rowSource: { count: 100000, buffer: 20, row: (y) => [`a${y}`] } }],
            });
            await new Promise((resolve) => setTimeout(resolve));
            worksheet.updateSelectionFromCoords(0, 1, 0, 1);
            worksheet.records[1][0].element.focus();
            worksheet.scrollToRow(10000);
            expect(worksheet.records[2]).to.equal(undefined);
            worksheet.down();
            expect(worksheet.getSelection()).to.eql([0, 2, 0, 2]);
            expect(shadowRoot.activeElement).to.equal(worksheet.records[2][0].element);
        } finally {
            host.remove();
        }
    });

    it('selects the former range after removeMerge, as the other modes do', () => {
        const { worksheet } = build();
        worksheet.setMerge('B4', 2, 2);
        worksheet.updateSelectionFromCoords(1, 3, 1, 3);

        worksheet.removeMerge('B4');

        expect(worksheet.selection.range).to.eql([1, 3, 2, 4]);
        expect(worksheet.getSelected(true)).to.eql(['B4', 'C4', 'B5', 'C5']);
    });

    it('brings the selected row into the window before F2, Space or a character opens the editor', () => {
        const { worksheet } = build();
        const press = (keyCode: number, key: string) => document.dispatchEvent(new KeyboardEvent('keydown', { key, keyCode, which: keyCode, bubbles: true }));
        worksheet.updateSelectionFromCoords(1, 1, 1, 1);

        for (const [keyCode, key] of [
            [113, 'F2'],
            [32, ' '],
            [65, 'a'],
        ] as const) {
            worksheet.scrollToRow(900);
            expect(worksheet.records[1]).to.equal(undefined);
            press(keyCode, key);
            expect(worksheet.editor.isOpen()).to.equal(true);
            expect(worksheet.editor.cell).to.equal(worksheet.records[1][1].element);
            worksheet.closeEditor(worksheet.editor.cell!, false);
        }
    });

    it('runs the merge and the borders items of the toolbar for a selection outside the window', async () => {
        const { worksheet } = build({}, {}, { toolbar: true, confirm: false });
        await new Promise((resolve) => setTimeout(resolve, 0));
        worksheet.setMerge('A500', 2, 2);
        worksheet.updateSelectionFromCoords(0, 499, 1, 500);
        worksheet.scrollToRow(0);
        const merge = Array.from(root.querySelectorAll<HTMLElement>('.jss_toolbar .jtoolbar-item')).find((item) => item.children[0]?.textContent === 'web')!;
        merge.click();
        expect(worksheet.getMerge()).to.eql({});

        worksheet.updateSelectionFromCoords(0, 0, 1, 200);
        const borders = root.querySelector<HTMLElement>('.jss_toolbar [aria-label="Borders"]')!;
        borders.click();
        document.getElementById(borders.getAttribute('aria-controls')!)!.querySelector<HTMLElement>('button[aria-label="Outer borders"]')!.click();
        expect(worksheet.getStyle('A1')).to.contain('border-top');
    });

    it('forgets a focus that the table got from a cell that left the window when the focus leaves the table', () => {
        const { worksheet } = build();
        const outside = document.createElement('input');
        root.appendChild(outside);
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        worksheet.records[2][1].element.focus();
        worksheet.scrollToRow(900);
        expect(document.activeElement).to.equal(worksheet.table);
        outside.focus();
        worksheet.scrollToRow(0);
        expect(document.activeElement).to.equal(outside);

        worksheet.table.focus();
        worksheet.scrollToRow(900);
        worksheet.scrollToRow(0);

        expect(document.activeElement).to.equal(worksheet.table);
    });

    it('runs the select items and the color items of the toolbar for a selection with rows outside the window', async () => {
        const { worksheet } = build({}, {}, { toolbar: true });
        await new Promise((resolve) => setTimeout(resolve, 0));
        worksheet.updateSelectionFromCoords(0, 0, 2, 300);

        // The font, the size, the alignment and the vertical alignment
        const pickers = root.querySelectorAll('.jss_toolbar .jpicker');
        expect(pickers.length).to.equal(4);
        for (const picker of Array.from(pickers)) {
            picker.querySelectorAll<HTMLElement>('.jpicker-item')[1].click();
        }
        for (const content of ['format_color_text', 'format_color_fill']) {
            const item = Array.from(root.querySelectorAll<HTMLElement>('.jss_toolbar .jtoolbar-item')).find((element) => element.textContent === content)!;
            item.click();
            (item as HTMLElement & { color: { setValue(color: string): void } }).color.setValue('#f44336');
        }

        const style = worksheet.getStyle('C1') as string;
        for (const property of ['font-family', 'font-size', 'text-align', 'vertical-align', ' color', 'background-color']) {
            expect(style).to.contain(property);
        }
        expect(worksheet.getStyle('C21')).to.contain('font-size');
    });

    it('does nothing for the comment of a row outside the window, also in an undo', () => {
        const { worksheet } = build();
        worksheet.setComments('A2', 'note');
        worksheet.scrollToRow(900);

        worksheet.undo();
        expect(worksheet.history.index).to.equal(-1);
        worksheet.setComments('A500', 'other');
        worksheet.scrollToRow(499);

        expect(worksheet.records[499][0].element.getAttribute('title')).to.equal(null);
    });

    it('keeps the formula rewrite of normal mode for values right of the first row', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['T'], [1, 2, '=A2+B2']] }] });

        worksheet.insertRow(1, 0, true);

        expect(worksheet.options.data[2]).to.eql([1, 2, '=A2+B2']);
    });

    it('leaves the comment of a row outside the window out of the history and the event, so a redo adds nothing', () => {
        const events: object[] = [];
        const { worksheet } = build({}, {}, { oncomments: (instance, comments) => events.push(comments) });
        worksheet.scrollToRow(900);
        worksheet.setComments('A2', 'note');
        worksheet.scrollToRow(0);

        worksheet.undo();
        worksheet.redo();

        expect(events).to.eql([]);
        expect(worksheet.history.records).to.eql([]);
        expect(worksheet.records[1][0].element.getAttribute('title')).to.equal(null);
        expect(worksheet.getComments()).to.eql({});
    });

    it('ends a row resize when the row leaves the window during the resize', () => {
        const { worksheet } = build();
        const header = worksheet.rows[5].element.children[0] as HTMLElement;
        header.getBoundingClientRect = () => ({ left: 0, top: 0, right: 50, bottom: 20, width: 50, height: 20 }) as DOMRect;
        // jsdom has no layout, so the event gets the offset and the position
        const mouse = (element: EventTarget, type: string, offsetY: number, pageY: number) => {
            const event = new MouseEvent(type, { bubbles: true, cancelable: true, buttons: 1 });
            Object.defineProperty(event, 'offsetY', { value: offsetY });
            Object.defineProperty(event, 'pageY', { value: pageY });
            element.dispatchEvent(event);
        };
        mouse(header, 'mousedown', 18, 100);
        expect(worksheet.pointer.resizing?.row).to.equal(5);

        worksheet.scrollToRow(900);
        mouse(document, 'mousemove', 0, 130);
        mouse(document, 'mouseup', 0, 130);

        expect(worksheet.pointer.resizing).to.equal(null);
        expect(worksheet.getHeight(5)).to.equal('50px');
    });

    it('gives the selected rows that show, also outside the window', () => {
        const { worksheet } = build({ runs: [{ first: 500, last: 509, hidden: true }] });
        worksheet.updateSelectionFromCoords(0, 495, 0, 515);

        expect(worksheet.getSelectedRows(true)).to.eql([495, 496, 497, 498, 499, 510, 511, 512, 513, 514, 515]);
    });

    it('removes its focus listener when it stops', () => {
        const { worksheet } = build();
        const removed: string[] = [];
        const remove = worksheet.table.removeEventListener.bind(worksheet.table);
        worksheet.table.removeEventListener = (type: string, listener: EventListenerOrEventListenerObject) => {
            removed.push(type);
            remove(type, listener);
        };

        worksheet.setData([['x']]);

        expect(removed).to.contain('focusout');
    });

    it('keeps the focus on a cell that becomes a frozen row', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(1, 2, 1, 2);
        worksheet.records[2][1].element.focus();

        worksheet.setFreeze(5);

        expect(document.activeElement).to.equal(worksheet.records[2][1].element);
    });

    it('keeps a selection larger than a merged range after resetRows', () => {
        const { worksheet } = build();
        worksheet.setMerge('A1', 3, 1);
        worksheet.updateSelectionFromCoords(1, 0, 2, 3);

        worksheet.resetRows();

        expect(worksheet.selection.range).to.eql([1, 0, 2, 3]);

        worksheet.updateSelectionFromCoords(1, 0, 1, 0);
        worksheet.resetRows();
        expect(worksheet.selection.range).to.eql([0, 0, 0, 0]);
    });

    it('moves the selection before onunmerge, as the other modes do', () => {
        const events: string[] = [];
        const { worksheet } = build(
            {},
            {},
            {
                onselection: (_, x, y) => events.push(`selection ${x},${y}`),
                onunmerge: (_, name) => events.push(`unmerge ${name}`),
                onmerge: (_, merges) => events.push(`merge ${Object.keys(merges).join()}`),
            }
        );
        worksheet.replaceMerges({ A2: [2, 2] });
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        events.length = 0;
        worksheet.replaceMerges({ A3: [2, 2] });
        expect(events).to.eql(['selection 0,1', 'unmerge A2', 'merge A3']);
    });

    it('checks merged ranges whose last row is above 2^31', () => {
        const { worksheet } = build({ count: 3000000000 });
        const refused = worksheet.replaceMerges({ A1: [1, 2147483650], A100: [2, 2] });
        expect(refused.length).to.equal(1);
    });
});

describe('Hidden rows of the window of the row source mode', () => {
    // jsdom has no layout, so the view gets a height of 400 pixels, and the window renders again for it
    const show = (worksheet: Worksheet) => {
        Object.defineProperty(worksheet.content, 'clientHeight', { get: () => 400 });
        worksheet.renderRows();
        return worksheet;
    };

    it('attaches a hidden row of the window when it shows again, in the order of the rows', () => {
        const worksheet = show(build({ runs: [{ first: 1, last: 99997, hidden: true }] }).worksheet);
        worksheet.updateSelectionFromCoords(0, 0, 1, 99999);

        worksheet.showRow([50, 51]);

        expect(attached(worksheet)).to.eql([0, 50, 51, 99998, 99999]);
        expect(worksheet.records[50][1].element.classList.contains('highlight')).to.equal(true);
        expect(worksheet.records[51][0].element.textContent).to.equal('a51');
    });

    it('keeps the window small when rows of the window become hidden', () => {
        const worksheet = show(build().worksheet);
        const window = worksheet.rowWindow()!;

        worksheet.hideRow(Array.from({ length: 2000 }, (_, k) => k + 1));

        expect(attached(worksheet).filter((y) => y > window[1] && y <= 2000)).to.eql([]);
        expect(attached(worksheet)).to.include(2001);
        expect(worksheet.rows[1].element.style.display).to.equal('none');
    });

    it('attaches the hidden row of the active cell, and no other row of its run', () => {
        const { worksheet } = build({ runs: [{ first: 99990, last: 99999, hidden: true }] });
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);

        worksheet.last(false, true);

        expect(worksheet.selection.range![1]).to.equal(99999);
        expect(worksheet.rows[99999].element.style.display).to.equal('none');
        expect(attached(worksheet).filter((y) => y >= 99990)).to.eql([99999]);
    });
});

describe('The editor in refreshRows and resetRows', () => {
    it('closes an open editor without a save when oneditordetach takes the edit', () => {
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
            }
        );
        const edit = (name: string) => {
            const cell = worksheet.getCell(name) as HTMLTableCellElement;
            worksheet.openEditor(cell);
            (cell.children[0] as HTMLTextAreaElement).value = 'typed';
        };

        edit('B4');
        worksheet.refreshRows(0, 5);
        expect(worksheet.editor.isOpen()).to.equal(false);

        // The editor input has the focus, so the move of the focus to the table must not save the edit
        edit('B3');
        worksheet.resetRows({ count: 10 });
        expect(worksheet.editor.isOpen()).to.equal(false);

        expect(events).to.eql(['detach 1,3', 'end 1,3 false', 'detach 1,2', 'end 1,2 false']);
        expect(worksheet.getValueFromCoords(1, 2)).to.equal('b2');
    });

    it('keeps the resize and move handles of a spacer row in the row, under the frozen rows (issue #291)', () => {
        const { worksheet } = build();
        const style = document.createElement('style');
        style.textContent = readFileSync('dist/jspreadsheet.css', 'utf8');
        document.head.appendChild(style);
        try {
            const cell = worksheet.tbody.querySelector('.jss_spacer > td')!;
            // A static cell would let the handles, which are absolute, go over the rows
            expect([getComputedStyle(cell).position, getComputedStyle(cell).zIndex]).to.eql(['relative', 'auto']);
        } finally {
            style.remove();
        }
    });

    it('keeps a tab stop after refreshRows of its row, when the selected cell is in a hidden row', () => {
        const { worksheet } = build();
        worksheet.updateSelectionFromCoords(0, 2, 0, 2);
        worksheet.hideRow(2);
        const stops = () => Array.from(worksheet.table.querySelectorAll<HTMLElement>('td[tabindex="0"]'), (cell) => cell.dataset.y);
        const [y] = stops();
        worksheet.refreshRows(Number(y), Number(y));
        expect(stops().length).to.equal(1);
    });

    it('keeps the frozen rows after resetRows and refreshRows', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ columns: [{}, {}], freezeRows: 2, rowSource: { count: 300, row: (y) => [`a${y}`, `b${y}`] } }],
        })[0];
        const frozen = () => Array.from(worksheet.tbody.querySelectorAll('.jss_frozen_row'), (row) => row.getAttribute('data-y'));
        expect(frozen()).to.eql(['0', '1']);
        worksheet.resetRows({ count: 200 });
        expect(frozen()).to.eql(['0', '1']);
        worksheet.refreshRows(0, 1);
        expect(frozen()).to.eql(['0', '1']);
    });
});

describe('The formulas of the row source mode', () => {
    /** The results in column B of the rows. */
    const shown = (worksheet: Worksheet, rows: number[]) => rows.map((y) => worksheet.records[y][1].element.textContent);

    /** Each row has its number in column A, and the formula of its row, or an empty text, in column B. */
    function load(formulas: Record<number, string>, options: Partial<Jspreadsheet.WorksheetOptions> = {}, source: Partial<Jspreadsheet.RowSource> = {}) {
        const values: Record<number, number> = {};
        const { worksheet } = build({ count: 1000, row: (y) => [values[y] ?? y + 1, formulas[y] ?? '', ''], ...source }, options);
        return { worksheet, values };
    }

    for (const freezeRows of [0, 2]) {
        it(`shows the results of formulas that name later and earlier rows, with ${freezeRows} frozen rows`, () => {
            const { worksheet } = load({ 0: '=A3+1', 1: '=B1+1', 2: '=A2+1', 3: '=B5', 4: '=B1*2' }, { freezeRows });
            expect(shown(worksheet, [0, 1, 2, 3, 4])).to.eql(['4', '5', '3', '8', '8']);
            worksheet.resetRows();
            expect(shown(worksheet, [0, 1, 2, 3, 4])).to.eql(['4', '5', '3', '8', '8']);
        });
    }

    it('shows the results of the formulas in the rows that a scroll adds', () => {
        const formulas: Record<number, string> = {};
        for (let y = 1; y < 1000; y++) {
            formulas[y] = `=A${y}+A${y + 1}`;
        }
        const { worksheet } = load(formulas);
        for (const y of [30, 45, 500, 460]) {
            worksheet.scrollToRow(y);
            const [from, to] = worksheet.rowWindow()!;
            const rows = Array.from({ length: to - from }, (_, i) => from + 1 + i);
            expect(shown(worksheet, rows)).to.eql(rows.map((row) => `${2 * row + 1}`));
        }
    });

    it('calculates a formula again when the cells that it names come in, and keeps a complete result', () => {
        for (const freezeRows of [0, 1]) {
            // The formula is in row 10 of the window, or in the frozen row
            const row = freezeRows ? 0 : 10;
            const { worksheet } = load({ [row]: '=A8+A14' }, { freezeRows }, { buffer: 5 });
            const show = (y: number) => {
                worksheet.scrollToRow(y);
                return [!!worksheet.records[7], !!worksheet.records[13], ...shown(worksheet, [row])];
            };
            expect(show(5)).to.eql([true, false, '8']);
            expect(show(10)).to.eql([true, true, '22']);
            // Row 7 leaves the window, and comes back
            expect(show(15)).to.eql([false, true, '22']);
            expect(show(8)).to.eql([true, true, '22']);
        }
    });

    it('calculates with the rows that come in also when another cell of the formula stays outside, for example in a hidden row', () => {
        // A3 to A50 come in after the frozen row
        const sum = `=${Array.from({ length: 49 }, (_, i) => `A${i + 2}`).join('+')}`;
        const hidden = load({ 0: sum }, { freezeRows: 1 }, { count: 50, buffer: 60, runs: [{ first: 1, last: 1, hidden: true }] }).worksheet;
        expect(shown(hidden, [0])).to.eql(['1272']);
        hidden.resetRows();
        expect(shown(hidden, [0])).to.eql(['1272']);

        const { worksheet } = load({ 0: '=A500+A900+A3' }, { freezeRows: 1 });
        const results = [0, 900, 500, 900].map((y) => {
            worksheet.scrollToRow(y);
            return shown(worksheet, [0])[0];
        });
        expect(results).to.eql(['3', '900', '500', '900']);
    });

    it('calculates again when a cell comes back with another value', () => {
        const { worksheet, values } = load({ 0: '=A500' }, { freezeRows: 1 });
        worksheet.scrollToRow(499);
        expect(shown(worksheet, [0])).to.eql(['500']);
        worksheet.scrollToRow(100);
        values[499] = 7;
        expect(shown(worksheet, [0])).to.eql(['500']);
        worksheet.scrollToRow(499);
        expect(shown(worksheet, [0])).to.eql(['7']);
    });

    it('calculates a running balance once for each row, with the results of the rows that left the window', () => {
        const formulas: Record<number, string> = { 0: '=A1' };
        for (let y = 1; y < 1000; y++) {
            formulas[y] = `=B${y}+A${y + 1}`;
        }
        let calls = 0;
        const { worksheet } = build(
            { count: 1000, row: (y) => [y + 1, formulas[y], ''] },
            {},
            {
                onbeforeformula: () => {
                    calls++;
                },
            }
        );
        expect(calls).to.equal(21);
        const sum = (y: number) => `${((y + 1) * (y + 2)) / 2}`;
        for (let y = 15; y < 150; y += 15) {
            worksheet.scrollToRow(y);
        }
        const [from, to] = worksheet.rowWindow()!;
        expect(from).to.be.greaterThan(80);
        expect(calls).to.equal(to + 1);
        expect(shown(worksheet, [from, to])).to.eql([sum(from), sum(to)]);

        // A change gives the rows after it the new balance
        worksheet.setValueFromCoords(0, to - 2, to);
        expect(shown(worksheet, [to - 3, to - 2, to - 1, to])).to.eql([sum(to - 3), `${+sum(to - 2) + 1}`, `${+sum(to - 1) + 1}`, `${+sum(to) + 1}`]);
        worksheet.undo();
        expect(shown(worksheet, [to])).to.eql([sum(to)]);
    });

    it('keeps the running balance of the rows that stay when a scroll up adds rows before them', () => {
        const { worksheet } = build({ count: 1000, row: (y) => [y + 1, y ? `=B${y}+A${y + 1}` : '=A1', ''] });
        for (let y = 15; y <= 150; y += 15) {
            worksheet.scrollToRow(y);
        }
        const [from] = worksheet.rowWindow()!;
        worksheet.scrollToRow(from);
        const [newFrom, to] = worksheet.rowWindow()!;
        expect(newFrom).to.be.lessThan(from);
        expect(to).to.be.greaterThan(from + 5);
        const sums = [from, from + 1, from + 5].map((y) => `${((y + 1) * (y + 2)) / 2}`);
        expect(shown(worksheet, [from, from + 1, from + 5])).to.eql(sums);

        // All rows are in the window again
        worksheet.scrollToRow(0);
        expect(shown(worksheet, [0, 1, 20])).to.eql(['1', '3', '231']);
    });

    it('keeps a result when a formula that it names comes back without all its values', () => {
        const { worksheet } = load({ 0: '=B300', 299: '=A291+A299' }, { freezeRows: 1 }, { buffer: 5 });
        worksheet.scrollToRow(294);
        expect(shown(worksheet, [0])).to.eql(['590']);
        worksheet.scrollToRow(600);
        worksheet.scrollToRow(299);
        expect([!!worksheet.records[290], !!worksheet.records[299]]).to.eql([false, true]);
        expect(shown(worksheet, [0])).to.eql(['590']);
    });

    it('calculates with the booleans of the checkboxes and radios in later rows', () => {
        for (const type of ['checkbox', 'radio'] as const) {
            const rows = [
                ['=C2+C3', '', ''],
                ['', '', 'true'],
                ['', '', 'false'],
            ];
            const { worksheet } = build({ count: 3, row: (y) => [...rows[y]] }, { columns: [{}, {}, { type }] });
            const result = () => worksheet.records[0][0].element.textContent;
            expect(result()).to.equal('1');
            worksheet.resetRows();
            expect(result()).to.equal('1');
            rows[1][2] = 'false';
            worksheet.refreshRows(0, 2);
            expect(result()).to.equal('0');
        }
    });

    it('calculates the formulas of a circle again when refreshRows opens it', () => {
        const rows = [['=A3'], ['=A1+1'], ['=A1']];
        const { worksheet } = build({ count: 3, row: (y) => [...rows[y], '', ''] });
        const results = () => [0, 1, 2].map((y) => worksheet.records[y][0].element.textContent);
        expect(results()).to.eql(['#ERROR', '#ERROR', '#ERROR']);
        rows[2] = ['5'];
        worksheet.refreshRows(2, 2);
        expect(results()).to.eql(['5', '6', '5']);
    });

    it('calculates a formula that needs a row through another formula, also with the formula engine of the application', () => {
        for (const formulaEngine of [undefined, engine]) {
            const { worksheet } = build(
                { count: 1000, row: (y) => (y === 0 ? ['=B1+1', '=A500', '=A1+1'] : [y + 1, '', '']) },
                { freezeRows: 1 },
                formulaEngine && { formulaEngine }
            );
            worksheet.scrollToRow(499);
            expect([0, 1, 2].map((x) => worksheet.records[0][x].element.textContent)).to.eql(['501', '500', '502']);
        }
    });

    /** An engine for formulas such as =A1+1, which reads the cells itself. */
    function engine(instance: Jspreadsheet.WorksheetInstance, expression: string): number {
        const [cell, number = 0] = expression.slice(1).split('+');
        const value = instance.getValue(cell);
        return (isNaN(Number(value)) ? engine(instance, `${value}`) : Number(value)) + Number(number);
    }

    it('keeps the cells that a formula needs when executeFormula calculates another one for its cell', () => {
        const { worksheet } = load({ 0: '=A500' }, { freezeRows: 1 });
        expect(worksheet.executeFormula('=A1+1', 1, 0)).to.equal(2);
        worksheet.scrollToRow(499);
        expect(shown(worksheet, [0])).to.eql(['500']);
    });

    it('calculates the formulas that name refreshed rows again', () => {
        const { worksheet, values } = load({ 0: '=A3+1', 1: '=B1+1', 2: '=A3' });
        values[2] = 50;
        worksheet.refreshRows(2, 2);
        expect(shown(worksheet, [0, 1, 2])).to.eql(['51', '52', '50']);
    });

    it('keeps the running balance when another radio of a column is checked', () => {
        const { worksheet } = build(
            { count: 1000, buffer: 8, row: (y) => [1, y ? `=B${y}+A${y + 1}+C${y + 1}` : '=A1+C1', false] },
            { columns: [{}, {}, { type: 'radio' }] }
        );
        for (const y of [5, 10, 15, 20]) {
            worksheet.scrollToRow(y);
        }
        expect(worksheet.records[10]).to.equal(undefined);
        worksheet.setValueFromCoords(2, 22, true);
        expect(shown(worksheet, [21, 22, 23])).to.eql(['22', '24', '25']);
        worksheet.setValueFromCoords(2, 21, true);
        expect(shown(worksheet, [20, 21, 22, 23])).to.eql(['21', '23', '24', '25']);
    });

    for (const name of ['setValue', 'refreshRows']) {
        it(`keeps the results after a value that ${name} put in place of a formula when a cell before it changes`, () => {
            const values: Record<number, number> = {};
            const { worksheet } = build({ count: 1000, buffer: 8, row: (y) => [1, values[y] ?? (y ? `=B${y}+A${y + 1}` : '=A1'), ''] });
            values[4] = 100;
            if (name === 'setValue') {
                worksheet.setValue('B5', 100);
            } else {
                worksheet.refreshRows(4, 4);
            }
            worksheet.setValue('A2', 2);
            worksheet.scrollToRow(14);
            expect(worksheet.records[4]).to.equal(undefined);
            expect(shown(worksheet, [8, 9, 10])).to.eql(['104', '105', '106']);
        });
    }

    it('calculates the formulas that name a cell again when refreshRows gives it a formula with cells outside the window', () => {
        const formulas: Record<number, string> = { 2: '=B2+1' };
        const { worksheet } = build({ count: 1000, buffer: 5, row: (y) => [y + 1, y === 1 ? (formulas[y] ?? 5) : (formulas[y] ?? ''), ''] });
        expect(shown(worksheet, [1, 2])).to.eql(['5', '6']);
        formulas[1] = '=A2+A900';
        worksheet.refreshRows(1, 1);
        expect(shown(worksheet, [1, 2])).to.eql(['2', '3']);
    });
});

describe('A handler that changes the windows of the row source mode while rows are created', () => {
    /** The rows of the table, their records and their values are the frozen rows and the window, once each and in order. */
    function check(worksheet: Worksheet) {
        const rows = Array.from(worksheet.tbody.querySelectorAll('tr[data-y]'), (row) => Number(row.getAttribute('data-y')));
        const [from, to] = worksheet.rowWindow()!;
        const expected = Array.from({ length: worksheet.options.freezeRows || 0 }, (_, y) => y);
        for (let y = from; y <= to; y++) {
            if (worksheet.rows[y]) {
                expected.push(y);
            }
        }
        expect(rows).to.eql(expected);
        expect(Object.keys(worksheet.options.data).map(Number)).to.eql(expected);
        for (const y of rows) {
            expect(worksheet.rows[y].element.isConnected).to.equal(true);
            expect(worksheet.records[y][0].element.closest('tr')).to.equal(worksheet.rows[y].element);
        }
    }

    const calls: [string, (worksheet: Jspreadsheet.WorksheetInstance, y: number) => void, (worksheet: Worksheet) => void][] = [
        ['setHeight', (w, y) => w.setHeight(y, 60), (w) => expect(w.rows[2].element.style.height).to.equal('60px')],
        ['hideRow', (w, y) => w.hideRow(y), (w) => expect(w.rows[2]?.element.style.display ?? 'none').to.equal('none')],
        ['showRow', (w, y) => w.showRow(y), (w) => expect(w.rows[2].element.style.display).to.equal('')],
        ['scrollToRow in the window', (w, y) => w.scrollToRow(y + 1), (w) => expect(w.rowWindow()![0]).to.be.at.most(2)],
        ['scrollToRow far away', (w) => w.scrollToRow(700), (w) => expect(!!w.records[700]).to.equal(true)],
        ['refreshRows', (w, y) => w.refreshRows(y - 1, y), (w) => expect(w.rowWindow()![0]).to.be.at.most(2)],
        ['resetRows', (w) => w.resetRows({ count: 500 }), (w) => expect(w.rows.length).to.equal(500)],
        ['setFreeze', (w) => w.setFreeze(2), (w) => expect(w.rows[1].element.classList.contains('jss_frozen_row')).to.equal(true)],
        ['setMerge', (w, y) => w.setMerge(`B${y + 1}`, 2, 2), (w) => expect(w.records[2][1].element.rowSpan).to.equal(2)],
        ['hideColumn', (w) => w.hideColumn(0), (w) => expect(w.records.every((row) => row[0].element.style.display === 'none')).to.equal(true)],
        ['setData', (w) => w.setData(), (w) => expect(w.rowWindow()![0]).to.be.at.most(2)],
    ];
    for (const [name, call, result] of calls) {
        for (const event of ['oncreatecell', 'onbeforeformula', 'render'] as const) {
            it(`creates each row once when ${event} calls ${name}`, () => {
                let armed = true;
                const handle = (worksheet: Jspreadsheet.WorksheetInstance, x: number, y: number) => {
                    if (armed && x === 1 && y === 2) {
                        armed = false;
                        call(worksheet, y);
                    }
                };
                const { worksheet } = build(
                    { count: 1000, row: (y) => [y + 1, `=A${y + 1}`, ''] },
                    event === 'render' ? { columns: [{}, { render: (td, value, x, y, instance) => handle(instance, Number(x), Number(y)) }, {}] } : {},
                    {
                        ...(event === 'oncreatecell' && { oncreatecell: (instance, td, x, y) => handle(instance, Number(x), Number(y)) }),
                        ...(event === 'onbeforeformula' && {
                            onbeforeformula: (instance, formula, x, y) => {
                                handle(instance, Number(x), Number(y));
                            },
                        }),
                    }
                );
                expect(armed).to.equal(false);
                check(worksheet);
                result(worksheet);
                worksheet.scrollToRow(60);
                check(worksheet);
                worksheet.scrollToRow(0);
                check(worksheet);
            });
        }
    }

    /** Count the cells that are created while the handler runs for each cell, in the first load and in a far scroll. */
    function countCells(handle: (worksheet: Worksheet, x: number, y: number) => void, event = 'oncreatecell', columnWindow = false) {
        let cells = 0;
        const { worksheet } = build(
            { count: 5000, columnWindow, row: (y) => [y, '=1+1', ''] },
            {},
            {
                oncreatecell: (instance, td, x, y) => {
                    cells++;
                    if (event === 'oncreatecell') {
                        handle(instance as Worksheet, Number(x), Number(y));
                    }
                },
                onbeforeformula: (instance, formula, x, y) => {
                    if (event === 'onbeforeformula') {
                        handle(instance as Worksheet, Number(x), Number(y));
                    }
                },
            }
        );
        const load = cells;
        cells = 0;
        worksheet.scrollToRow(1500);
        check(worksheet);
        return { worksheet, load, scroll: cells, size: 3 * worksheet.tbody.querySelectorAll('tr[data-y]').length };
    }

    for (const event of ['oncreatecell', 'onbeforeformula']) {
        for (const [name, handle, result] of [
            ['setFreeze', (w) => w.options.freezeRows !== 2 && w.setFreeze(2), (w) => expect(w.options.freezeRows).to.equal(2)],
            ['setFreeze without a check', (w) => w.setFreeze(2), (w) => expect(w.options.freezeRows).to.equal(2)],
            ['resetRows', (w) => w.rows.length !== 4000 && w.resetRows({ count: 4000 }), (w) => expect(w.rows.length).to.equal(4000)],
            ['resetRows without a check', (w) => w.resetRows({ count: 4000 }), (w) => expect(w.rows.length).to.equal(4000)],
            ['renderRows', (w) => w.renderRows(), () => {}],
            ['refreshRows for its row', (w, x, y) => w.refreshRows(y, y), () => {}],
            ['refreshRows for the first row', (w) => w.refreshRows(0, 0), () => {}],
            ['hideColumn', (w) => w.hideColumn(0), (w) => expect(w.records[1500][0].element.style.display).to.equal('none')],
        ] as [string, (worksheet: Worksheet, x: number, y: number) => void, (worksheet: Worksheet) => void][]) {
            it(`makes one change for all cells when ${event} calls ${name}`, () => {
                const { worksheet, load, scroll, size } = countCells(handle, event);
                result(worksheet);
                expect(load).to.be.at.most(2 * size);
                expect(scroll).to.be.at.most(2 * size);
            });
        }
    }

    it('ends when a handler always wants another change', () => {
        let rows = 1000;
        const { load, size } = countCells((worksheet) => worksheet.resetRows({ count: ++rows }));
        expect(load).to.be.at.most(10 * size);
        expect(countCells((worksheet, x) => worksheet.scrollToColumn(x), 'oncreatecell', true).load).to.be.at.most(10 * size);
    });

    it('does each of the different calls of the handlers', () => {
        const { worksheet } = countCells((w, x, y) => {
            if (x === 0 && y === 3) {
                w.setFreeze(1);
                w.setFreeze(undefined, 1);
                w.hideColumn(1);
                w.hideColumn(2);
                w.showColumn(1);
            }
        });
        expect([worksheet.options.freezeRows, worksheet.options.freezeColumns]).to.eql([1, 1]);
        expect(worksheet.records[1500].map(({ element }) => element.style.display)).to.eql(['', '', 'none']);
    });

    it('refreshes each row that the handlers give', () => {
        let values = 0;
        let armed = false;
        const { worksheet } = build(
            { count: 100, row: () => [values, '', ''] },
            {},
            {
                oncreatecell: (instance, td, x, y) => {
                    if (armed && Number(x) === 0 && Number(y) === 20) {
                        armed = false;
                        values = 1;
                        for (const [from, to] of [
                            [4, 5],
                            [1, 2],
                            [3, 3],
                            [8, 8],
                            [9, 7],
                        ]) {
                            instance.refreshRows(from, to);
                        }
                    }
                },
            }
        );
        armed = true;
        worksheet.refreshRows(20, 20);
        const shown = worksheet.records.map((row) => row[0].element.textContent);
        expect(shown.slice(0, 10)).to.eql(['0', '1', '1', '1', '1', '1', '0', '0', '1', '0']);
    });

    it('gives each row its height when the handler sets the height of every row', () => {
        const { worksheet } = build(
            { count: 1000, row: (y) => [y + 1, '', ''] },
            {},
            { oncreatecell: (instance, td, x, y) => void (Number(x) === 0 && instance.setHeight(Number(y), 50)) }
        );
        for (const y of [0, 40, 500, 20]) {
            worksheet.scrollToRow(y);
            check(worksheet);
            const [from, to] = worksheet.rowWindow()!;
            expect([worksheet.rows[from].element.style.height, worksheet.rows[to].element.style.height]).to.eql(['50px', '50px']);
        }
    });

    it('keeps no values of rows that are not in the table when the handler throws an error', () => {
        let armed = false;
        const { worksheet } = build(
            { count: 1000, row: (y) => [y + 1, '', ''] },
            {},
            {
                oncreatecell: (instance, td, x, y) => {
                    if (armed && Number(y) === 42) {
                        throw new Error('handler');
                    }
                },
            }
        );
        armed = true;
        expect(() => worksheet.scrollToRow(40)).to.throw('handler');
        const inTable = Array.from(worksheet.tbody.querySelectorAll('tr[data-y]'), (row) => row.getAttribute('data-y'));
        expect(Object.keys(worksheet.options.data)).to.eql(inTable);
        armed = false;
        worksheet.scrollToRow(41);
        check(worksheet);
    });
});
