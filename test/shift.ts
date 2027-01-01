import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

const grid = (rows: number, columns: number) => {
    const data: string[][] = [];
    for (let j = 0; j < rows; j++) {
        const row: string[] = [];
        for (let i = 0; i < columns; i++) {
            row.push(`${String.fromCharCode(65 + i)}${j + 1}`);
        }
        data.push(row);
    }
    return data;
};

const load = (worksheet: Jspreadsheet.WorksheetOptions, options: Partial<Jspreadsheet.SpreadsheetOptions> = {}) => {
    const events: string[] = [];
    const instance = jspreadsheet(root, {
        ...options,
        worksheets: [worksheet],
        onevent(name) {
            events.push(name);
        },
    });
    events.length = 0;
    return { worksheet: instance[0], events };
};

// The events that also occur while ignoreEvents is set report changes of the DOM, not of the data
const dataEvents = (events: string[]) => events.filter((name) => !['onrowsattached', 'oncolumnsattached', 'oneditordetach'].includes(name));

describe('shiftRows', () => {
    let confirm: typeof global.confirm;
    let asked: (string | undefined)[];
    beforeEach(() => {
        confirm = global.confirm;
        asked = [];
        global.confirm = (message) => {
            asked.push(message);
            return false;
        };
    });
    afterEach(() => {
        global.confirm = confirm;
    });

    it('inserts empty rows before a row, without a history record or an event', () => {
        const { worksheet, events } = load({ data: grid(3, 2) });

        expect(worksheet.shiftRows(1, 2, true)).to.equal(undefined);

        expect(worksheet.getData()).to.eql([
            ['A1', 'B1'],
            ['', ''],
            ['', ''],
            ['A2', 'B2'],
            ['A3', 'B3'],
        ]);
        expect(worksheet.rows.length).to.equal(5);
        expect(worksheet.history.records.length).to.equal(0);
        expect(dataEvents(events)).to.eql([]);
        expect(worksheet.parent.ignoreEvents).to.not.equal(true);
        expect(worksheet.history.ignore).to.equal(false);
        expect(worksheet.quiet).to.equal(false);
    });

    it('inserts rows after the last row when the position is the number of rows', () => {
        const { worksheet } = load({ data: grid(2, 2) });

        worksheet.shiftRows(2, 1, true);

        expect(worksheet.getData()).to.eql([
            ['A1', 'B1'],
            ['A2', 'B2'],
            ['', ''],
        ]);
    });

    it('deletes rows, without a history record or an event', () => {
        const { worksheet, events } = load({ data: grid(4, 2) });

        expect(worksheet.shiftRows(1, 2, false)).to.equal(undefined);

        expect(worksheet.getData()).to.eql([
            ['A1', 'B1'],
            ['A4', 'B4'],
        ]);
        expect(worksheet.history.records.length).to.equal(0);
        expect(dataEvents(events)).to.eql([]);
    });

    it('ignores allowInsertRow and allowDeleteRow, which apply to the user', () => {
        const { worksheet } = load({ data: grid(3, 1), allowInsertRow: false, allowDeleteRow: false });

        worksheet.shiftRows(0, 1, true);
        worksheet.shiftRows(3, 1, false);

        expect(worksheet.getData()).to.eql([[''], ['A1'], ['A2']]);
    });

    it('keeps the formula texts, because the source of the change also changed them', () => {
        const { worksheet } = load({
            data: [
                ['1', '=A2'],
                ['2', '=SUM(A1:A2)'],
            ],
        });

        worksheet.shiftRows(1, 1, true);
        expect(worksheet.getValueFromCoords(1, 0, false)).to.equal('=A2');
        expect(worksheet.getValueFromCoords(1, 2, false)).to.equal('=SUM(A1:A2)');

        worksheet.shiftRows(0, 1, false);
        expect(worksheet.getValueFromCoords(1, 1, false)).to.equal('=SUM(A1:A2)');
    });

    it('updates the formula texts of an insertRow call after a shift', () => {
        const { worksheet } = load({
            data: [
                ['1', '=A2'],
                ['2', ''],
            ],
        });

        worksheet.shiftRows(2, 1, true);
        worksheet.insertRow(1, 0, true);

        expect(worksheet.getValueFromCoords(1, 1, false)).to.equal('=A3');
    });

    it('removes a merged range that the change crosses without a question, and moves the others', () => {
        const { worksheet } = load({ data: grid(6, 2), mergeCells: { A1: [1, 3], B5: [1, 2] } });

        worksheet.shiftRows(1, 1, true);

        expect(asked).to.eql([]);
        expect(worksheet.getMerge()).to.eql({ B6: [1, 2] });

        worksheet.shiftRows(0, 1, false);
        expect(worksheet.getMerge()).to.eql({ B5: [1, 2] });
    });

    it('clears the search without a question', () => {
        const { worksheet } = load({ data: grid(3, 1), search: true });
        worksheet.search('A2');

        worksheet.shiftRows(0, 1, true);

        expect(asked).to.eql([]);
        expect(worksheet.getData()).to.eql([[''], ['A1'], ['A2'], ['A3']]);
    });

    it('keeps the selection on its cells', () => {
        const { worksheet } = load({ data: grid(4, 2) });
        worksheet.updateSelectionFromCoords(1, 2, 1, 3);

        worksheet.shiftRows(0, 2, true);
        expect(worksheet.selection.range).to.eql([1, 4, 1, 5]);

        worksheet.shiftRows(0, 1, false);
        expect(worksheet.selection.range).to.eql([1, 3, 1, 4]);
    });

    it('closes an editor in a deleted row without a save', () => {
        const { worksheet } = load({ data: grid(3, 1) });
        worksheet.openEditor(worksheet.records[1][0].element);
        (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'X';

        worksheet.shiftRows(1, 1, false);

        expect(worksheet.editor.cell).to.equal(null);
        expect(worksheet.getData()).to.eql([['A1'], ['A3']]);
        expect(worksheet.history.records.length).to.equal(0);
    });

    it('keeps an editor in a row that moves', () => {
        const { worksheet } = load({ data: grid(3, 1) });
        const cell = worksheet.records[1][0].element;
        worksheet.openEditor(cell);

        worksheet.shiftRows(0, 1, true);

        expect(worksheet.editor.cell).to.equal(cell);
        expect(worksheet.editor.y).to.equal(2);
    });

    it('keeps the events, the history and the questions on after the change', () => {
        const { worksheet, events } = load({ data: grid(3, 1) });

        worksheet.shiftRows(0, 1, true);
        worksheet.insertRow(1, 0, true);

        expect(dataEvents(events)).to.include('oninsertrow');
        expect(worksheet.history.records.length).to.equal(1);
    });

    it('returns false for an argument that is not valid, and changes nothing', () => {
        const { worksheet } = load({ data: grid(2, 1) });

        expect(worksheet.shiftRows(-1, 1, true)).to.equal(false);
        expect(worksheet.shiftRows(3, 1, true)).to.equal(false);
        expect(worksheet.shiftRows(2, 1, false)).to.equal(false);
        expect(worksheet.shiftRows(0, 0, true)).to.equal(false);
        expect(worksheet.shiftRows(0.5, 1, true)).to.equal(false);
        expect(worksheet.getData()).to.eql([['A1'], ['A2']]);
    });

    it('returns false in the row source mode, where the application calls resetRows', () => {
        const { worksheet } = load({ minDimensions: [1, 1], tableOverflow: true, rowSource: { count: 2, row: (y) => [`${y}`] } });

        expect(worksheet.shiftRows(0, 1, true)).to.equal(false);
        expect(worksheet.shiftRows(0, 1, false)).to.equal(false);
    });

    it('restores the flags when the change throws', () => {
        const { worksheet } = load({ data: grid(2, 1) });
        const insert = worksheet.rowManager.insert;
        worksheet.rowManager.insert = () => {
            throw new Error('failed');
        };

        try {
            expect(() => worksheet.shiftRows(0, 1, true)).to.throw('failed');
        } finally {
            worksheet.rowManager.insert = insert;
        }
        expect(worksheet.parent.ignoreEvents).to.not.equal(true);
        expect(worksheet.history.ignore).to.equal(false);
        expect(worksheet.quiet).to.equal(false);
    });
});

describe('shiftColumns', () => {
    let confirm: typeof global.confirm;
    let asked: (string | undefined)[];
    beforeEach(() => {
        confirm = global.confirm;
        asked = [];
        global.confirm = (message) => {
            asked.push(message);
            return false;
        };
    });
    afterEach(() => {
        global.confirm = confirm;
    });

    it('inserts empty columns before a column, without a history record or an event', () => {
        const { worksheet, events } = load({ data: grid(2, 2) });

        expect(worksheet.shiftColumns(1, 2, true)).to.equal(undefined);

        expect(worksheet.getData()).to.eql([
            ['A1', '', '', 'B1'],
            ['A2', '', '', 'B2'],
        ]);
        expect(worksheet.headers.length).to.equal(4);
        expect(worksheet.history.records.length).to.equal(0);
        expect(dataEvents(events)).to.eql([]);
    });

    it('inserts columns after the last column when the position is the number of columns', () => {
        const { worksheet } = load({ data: grid(1, 2) });

        worksheet.shiftColumns(2, 1, true);

        expect(worksheet.getData()).to.eql([['A1', 'B1', '']]);
    });

    it('deletes columns, without a history record or an event', () => {
        const { worksheet, events } = load({ data: grid(1, 4) });

        expect(worksheet.shiftColumns(1, 2, false)).to.equal(undefined);

        expect(worksheet.getData()).to.eql([['A1', 'D1']]);
        expect(worksheet.history.records.length).to.equal(0);
        expect(dataEvents(events)).to.eql([]);
    });

    it('ignores allowInsertColumn and allowDeleteColumn, which apply to the user', () => {
        const { worksheet } = load({ data: grid(1, 2), allowInsertColumn: false, allowDeleteColumn: false });

        worksheet.shiftColumns(0, 1, true);
        worksheet.shiftColumns(2, 1, false);

        expect(worksheet.getData()).to.eql([['', 'A1']]);
    });

    it('keeps the formula texts, because the source of the change also changed them', () => {
        const { worksheet } = load({ data: [['1', '2', '=B1']] });

        worksheet.shiftColumns(1, 1, true);
        expect(worksheet.getValueFromCoords(3, 0, false)).to.equal('=B1');

        worksheet.shiftColumns(0, 1, false);
        expect(worksheet.getValueFromCoords(2, 0, false)).to.equal('=B1');
    });

    it('removes a merged range that the change crosses without a question, and moves the others', () => {
        const { worksheet } = load({ data: grid(2, 6), mergeCells: { A1: [3, 1], E2: [2, 1] } });

        worksheet.shiftColumns(1, 1, true);

        expect(asked).to.eql([]);
        expect(worksheet.getMerge()).to.eql({ F2: [2, 1] });
    });

    it('keeps the selection on its cells', () => {
        const { worksheet } = load({ data: grid(2, 4) });
        worksheet.updateSelectionFromCoords(2, 0, 3, 1);

        worksheet.shiftColumns(0, 1, true);

        expect(worksheet.selection.range).to.eql([3, 0, 4, 1]);
    });

    it('returns false for an argument that is not valid, and changes nothing', () => {
        const { worksheet } = load({ data: grid(1, 2) });

        expect(worksheet.shiftColumns(-1, 1, true)).to.equal(false);
        expect(worksheet.shiftColumns(3, 1, true)).to.equal(false);
        expect(worksheet.shiftColumns(2, 1, false)).to.equal(false);
        expect(worksheet.shiftColumns(0, 0, false)).to.equal(false);
        expect(worksheet.getData()).to.eql([['A1', 'B1']]);
    });
});

describe('The undo history after shiftRows and shiftColumns (issue #308)', () => {
    const all = (worksheet: Worksheet, action: 'undo' | 'redo') => {
        while (action === 'undo' ? worksheet.history.canUndo() : worksheet.history.canRedo()) {
            worksheet[action]();
        }
        return worksheet.getData();
    };
    /** The data without the empty first row and column that shift adds. */
    const inner = (data: Jspreadsheet.CellValue[][]) => data.slice(1).map((row) => row.slice(1));
    const shift = (worksheet: Worksheet) => {
        worksheet.shiftColumns(0, 1, true);
        worksheet.shiftRows(0, 1, true);
    };

    it('changes the same cells in the undo and the redo', () => {
        const { worksheet } = load({ data: [['a', 'b', 'c']] });
        worksheet.setValue('B1', 'x');
        worksheet.shiftColumns(0, 1, true);
        worksheet.undo();
        expect(worksheet.getData()).to.eql([['', 'a', 'b', 'c']]);
        worksheet.shiftColumns(1, 1, false);
        worksheet.redo();
        expect(worksheet.getData()).to.eql([['', 'x', 'c']]);
    });

    const actions: Record<string, (worksheet: Worksheet) => void> = {
        insertRow: (worksheet) => worksheet.insertRow(2, 1, false),
        deleteRow: (worksheet) => worksheet.deleteRow(1, 2),
        moveRow: (worksheet) => worksheet.moveRow(0, 2),
        insertColumn: (worksheet) => worksheet.insertColumn(2, 1, true),
        deleteColumn: (worksheet) => worksheet.deleteColumn(1, 1),
        moveColumn: (worksheet) => worksheet.moveColumn(2, 0),
        setMerge: (worksheet) => worksheet.setMerge('B2', 2, 2),
    };
    for (const [name, action] of Object.entries(actions)) {
        it(`keeps the undo and the redo of ${name} right`, () => {
            const { worksheet } = load({ data: grid(4, 3) });
            action(worksheet);
            const changed = worksheet.getData();
            shift(worksheet);
            expect(inner(all(worksheet, 'undo'))).to.eql(grid(4, 3));
            expect(inner(all(worksheet, 'redo'))).to.eql(changed);
            all(worksheet, 'undo');
            worksheet.shiftRows(0, 1, false);
            worksheet.shiftColumns(0, 1, false);
            expect(all(worksheet, 'redo')).to.eql(changed);
            expect(all(worksheet, 'undo')).to.eql(grid(4, 3));

            // Each row has one element for each cell, in its place
            for (const [y, row] of worksheet.records.entries()) {
                expect(Array.from(worksheet.rows[y].element.children).slice(1)).to.eql(row.map(({ element }) => element));
                expect(row.map(({ element }) => element.textContent)).to.eql(worksheet.getRowData(y));
            }
        });
    }

    it('keeps the undo and the redo of a sort right', () => {
        const { worksheet } = load({ data: grid(4, 2) });
        const rows = () => worksheet.getData().filter((row) => row.some((value) => value !== ''));
        worksheet.orderBy(0, 1);
        const sorted = worksheet.getData();
        worksheet.shiftRows(1, 2, true);
        worksheet.shiftRows(3, 1, false);
        all(worksheet, 'undo');
        expect(rows()).to.eql(grid(4, 2).filter((_, y) => y !== 2));
        worksheet.shiftRows(worksheet.getData().length, 1, true);
        all(worksheet, 'redo');
        expect(rows()).to.eql(sorted.filter((_, y) => y !== 1));

        // Without the column of the sort, the undo and the redo still move the rows
        worksheet.shiftColumns(0, 1, false);
        all(worksheet, 'undo');
        expect(rows()).to.eql([['B1'], ['B2'], ['B4']]);
        all(worksheet, 'redo');
        expect(rows()).to.eql([['B4'], ['B2'], ['B1']]);
    });

    it('keeps the texts of the formulas of a new row in the redo after a shift', () => {
        const { worksheet } = load({ data: grid(2, 2) });
        worksheet.insertRow(['=A1', 'x'], 0, false);
        const text = worksheet.options.data[1][0];
        worksheet.shiftColumns(2, 1, true);
        worksheet.undo();
        worksheet.redo();
        expect(worksheet.options.data[1]).to.eql([text, 'x', '']);
    });

    it('moves widths, heights, titles, styles, comments and selections with their cells', () => {
        const { worksheet } = load({ data: grid(4, 3), columns: [{}, {}, { width: 80, title: 'c' }] });
        worksheet.setWidth(2, 150);
        worksheet.setHeight(2, 60);
        worksheet.setHeader(2, 'new');
        worksheet.setStyle('C3', 'color', 'red');
        worksheet.setComments('C3', 'comment');
        shift(worksheet);
        const state = () => [worksheet.getWidth(3), worksheet.getHeader(3), worksheet.getCell('D4').style.color, worksheet.getComments('D4')];
        const changed = state();
        expect(changed).to.eql([150, 'new', 'red', 'comment']);
        all(worksheet, 'undo');
        expect(state()).to.eql([80, 'c', '', '']);
        all(worksheet, 'redo');
        expect(state()).to.eql(changed);
        expect(worksheet.rows[3].element.style.height).to.equal('60px');
    });

    it('drops the records of deleted cells and keeps the others', () => {
        const { worksheet } = load({ data: grid(4, 2) });
        worksheet.setValue('A1', 'x');
        worksheet.setValue('A3', 'y');
        worksheet.insertRow(1, 1, false);
        worksheet.shiftRows(2, 2, false);
        expect(worksheet.history.records.map(({ action }) => action)).to.eql(['setValue']);
        expect(all(worksheet, 'undo')).to.eql([
            ['A1', 'B1'],
            ['A2', 'B2'],
            ['A4', 'B4'],
        ]);
    });

    it('drops the records of deleted cells also for styles and comments, and keeps the records of the application', () => {
        const { worksheet } = load({ data: grid(3, 1) });
        worksheet.setValue('A1', 'x');
        worksheet.setStyle('A2', 'color', 'red');
        worksheet.setComments('A2', 'comment');
        worksheet.shiftRows(1, 1, false);
        worksheet.undo();
        expect(worksheet.getData()).to.eql([['A1'], ['A3']]);
        expect(worksheet.history.canUndo()).to.equal(false);

        const own = { action: 'tag', column: 'B' };
        worksheet.history.add(own as never);
        worksheet.shiftColumns(1, 1, true);
        expect(worksheet.history.records).to.eql([own]);
    });

    it('keeps the last row and the last column in an undo and a redo, unless the worksheet can be empty', () => {
        const rows = load({ data: grid(1, 1) }).worksheet;
        rows.setValue('A1', 'x');
        rows.insertRow(1, 0, false);
        rows.shiftRows(0, 1, false);
        expect(rows.history.canUndo()).to.equal(false);
        expect(rows.getData()).to.eql([['']]);

        const redone = load({ data: grid(2, 1) }).worksheet;
        redone.deleteRow(1, 1);
        redone.undo();
        redone.shiftRows(0, 1, false);
        expect(redone.history.canRedo()).to.equal(false);

        const columns = load({ data: grid(1, 1) }).worksheet;
        columns.insertColumn(1, 0, false);
        columns.shiftColumns(0, 1, false);
        expect(columns.history.canUndo()).to.equal(false);

        const empty = load({ data: grid(1, 1), allowDeletingAllRows: true }).worksheet;
        empty.insertRow(1, 0, false);
        empty.shiftRows(0, 1, false);
        empty.undo();
        expect(empty.getData()).to.eql([]);
    });

    it('moves the records through many sorts at once', () => {
        const count = 60;
        const { worksheet } = load({ data: Array.from({ length: count }, (_, y) => [`${(y * 37) % count}`, `${(y * 23) % count}`, `r${y}`]) });
        const first = worksheet.getData();
        worksheet.setValue('C31', 'x');
        worksheet.insertRow(2, 40, false);
        for (const column of [0, 1, 0]) {
            worksheet.orderBy(column, 0);
            worksheet.moveRow(3, 30);
        }
        const gone = worksheet.getColumnData(2).slice(10, 40);
        worksheet.shiftRows(10, 30, false);
        const left = first.filter((row) => !gone.includes(row[2]) && !(gone.includes('x') && row[2] === 'r30'));
        expect(all(worksheet, 'undo')).to.eql(left);
    });

    it('undoes older actions after a shift deletes rows that a move and a delete put in other places', () => {
        const { worksheet } = load({ data: grid(5, 2) });
        worksheet.deleteColumn(1);
        worksheet.moveRow(4, 0);
        worksheet.deleteRow(1, 1);
        worksheet.shiftRows(0, 2, false);
        expect(all(worksheet, 'undo')).to.eql([
            ['A1', 'B1'],
            ['A3', 'B3'],
            ['A4', 'B4'],
        ]);
    });

    it('drops the undo of an insert when another source inserts between its rows', () => {
        const { worksheet } = load({ data: grid(2, 1) });
        worksheet.setValue('A1', 'x');
        worksheet.insertRow(2, 0, false);
        worksheet.setValue('A4', 'y');
        worksheet.shiftRows(2, 1, true);
        expect(worksheet.history.records.map(({ action }) => action)).to.eql(['setValue']);
        expect(all(worksheet, 'undo')).to.eql([['x'], [''], [''], [''], ['A2']]);
    });

    it('gives the values of the covered cells back after a shift splits a merged range', () => {
        const { worksheet } = load({ data: grid(2, 2) });
        worksheet.setMerge('A1', 2, 2);
        worksheet.shiftColumns(1, 1, true);
        expect(worksheet.getMerge()).to.eql({});
        expect(all(worksheet, 'undo')).to.eql([
            ['A1', '', 'B1'],
            ['A2', '', 'B2'],
        ]);
    });

    it('keeps the values of deleted cells when a shift drops the redo of an earlier merge', () => {
        for (const remove of [(sheet: Worksheet) => sheet.deleteRow(1, 1), (sheet: Worksheet) => sheet.deleteColumn(0, 1)]) {
            const { worksheet } = load({ data: grid(3, 3) }, { confirm: () => true });
            worksheet.setMerge('A2', 2, 1);
            remove(worksheet);
            all(worksheet, 'undo');
            worksheet.shiftColumns(1, 1, true);
            all(worksheet, 'redo');
            all(worksheet, 'undo');
            expect(worksheet.getData()).to.eql(grid(3, 3).map((row) => [row[0], '', ...row.slice(1)]));
            expect(worksheet.records[1][2].element.textContent).to.equal('B2');
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('gives the first value back in the undo of a call that changes a cell twice', () => {
        const { worksheet } = load({ data: [['a']] });
        worksheet.setValue([
            { x: 0, y: 0, value: 'b' },
            { x: 0, y: 0, value: 'c' },
        ]);
        worksheet.undo();
        expect(worksheet.getData()).to.eql([['a']]);
    });

    describe('with spare rows and columns', () => {
        it('gives the rows and columns of a step their place before the spare ones, also when the shift deletes a spare one', () => {
            const steps = (sheet: Worksheet, shift: () => void) => {
                all(sheet, 'undo');
                all(sheet, 'redo');
                shift();
                const states = [sheet.getData()];
                all(sheet, 'undo');
                states.push(sheet.getData());
                all(sheet, 'redo');
                expect(sheet.getData()).to.eql(states[0]);
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
                return states.map((data) => data.map((row) => row.join()).join('|'));
            };
            const getData = () => [['a'], ['b'], ['c']];

            const rows = load({ data: getData(), minSpareRows: 1 }).worksheet;
            rows.deleteRow(2, 1);
            expect(steps(rows, () => rows.shiftRows(2, 1, false))).to.eql(['a|b|', 'a|b|c|']);

            const both = load({ data: getData(), minSpareRows: 1 }).worksheet;
            both.deleteRow(2, 1);
            expect(steps(both, () => both.shiftRows(1, 2, false))).to.eql(['a|', 'a|c|']);

            const columns = load({ data: [['a', 'b', 'c']], minSpareCols: 1 }).worksheet;
            columns.deleteColumn(2, 1);
            expect(steps(columns, () => columns.shiftColumns(2, 1, false))).to.eql(['a,b,', 'a,b,c,']);

            const value = load({ data: [['a']], minSpareRows: 2 }).worksheet;
            value.setValue('A3', 'x');
            value.deleteRow(4, 1);
            expect(steps(value, () => value.shiftRows(4, 1, false))).to.eql(['a||x||', 'a||']);

            const added = load({ data: getData() }).worksheet;
            added.deleteRow(2, 1);
            added.options.minSpareRows = 1;
            expect(steps(added, () => added.shiftRows(0, 1, true))).to.eql(['|a|b|', '|a|b|c|']);
        });

        it('gives no value of a deleted row or column back in a new spare one', () => {
            for (const spare of [1, 2, 3]) {
                for (const remove of [(sheet: Worksheet) => sheet.shiftRows(2, 1, false), (sheet: Worksheet) => sheet.shiftColumns(2, 1, false)]) {
                    const { worksheet } = load({
                        data: grid(3, 3),
                        minSpareRows: spare,
                        minSpareCols: spare,
                        allowInsertRow: false,
                        allowInsertColumn: false,
                    });
                    expect([worksheet.rows.length, worksheet.headers.length]).to.eql([3, 3]);
                    worksheet.setValue('C3', 'x');
                    remove(worksheet);
                    const shifted = worksheet.getData();
                    expect(shifted.length + shifted[0].length).to.equal(5 + 2 * spare);
                    all(worksheet, 'undo');
                    expect(worksheet.getData()).to.eql(shifted);
                    all(worksheet, 'redo');
                    expect(worksheet.getData()).to.eql(shifted);
                    jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
                }
            }
        });

        it('puts the redo of an insert at the end before the new spare row', () => {
            const { worksheet } = load({ data: [['a']], minSpareRows: 1 });
            worksheet.insertRow(['n'], 0);
            worksheet.undo();
            worksheet.shiftRows(1, 1, false);
            worksheet.redo();
            expect(worksheet.getData()).to.eql([['a'], ['n'], ['']]);
        });

        it('keeps the cells of the steps when the open editor saves during the shift', () => {
            for (const onafterchanges of [undefined, (sheet: Jspreadsheet.WorksheetInstance) => void sheet.insertRow(1, 0, true)]) {
                const { worksheet } = load({ data: [['a'], ['b'], ['c']], minSpareRows: 1, pagination: 2 }, { onafterchanges });
                const before = onafterchanges ? [[''], ['']] : [['']];
                worksheet.setValue('A2', 'x');
                worksheet.page(worksheet.view.countPages() - 1);
                worksheet.openEditor(worksheet.records.at(-1)![0].element);
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'y';
                worksheet.shiftRows(0, 1, true);
                const shifted = worksheet.getData();
                expect(shifted.slice(0, before.length)).to.eql(before);
                all(worksheet, 'undo');
                expect(worksheet.getData().flat().join()).to.contain('a,b,c,');
                all(worksheet, 'redo');
                expect(worksheet.getData()).to.eql(shifted);
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
            }
        });

        it('keeps the steps when the shift deletes the other rows or columns and a spare one', () => {
            const rows = load({ data: [['a']], minSpareRows: 1 }).worksheet;
            rows.insertRow(['n'], 0, true);
            rows.shiftRows(1, 2, false);
            expect(rows.getData()).to.eql([['n'], ['']]);
            rows.undo();
            expect(rows.getData()).to.eql([['']]);
            rows.redo();
            expect(rows.getData()).to.eql([['n'], ['']]);
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);

            const columns = load({ data: [['a', 'b']], minSpareCols: 1 }).worksheet;
            columns.insertColumn(1, 0, true);
            columns.setValue('A1', 'n');
            columns.shiftColumns(1, 3, false);
            expect(columns.getData()).to.eql([['n', '']]);
            all(columns, 'undo');
            expect(columns.getData()).to.eql([['']]);
            all(columns, 'redo');
            expect(columns.getData()).to.eql([['n', '']]);
        });

        it('keeps the cells of the steps when a handler of the save shifts rows too', () => {
            let shifted = false;
            const { worksheet } = load(
                {
                    data: [
                        ['a', '1'],
                        ['b', '2'],
                        ['c', '3'],
                    ],
                    pagination: 3,
                },
                {
                    onafterchanges(instance) {
                        if (worksheet?.editor.isOpen() && !shifted) {
                            shifted = true;
                            instance.shiftRows(3, 1, true);
                        }
                    },
                }
            );
            worksheet.setValue('B3', 'y');
            worksheet.openEditor(worksheet.records[2][0].element);
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            worksheet.shiftRows(0, 1, true);
            expect(worksheet.getColumnData(1)).to.eql(['', '1', '2', '', 'y']);
            all(worksheet, 'undo');
            expect(worksheet.getColumnData(1)).to.eql(['', '1', '2', '', '3']);
        });

        it('stays on the page of a spare row that the shift deletes', () => {
            const { worksheet } = load({ data: grid(4, 1), minSpareRows: 1, pagination: 2 });
            worksheet.page(2);
            worksheet.shiftRows(4, 1, false);
            expect(worksheet.view.pageNumber).to.equal(2);
        });

        it('keeps the cells of the steps when the shift adds more spare rows or columns than it shifts', () => {
            const { worksheet } = load({ data: grid(2, 2), minSpareRows: 1, minSpareCols: 1 });
            worksheet.setValue('B2', 'x');
            worksheet.options.minSpareRows = 3;
            worksheet.options.minSpareCols = 3;
            worksheet.shiftRows(0, 1, true);
            worksheet.shiftColumns(0, 1, true);
            const filled = worksheet.getData();
            expect([filled.length, filled[0].length]).to.eql([6, 6]);
            expect(filled[2].slice(0, 3)).to.eql(['', 'A2', 'x']);
            all(worksheet, 'undo');
            expect(worksheet.getValue('C3')).to.equal('B2');
            all(worksheet, 'redo');
            expect(worksheet.getData()).to.eql(filled);
        });
    });

    describe('when a handler of the editor that saves changes the rows or columns (issue #355)', () => {
        const start = [
            ['a', '0'],
            ['b', '1'],
            ['c', '2'],
            ['d', '3'],
        ];

        /** Change B3, then open the editor in the last row of the first page, with a handler of its save. */
        const open = (handler: (instance: Jspreadsheet.WorksheetInstance) => void, before?: (worksheet: Worksheet) => void) => {
            let saves = false;
            const { worksheet } = load(
                { data: start.map((row) => [...row]), pagination: 2 },
                {
                    onafterchanges(instance) {
                        if (saves) {
                            saves = false;
                            handler(instance);
                        }
                    },
                }
            );
            worksheet.setValue('B3', 'q');
            before?.(worksheet);
            worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            saves = true;
            return worksheet;
        };

        /** Undo and redo all steps, and check the data after each. */
        const check = (worksheet: Worksheet, changed: string, undone: string) => {
            const text = () => (worksheet.getData() as string[][]).map((row) => row.join('')).join('|');
            expect(text()).to.equal(changed);
            all(worksheet, 'undo');
            expect(text()).to.equal(undone);
            all(worksheet, 'redo');
            expect(text()).to.equal(changed);
        };

        it('undoes a move of a row during shiftRows first', () => {
            const worksheet = open((instance) => instance.moveRow(3, 0));
            worksheet.shiftRows(0, 1, true);
            check(worksheet, 'cq||a0|E1|d3', '|a0|b1|c2|d3');
        });

        it('undoes a sort during shiftRows first', () => {
            const worksheet = open((instance) => instance.orderBy(0, 1));
            worksheet.shiftRows(0, 1, true);
            check(worksheet, 'E1|d3|cq|a0|', '|a0|b1|c2|d3');
        });

        for (const [name, handler, moved] of [
            ['a move of a row', (instance) => instance.moveRow(3, 0), '=B4'],
            ['a sort', (instance) => instance.orderBy(0, 1), '=B1'],
            ['a move of a column', (instance) => instance.moveColumn(0, 1), '=A3'],
        ] as [string, (instance: Jspreadsheet.WorksheetInstance) => void, string][]) {
            it(`keeps the references of other formulas after the undo of ${name}`, () => {
                const worksheet = open(handler, (instance) => instance.setValue('B4', '=B3'));
                const formula = () =>
                    worksheet
                        .getData()
                        .flat()
                        .find((value) => `${value}`.startsWith('='));
                worksheet.shiftRows(0, 1, true);
                expect(formula()).to.equal(moved);
                all(worksheet, 'undo');
                expect(worksheet.getValue('B5')).to.equal('3');
                worksheet.redo();
                worksheet.redo();
                expect(formula()).to.equal('=B3');
                all(worksheet, 'redo');
                expect(formula()).to.equal(moved);
            });
        }

        it('unchecks a radio again when shiftRows deletes the row of the checked one', () => {
            const { worksheet } = load({ data: [[true], [false], [false]], columns: [{ type: 'radio' }] });
            worksheet.setValue('A3', true);
            worksheet.shiftRows(2, 1, false);
            all(worksheet, 'undo');
            expect(worksheet.getColumnData(0).map(Boolean)).to.eql([true, false]);
            all(worksheet, 'redo');
            expect(worksheet.getColumnData(0).map(Boolean)).to.eql([false, false]);
        });

        it('unchecks a radio again when the next change in the column is of another cell', () => {
            const { worksheet } = load({ data: [[false], [true], [false], [false]], columns: [{ type: 'radio' }] });
            worksheet.setValue([
                { x: 0, y: 0, value: true },
                { x: 0, y: 2, value: false },
            ]);
            worksheet.shiftRows(0, 1, false);
            worksheet.undo();
            worksheet.redo();
            expect(worksheet.getColumnData(0).map(Boolean)).to.eql([false, false, false]);
        });

        it('unchecks the other radio again when the handler deletes the row of the checked one', () => {
            let saves = false;
            const { worksheet } = load(
                {
                    data: [
                        ['a', true],
                        ['b', false],
                        ['c', false],
                    ],
                    columns: [{}, { type: 'radio' }],
                    pagination: 2,
                },
                {
                    onafterchanges(instance) {
                        if (saves) {
                            saves = false;
                            instance.setValue('B4', true);
                            instance.deleteRow(3, 1);
                        }
                    },
                }
            );
            worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            saves = true;
            worksheet.shiftRows(0, 1, true);
            const radios = () => worksheet.getColumnData(1).map(Boolean);
            expect(radios()).to.eql([false, false, false]);
            all(worksheet, 'undo');
            expect(radios()).to.eql([false, true, false]);
            all(worksheet, 'redo');
            expect(radios()).to.eql([false, false, false]);
        });

        it('asks the questions of a change by the handler during shiftRows', () => {
            let questions = 0;
            const worksheet = open((instance) => {
                instance.setMerge('A4', 1, 2);
                instance.parent.config.confirm = () => {
                    questions++;
                    return false;
                };
                instance.deleteRow(3, 1);
            });
            worksheet.shiftRows(0, 1, true);
            expect(questions).to.equal(1);
            expect(worksheet.getData()).to.have.length(5);
        });

        it('undoes a move of a column during shiftRows first', () => {
            const worksheet = open((instance) => instance.moveColumn(0, 1));
            worksheet.shiftRows(0, 1, true);
            check(worksheet, '|0a|1E|qc|3d', '|a0|b1|c2|d3');
        });

        it('keeps the order of moves and inserts during shiftRows', () => {
            const worksheet = open((instance) => {
                instance.moveRow(3, 0);
                instance.insertRow(1, 1, true);
                instance.moveRow(0, 2);
            });
            worksheet.shiftRows(0, 1, true);
            check(worksheet, '||cq|a0|E1|d3', '||a0|b1|c2|d3');
        });

        // The undo of the delete takes the row of the editor to the next page
        const deleteFirst = (worksheet: Worksheet) => void worksheet.deleteRow(0, 1);

        it('undoes a move of a row during an undo first', () => {
            const worksheet = open((instance) => instance.moveRow(3, 0), deleteFirst);
            worksheet.undo();
            check(worksheet, 'd3|a0|b1|Eq', 'a0|b1|c2|d3');
        });

        it('undoes a sort during an undo first', () => {
            const worksheet = open((instance) => instance.orderBy(1, 1), deleteFirst);
            worksheet.undo();
            check(worksheet, 'Eq|d3|b1|a0', 'a0|b1|c2|d3');
        });

        it('keeps the cells of the steps when the handler inserts a row during an undo', () => {
            const worksheet = open((instance) => instance.insertRow(1, 0, true), deleteFirst);
            worksheet.undo();
            check(worksheet, '|a0|b1|Eq|d3', '|a0|b1|c2|d3');
        });

        it('does not take the move of an undo in the handler for a new step', () => {
            const worksheet = open(
                (instance) => instance.undo(),
                (instance) => void instance.moveColumn(0, 1)
            );
            worksheet.shiftRows(0, 1, true);
            expect(worksheet.history.records.map(({ action }) => action)).to.eql(['setValue', 'setValue']);
            check(worksheet, '|a0|bE|cq|d3', '|a0|b1|c2|d3');
        });

        it('undoes to the value that an undo in the handler gave the saved cell', () => {
            const before = (worksheet: Worksheet) => worksheet.setValue('A2', 'x');
            const undone = open((instance) => instance.undo(), before);
            undone.shiftRows(0, 1, true);
            expect(undone.history.index).to.equal(0);
            expect(undone.getColumnData(0)).to.eql(['', 'a', 'b', 'c', 'd']);
            all(undone, 'undo');
            expect(undone.getData()).to.eql([['', ''], ...start]);
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);

            const changed = open((instance) => {
                instance.undo();
                instance.setValue('A3', 'y');
            }, before);
            changed.shiftRows(0, 1, true);
            check(changed, '|a0|y1|cq|d3', '|a0|b1|c2|d3');
        });

        it('undoes the changes of the handler to the saved cell before the save', () => {
            const worksheet = open((instance) => {
                // The saved cell is in the next row already
                instance.setValue('A3', 'x');
                instance.setValue('A3', 'y');
            });
            worksheet.shiftRows(0, 1, true);
            check(worksheet, '|a0|y1|cq|d3', '|a0|b1|c2|d3');
        });

        for (const [name, first, changed] of [
            ['later', 0, '|a0|E1|MN|d3'],
            ['earlier', 1, '|a0|E1|xN|d3'],
        ] as const) {
            it(`undoes a paste of the handler when onchange changes ${name === 'later' ? 'a later' : 'an earlier'} cell of it`, () => {
                let pastes = false;
                let saves = true;
                const { worksheet } = load(
                    { data: start.map((row) => [...row]), pagination: 2 },
                    {
                        onafterchanges(instance) {
                            if (saves) {
                                saves = false;
                                pastes = true;
                                instance.paste(0, 3, 'M\tN');
                                pastes = false;
                            }
                        },
                        onchange(instance, cell, x) {
                            if (pastes && Number(x) === first) {
                                pastes = false;
                                instance.setValueFromCoords(1 - first, 3, 'x');
                            }
                        },
                    }
                );
                worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
                worksheet.shiftRows(0, 1, true);
                check(worksheet, changed, '|a0|b1|c2|d3');
            });
        }

        it('keeps the references of a formula that a handler sets before the move of a nested handler', () => {
            const worksheet = open(
                (instance) => instance.moveRow(1, 3),
                (instance) => {
                    instance.deleteRow(0, 1);
                    instance.parent.config.onchange = (sheet, cell, x, y, value) => {
                        if (value === 'E') {
                            sheet.setValue([
                                { x: 1, y: 3, value: '=A2' },
                                { x: 0, y: 0, value: 'N' },
                            ]);
                        } else if (value === 'N') {
                            sheet.setValueFromCoords(1, 0, 'M');
                        }
                    };
                }
            );
            worksheet.undo();
            check(worksheet, 'NM|Eq|d=A4|b1', 'a0|b1|c2|d3');
        });

        it('adds no step for a move of the handler while the application ignores the changes', () => {
            const worksheet = open((instance) => instance.moveRow(3, 0));
            worksheet.history.ignore = true;
            worksheet.shiftRows(0, 1, true);
            worksheet.history.ignore = false;
            expect(worksheet.history.records.map(({ action }) => action)).to.eql(['setValue']);
        });

        it('adds no step for a move of a handler that ignores its changes itself', () => {
            const handler = (instance: Jspreadsheet.WorksheetInstance) => {
                instance.history.ignore = true;
                instance.moveRow(3, 0);
                instance.setValue('A1', 'Z');
                instance.history.ignore = false;
            };
            const shifted = open(handler);
            shifted.shiftRows(0, 1, true);
            expect(shifted.getValue('A1')).to.equal('Z');
            expect(shifted.history.records.map(({ action }) => action)).to.eql(['setValue', 'setValue']);
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);

            const undone = open(handler, (instance) => void instance.deleteRow(0, 1));
            undone.undo();
            expect(undone.getValue('A1')).to.equal('Z');
            expect(undone.history.records.map(({ action }) => action)).to.eql(['setValue', 'setValue']);
        });

        it('adds no step for a formula that an undo in the handler gave back', () => {
            const worksheet = open(
                (instance) => {
                    instance.undo();
                    instance.moveRow(3, 0);
                },
                (instance) => {
                    instance.setValue('A3', '=A4');
                    instance.setValue('A3', 'x');
                    instance.deleteRow(0, 1);
                }
            );
            worksheet.undo();
            expect(worksheet.getColumnData(0)).to.eql(['d', 'a', 'b', '=A1']);
            expect(worksheet.history.records.map(({ action }) => action)).to.eql(['setValue', 'setValue', 'moveRow']);
            worksheet.undo();
            expect(worksheet.getColumnData(0)).to.eql(['a', 'b', '=A4', 'd']);
        });

        it('checks the radio again that a handler unchecked', () => {
            let saves = false;
            const { worksheet } = load(
                {
                    data: [
                        ['a', true],
                        ['b', false],
                        ['c', false],
                    ],
                    columns: [{}, { type: 'radio' }],
                    pagination: 2,
                },
                {
                    onafterchanges(instance) {
                        if (saves) {
                            saves = false;
                            instance.setValue('B4', true);
                        }
                    },
                }
            );
            worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            saves = true;
            worksheet.shiftRows(0, 1, true);
            expect(worksheet.getColumnData(1).map(Boolean)).to.eql([false, false, false, true]);
            all(worksheet, 'undo');
            expect(worksheet.getColumnData(1).map(Boolean)).to.eql([false, true, false, false]);
            all(worksheet, 'redo');
            expect(worksheet.getColumnData(1).map(Boolean)).to.eql([false, false, false, true]);
        });

        it('keeps the value of a cell that left the window of the row source mode', () => {
            let saves = false;
            // The application keeps the value of A1
            let first: Jspreadsheet.CellValue = 'a0';
            const { worksheet } = load(
                { columns: [{}], rowSource: { count: 1000, buffer: 5, row: (y) => [y ? `a${y}` : first] }, tableOverflow: true, tableHeight: '200px' },
                {
                    onchange(instance, cell, x, y, value) {
                        first = value!;
                    },
                    onafterchanges(instance) {
                        if (saves) {
                            saves = false;
                            instance.undo();
                            instance.setValue('A1', 'H');
                        }
                    },
                }
            );
            worksheet.setValue('A1', 'one');
            worksheet.setHeight(2, 5000);
            worksheet.content.scrollTop = 2500;
            worksheet.content.dispatchEvent(new Event('scroll'));
            worksheet.openEditor(worksheet.getCellFromCoords(0, 0));
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            saves = true;
            worksheet.undo();
            expect(saves).to.equal(false);
            worksheet.scrollToRow(0);
            expect(worksheet.getValue('A1')).to.equal('H');
            worksheet.undo();
            expect(worksheet.getValue('A1')).to.equal('a0');
            worksheet.redo();
            expect(worksheet.getValue('A1')).to.equal('H');
        });

        describe('when the handler calls redo', () => {
            const undoAll = (worksheet: Worksheet) => {
                all(worksheet, 'undo');
                return (worksheet.getData() as string[][]).map((row) => row.join('')).join('|');
            };
            const first = start.map((row) => row.join('')).join('|');

            it('redoes nothing after the save changed a cell', () => {
                const worksheet = open(
                    (instance) => {
                        expect(instance.history.canRedo()).to.equal(false);
                        instance.redo();
                    },
                    (instance) => void instance.deleteRow(0, 1)
                );
                worksheet.undo();
                expect(worksheet.rows.length).to.equal(4);
                expect(undoAll(worksheet)).to.equal(first);
            });

            it('redoes nothing after the handler changed a cell of a row that the redo deletes', () => {
                const worksheet = open(
                    (instance) => {
                        instance.setValue('B1', 'H');
                        instance.redo();
                    },
                    (instance) => void instance.deleteRow(0, 1)
                );
                worksheet.undo();
                expect(worksheet.getValue('B1')).to.equal('H');
                expect(undoAll(worksheet)).to.equal(first);
            });

            it('redoes the step that the handler undid', () => {
                const worksheet = open(
                    (instance) => {
                        instance.undo();
                        expect(instance.getValue('B3')).to.not.equal('q');
                        instance.redo();
                        expect(instance.getValue('B3')).to.equal('q');
                        instance.redo();
                    },
                    (instance) => void instance.deleteRow(0, 1)
                );
                worksheet.undo();
                expect(worksheet.rows.length).to.equal(4);
                expect(undoAll(worksheet)).to.equal(first);
            });

            it('redoes the step that the handler undid after a delete of rows that drops other steps', () => {
                const worksheet = open(
                    (instance) => {
                        instance.setValue('A1', 'Q');
                        instance.undo();
                        expect(instance.getValue('B4')).to.equal('2');
                        instance.deleteRow(4, 1);
                        instance.redo();
                        expect(instance.getValue('B4')).to.equal('q');
                    },
                    (instance) => {
                        instance.setValue('B4', 'z');
                        instance.undo();
                    }
                );
                worksheet.shiftRows(0, 1, true);
                expect(worksheet.getColumnData(1)).to.include('q');
            });

            /** Undo a delete while an editor closes without a change, with a handler of oneditionend. */
            const undoUnchanged = (handler: (instance: Jspreadsheet.WorksheetInstance) => void) => {
                let ends = false;
                const { worksheet } = load(
                    { data: start.map((row) => [...row]), pagination: 2 },
                    {
                        oneditionend(instance) {
                            if (ends) {
                                ends = false;
                                handler(instance);
                            }
                        },
                    }
                );
                worksheet.deleteRow(0, 1);
                worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
                ends = true;
                worksheet.undo();
                expect(ends).to.equal(false);
                return worksheet;
            };

            it('redoes nothing after a move of the handler', () => {
                const worksheet = undoUnchanged((instance) => {
                    expect(instance.history.canRedo()).to.equal(true);
                    instance.moveRow(3, 0);
                    expect(instance.history.canRedo()).to.equal(false);
                    instance.redo();
                });
                expect(worksheet.rows.length).to.equal(4);
                expect(undoAll(worksheet)).to.equal(first);
            });

            it('redoes the step after a change that the handler hides from the history', () => {
                const worksheet = undoUnchanged((instance) => {
                    instance.history.ignore = true;
                    instance.setValue('B4', 'H');
                    instance.history.ignore = false;
                    expect(instance.history.canRedo()).to.equal(true);
                    instance.redo();
                });
                expect(worksheet.rows.length).to.equal(3);
                expect(worksheet.getValue('B3')).to.equal('H');
            });

            /** Undo in a handler a step that checked the radio B3, after the handler checked B1. */
            const undoRadio = (isReadOnly: boolean) => {
                let saves = false;
                const { worksheet } = load(
                    {
                        data: [
                            ['a', false],
                            ['b', true],
                            ['c', false],
                        ],
                        columns: [{}, { type: 'radio' }],
                        pagination: 2,
                    },
                    {
                        onafterchanges(instance) {
                            if (saves) {
                                saves = false;
                                instance.setValue('B1', true);
                                instance.undo();
                            }
                        },
                    }
                );
                worksheet.setValue('B3', true);
                worksheet.setReadOnly('B3', isReadOnly);
                worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
                saves = true;
                worksheet.shiftRows(0, 1, true);
                expect(saves).to.equal(false);
                return { worksheet, radios: () => worksheet.getColumnData(1).map(Boolean) };
            };

            it('keeps no step for a radio that an undo of the handler unchecked', () => {
                const { worksheet, radios } = undoRadio(false);
                expect(radios()).to.eql([false, false, true, false]);
                all(worksheet, 'undo');
                expect(radios()).to.eql([false, false, true, false]);
                all(worksheet, 'redo');
                expect(radios()).to.eql([false, false, true, false]);
            });

            it('keeps the step of a radio that an undo of the handler did not uncheck', () => {
                const { worksheet, radios } = undoRadio(true);
                expect(radios()).to.eql([true, false, false, false]);
                all(worksheet, 'undo');
                expect(radios()).to.eql([false, false, false, false]);
                all(worksheet, 'redo');
                expect(radios()).to.eql([true, false, false, false]);
            });

            it('redoes the spare rows of a step when the editor saves during its redo', () => {
                let saves = false;
                const { worksheet } = load(
                    { data: [['a'], ['b'], ['c']], minSpareRows: 1, pagination: 2 },
                    {
                        onafterchanges(instance) {
                            if (saves) {
                                saves = false;
                                instance.redo();
                            }
                        },
                    }
                );
                worksheet.setValue('A4', 'd');
                worksheet.insertRow(1, 0, true);
                all(worksheet, 'undo');
                const before = worksheet.getData();
                worksheet.setValue('A4', 'd');
                worksheet.insertRow(1, 0, true);
                worksheet.undo();
                worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
                saves = true;
                worksheet.redo();
                expect(saves).to.equal(false);
                const changed = worksheet.getData();
                expect(changed.flat()).to.eql(['', 'a', 'E', 'c', 'd', '']);
                all(worksheet, 'undo');
                expect(worksheet.getData()).to.eql(before);
                all(worksheet, 'redo');
                expect(worksheet.getData()).to.eql(changed);
            });

            /** Insert a row that adds a spare column, undo it, and redo it with an editor that changes a cell. */
            const redoSpareColumn = (handler: (instance: Jspreadsheet.WorksheetInstance) => void) => {
                let saves = false;
                const { worksheet } = load(
                    {
                        data: [
                            ['a', 1, ''],
                            ['b', 2, ''],
                            ['c', 3, ''],
                            ['d', 4, ''],
                        ],
                        minSpareCols: 1,
                        pagination: 2,
                    },
                    {
                        onafterchanges(instance) {
                            if (saves) {
                                saves = false;
                                handler(instance);
                            }
                        },
                    }
                );
                worksheet.insertRow(['x', 'y', 'z'], 0, true);
                worksheet.undo();
                worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
                saves = true;
                worksheet.redo();
                expect(saves).to.equal(false);
                return worksheet;
            };

            it('redoes a step with a spare column when the editor saves during its redo', () => {
                const worksheet = redoSpareColumn(() => {});
                const changed = worksheet.getData();
                expect(worksheet.getColumnData(0)).to.eql(['x', 'a', 'E', 'c', 'd']);
                all(worksheet, 'undo');
                expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'c', 'd']);
                all(worksheet, 'redo');
                expect(worksheet.getData()).to.eql(changed);
            });

            it('redoes a step with a spare column that the handler undid', () => {
                const worksheet = redoSpareColumn((instance) => {
                    instance.undo();
                    expect(instance.history.canRedo()).to.equal(true);
                    instance.redo();
                });
                expect(worksheet.getColumnData(0)).to.eql(['x', 'a', 'E', 'c', 'd']);
                all(worksheet, 'undo');
                expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'c', 'd']);
            });

            it('ends the redo of a step with a spare column when a handler in it moves a row', () => {
                let ends = 0;
                const { worksheet } = load(
                    {
                        data: [
                            ['a', 1, ''],
                            ['b', 2, ''],
                            ['c', 3, ''],
                            ['d', 4, ''],
                        ],
                        minSpareCols: 1,
                        pagination: 2,
                    },
                    {
                        oneditionend(instance) {
                            if (ends === 1) {
                                ends = 2;
                                instance.openEditor(instance.getCellFromCoords(0, 1));
                                (instance.editor.cell!.children[0] as HTMLInputElement).value = 'F';
                                instance.redo();
                            } else if (ends === 2) {
                                ends = 3;
                                instance.moveRow(3, 2);
                            }
                        },
                    }
                );
                worksheet.insertRow(['x', 'y', 'z'], 0, true);
                worksheet.undo();
                worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
                ends = 1;
                worksheet.shiftRows(0, 1, true);
                expect(ends).to.equal(3);
                expect(worksheet.getColumnData(0)).to.eql(['', 'x', 'b', 'F', 'c', 'd']);
                // With the spare column of the step
                expect(worksheet.headers.length).to.equal(5);
            });

            it('keeps the steps to redo when the save changed nothing', () => {
                const worksheet = open(
                    () => {},
                    (instance) => void instance.deleteRow(0, 1)
                );
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = worksheet.getValue('A2') as string;
                worksheet.undo();
                expect(worksheet.history.canRedo()).to.equal(true);
                worksheet.redo();
                expect(worksheet.rows.length).to.equal(3);
            });
        });

        it('forgets a move before a setData of the handler', () => {
            const worksheet = open((instance) => {
                instance.moveRow(3, 0);
                instance.setData([['n'], ['m'], ['o'], ['p']]);
            });
            worksheet.shiftRows(0, 1, true);
            expect(worksheet.history.canUndo()).to.equal(false);
        });

        it('keeps the steps when the handler moves a spare row and the worksheet adds one', () => {
            let saves = false;
            const { worksheet } = load(
                { data: [['a'], ['b'], ['c']], minSpareRows: 2, pagination: 2 },
                {
                    onafterchanges(instance) {
                        if (saves) {
                            saves = false;
                            instance.moveRow(instance.rows.length - 1, 0);
                        }
                    },
                }
            );
            worksheet.setValue('A4', 'd');
            worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            saves = true;
            worksheet.shiftRows(0, 1, true);
            const filled = worksheet.getData();
            all(worksheet, 'undo');
            expect((worksheet.getData() as string[][]).flat().filter(Boolean)).to.eql(['a', 'b', 'c']);
            all(worksheet, 'redo');
            expect(worksheet.getData()).to.eql(filled);
        });

        describe('while a search clears', () => {
            /** Search z, open the editor in the last result, and undo with a handler of its save. */
            const searched = (
                before: (worksheet: Worksheet) => void,
                handler: (instance: Jspreadsheet.WorksheetInstance) => void,
                confirm: (message: string) => boolean = () => true,
                options: Partial<Jspreadsheet.WorksheetOptions> = {}
            ) => {
                let saves = false;
                const { worksheet } = load(
                    { data: ['az', 'b', 'cz', 'dz', 'ez'].map((text) => [text]), search: true, pagination: 1, ...options },
                    {
                        confirm: (message) => !saves || confirm(message),
                        onafterchanges(instance) {
                            if (saves) {
                                saves = false;
                                handler(instance);
                            }
                        },
                    }
                );
                before(worksheet);
                worksheet.search('z');
                const last = worksheet.view.results!.at(-1)!;
                worksheet.page(worksheet.view.results!.length - 1);
                worksheet.openEditor(worksheet.getCellFromCoords(0, last));
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
                saves = true;
                worksheet.undo();
                saves = false;
                return worksheet;
            };

            it('undoes the sort of the handler and the delete', () => {
                const worksheet = searched(
                    (instance) => void instance.deleteRow(0, 1),
                    (instance) => void instance.orderBy(0, 1)
                );
                check(worksheet, 'az|b|cz|dz|E', 'az|b|cz|dz|ez');
            });

            it('undoes the move of the handler and the insert', () => {
                const worksheet = searched(
                    (instance) => void instance.insertRow(1, 0, true),
                    (instance) => void instance.moveRow(5, 4)
                );
                check(worksheet, 'az|b|cz|dz|E', 'az|b|cz|dz|ez');
            });

            it('undoes the move of the handler and the move before it', () => {
                const worksheet = searched(
                    (instance) => void instance.moveRow(0, 1),
                    (instance) => void instance.moveRow(3, 0)
                );
                check(worksheet, 'az|b|cz|dz|E', 'az|b|cz|dz|ez');
            });

            it('redoes nothing after the save changed a cell, as after a click on the redo button', () => {
                let changes = false;
                const { worksheet } = load(
                    { data: ['az', 'b', 'cz', 'dz'].map((text) => [text]), search: true, pagination: 1 },
                    {
                        onafterchanges(instance) {
                            if (changes) {
                                changes = false;
                                instance.setValue('A2', 'H');
                            }
                        },
                    }
                );
                worksheet.deleteRow(1, 1);
                worksheet.undo();
                worksheet.search('z');
                worksheet.page(2);
                worksheet.openEditor(worksheet.getCellFromCoords(0, 3));
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
                changes = true;
                worksheet.redo();
                expect(changes).to.equal(false);
                check(worksheet, 'az|H|cz|E', 'az|b|cz|dz');
            });

            it('keeps the merged ranges when the redo of a move does nothing after a save', () => {
                const { worksheet } = load(
                    {
                        data: [
                            ['az', 1],
                            ['bz', ''],
                            ['c', 3],
                            ['dz', 4],
                        ],
                        search: true,
                        pagination: 1,
                        mergeCells: { B1: [1, 2] },
                    },
                    { confirm: () => true }
                );
                worksheet.moveRow(0, 2);
                worksheet.undo();
                worksheet.search('z');
                worksheet.page(2);
                worksheet.openEditor(worksheet.getCellFromCoords(0, 3));
                (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
                worksheet.redo();
                expect(worksheet.getColumnData(0)).to.eql(['az', 'bz', 'c', 'E']);
                expect(worksheet.getMerge()).to.eql({ B1: [1, 2] });
                all(worksheet, 'undo');
                expect(worksheet.getMerge()).to.eql({ B1: [1, 2] });
            });

            it('asks before the undo of a move splits a range that the handler merged', () => {
                let ends = false;
                const questions: string[] = [];
                const { worksheet } = load(
                    {
                        data: [
                            ['az', 1],
                            ['bz', ''],
                            ['c', ''],
                            ['dz', 4],
                            ['e', 5],
                            ['fz', 6],
                        ],
                        search: true,
                        pagination: 1,
                    },
                    {
                        confirm(message) {
                            questions.push(message);
                            return !message.includes('merged');
                        },
                        oneditionend(instance) {
                            if (ends) {
                                ends = false;
                                instance.setMerge('B1', 1, 3);
                            }
                        },
                    }
                );
                worksheet.moveRow(0, 2);
                worksheet.search('z');
                worksheet.page(3);
                worksheet.openEditor(worksheet.getCellFromCoords(0, 5));
                ends = true;
                worksheet.undo();
                expect(questions.length).to.equal(2);
                expect(worksheet.getMerge()).to.eql({ B1: [1, 3] });
                expect(worksheet.getColumnData(0)).to.eql(['bz', 'c', 'az', 'dz', 'e', 'fz']);
            });

            it('undoes nothing when the user keeps the search', () => {
                let questions = 0;
                const worksheet = searched(
                    (instance) => void instance.moveRow(0, 1),
                    () => undefined,
                    () => {
                        questions++;
                        return false;
                    }
                );
                expect(questions).to.equal(1);
                expect(worksheet.view.results).to.eql([1, 2, 3, 4]);
                expect(worksheet.editor.isOpen()).to.equal(true);
                expect(worksheet.getData()).to.eql([['b'], ['az'], ['cz'], ['dz'], ['ez']]);
                expect(worksheet.history.canUndo()).to.equal(true);
            });

            it('asks for merged ranges before the search, as moveRow does', () => {
                const questions: string[] = [];
                const worksheet = searched(
                    (instance) => {
                        instance.moveRow(0, 1);
                        instance.replaceMerges({ A1: [1, 2] });
                    },
                    () => undefined,
                    (message) => {
                        questions.push(message);
                        return !message.includes('merged');
                    }
                );
                expect(questions).to.eql(['This action will destroy any existing merged cells. Are you sure?']);
                expect(worksheet.view.results).to.eql([2, 3, 4]);
                expect(worksheet.editor.isOpen()).to.equal(true);
                expect(worksheet.getMerge()).to.eql({ A1: [1, 2] });
            });

            it('asks nothing when the undo of spare rows clears the search', () => {
                let questions = 0;
                const worksheet = searched(
                    (instance) => void instance.moveRow(5, 0),
                    () => undefined,
                    () => {
                        questions++;
                        return true;
                    },
                    { minSpareRows: 1 }
                );
                expect(questions).to.equal(0);
                expect(worksheet.getColumnData(0)).to.eql(['az', 'b', 'cz', 'dz', 'E', '']);
            });

            it('keeps the search when there is nothing to undo', () => {
                const worksheet = searched(
                    (instance) => {
                        instance.setValue('A6', 'fz');
                        instance.shiftRows(5, 1, false);
                    },
                    () => undefined,
                    undefined,
                    { minSpareRows: 1 }
                );
                expect(worksheet.history.canUndo()).to.equal(false);
                expect(worksheet.view.results).to.eql([0, 2, 3, 4]);
                expect(worksheet.editor.isOpen()).to.equal(true);
            });

            it('closes an editor in a row that the undo removes, without a save', () => {
                let saved = false;
                const worksheet = searched(
                    (instance) => void instance.insertRow(['nz'], 4, false),
                    () => {
                        saved = true;
                    }
                );
                expect(saved).to.equal(false);
                expect(worksheet.editor.isOpen()).to.equal(false);
                expect(worksheet.getData()).to.eql([['az'], ['b'], ['cz'], ['dz'], ['ez']]);
            });
        });

        it('keeps the cells of the steps when the handler deletes a row during a redo', () => {
            const worksheet = open(
                (instance) => instance.deleteRow(1, 1),
                (instance) => {
                    instance.insertRow(1, 0, true);
                    instance.undo();
                }
            );
            worksheet.redo();
            check(worksheet, '|E1|cq|d3', 'b1|c2|d3');
        });
    });
});
