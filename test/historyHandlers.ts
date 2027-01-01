import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

type Handler = (worksheet: Jspreadsheet.WorksheetInstance) => void;

/** Load a table with two rows on each page. The handler of an event runs once, after listen. */
function load(name: 'onbeforechange' | 'onchange' | 'onafterchanges' | 'oneditionend', handler: Handler, options: Partial<Jspreadsheet.WorksheetOptions> = {}) {
    let listens = false;
    const worksheet = jspreadsheet(root, {
        confirm: () => true,
        worksheets: [
            {
                data: [
                    ['a', 1],
                    ['b', 2],
                    ['c', 3],
                    ['d', 4],
                ],
                pagination: 2,
                ...options,
            },
        ],
        [name]: (instance: Jspreadsheet.WorksheetInstance) => {
            if (listens) {
                listens = false;
                handler(instance);
            }
        },
    })[0];
    return { worksheet, listen: () => void (listens = true), isDone: () => !listens };
}

/** Open an editor in the first column, and type a text. */
function edit(worksheet: Worksheet, row: number, text?: string) {
    worksheet.page(Math.floor(row / 2));
    worksheet.openEditor(worksheet.getCellFromCoords(0, row));
    if (text !== undefined) {
        (worksheet.editor.cell!.children[0] as HTMLInputElement).value = text;
    }
}

/** Undo or redo all steps. */
function all(worksheet: Worksheet, direction: 'undo' | 'redo') {
    while (direction === 'undo' ? worksheet.history.canUndo() : worksheet.history.canRedo()) {
        worksheet[direction]();
    }
}

describe('An undo or a redo in a handler while a merged range waits (issue #363)', () => {
    /** Move the row of a merged range away, and undo the move while the handler runs. */
    function undoMove(handler: Handler, setUp: Handler = () => {}, options: Partial<Jspreadsheet.WorksheetOptions> = {}) {
        const { worksheet, listen, isDone } = load('oneditionend', handler, options);
        setUp(worksheet);
        worksheet.moveRow(0, 3);
        edit(worksheet, 3);
        listen();
        worksheet.undo();
        expect(isDone()).to.equal(true);
        return worksheet;
    }

    it('keeps the range split when the handler redoes the move', () => {
        const worksheet = undoMove(
            (instance) => instance.redo(),
            () => {},
            { mergeCells: { A1: [2, 1] } }
        );
        expect(worksheet.getColumnData(0)).to.eql(['b', 'c', 'd', 'a']);
        expect(worksheet.getMerge()).to.eql({});
        worksheet.undo();
        expect(worksheet.getMerge()).to.eql({ A1: [2, 1] });
    });

    it('gives the range back when the handler redoes the move and undoes it again', () => {
        const worksheet = undoMove(
            (instance) => {
                instance.redo();
                instance.undo();
            },
            () => {},
            { mergeCells: { A1: [2, 1] } }
        );
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'c', 'd']);
        expect(worksheet.getMerge()).to.eql({ A1: [2, 1] });
    });

    it('does not give the range back when the handler undoes its setMerge', () => {
        const worksheet = undoMove(
            (instance) => instance.undo(),
            (instance) => void instance.setMerge('A1', 2, 1)
        );
        expect(worksheet.getMerge()).to.eql({});
        expect(worksheet.history.canUndo()).to.equal(false);
        all(worksheet, 'redo');
        expect(worksheet.getColumnData(0)).to.eql(['b', 'c', 'd', 'a']);
        all(worksheet, 'undo');
        expect(worksheet.getMerge()).to.eql({});
        expect(worksheet.getValue('B1')).to.equal(1);
    });
});

describe('A redo of an insert in a handler of the save (issue #366)', () => {
    for (const [name, insert, cell] of [
        ['row', (instance) => void instance.insertRow(1, 0, true), 'B1'],
        ['column', (instance) => void instance.insertColumn(1, 0, true), 'A1'],
    ] as [string, Handler, string][]) {
        it(`keeps no step for a value that the redo of the ${name} removed`, () => {
            const { worksheet, listen, isDone } = load('onafterchanges', (instance) => {
                instance.setValue(cell, 'H');
                instance.undo();
                instance.redo();
                expect(instance.getValue(cell)).to.equal('');
            });
            const start = worksheet.getData();
            insert(worksheet);
            edit(worksheet, 1, 'E');
            listen();
            // Takes the row of the editor from the page
            worksheet.shiftRows(1, 1, true);
            expect(isDone()).to.equal(true);
            const end = worksheet.getData();
            expect(end.flat()).to.not.include('H');
            all(worksheet, 'undo');
            expect(worksheet.getData().length).to.equal(start.length + 1);
            all(worksheet, 'redo');
            expect(worksheet.getData()).to.eql(end);
        });
    }

    it('keeps the step of a value that the handler sets after the redo', () => {
        const { worksheet, listen } = load('onafterchanges', (instance) => {
            instance.setValue('B1', 'H');
            instance.undo();
            instance.redo();
            instance.setValue('B1', 'I');
        });
        worksheet.insertRow(1, 0, true);
        worksheet.undo();
        edit(worksheet, 1, 'E');
        listen();
        worksheet.redo();
        expect(worksheet.getValue('B1')).to.equal('I');
        worksheet.undo();
        expect(worksheet.getValue('B1')).to.equal('');
        worksheet.redo();
        expect(worksheet.getValue('B1')).to.equal('I');
    });
});

describe('The step of a save whose handler throws during an undo (issue #367)', () => {
    /** Delete a row, and run an action that takes the row of the editor from the page, while the handler throws. */
    function save(action: Handler) {
        const { worksheet, listen, isDone } = load('onchange', () => {
            throw new Error('handler');
        });
        worksheet.deleteRow(0, 1);
        edit(worksheet, 1, 'E');
        listen();
        expect(() => action(worksheet)).to.throw('handler');
        expect(isDone()).to.equal(true);
        return worksheet;
    }

    it('takes the value back after an error in an undo', () => {
        const worksheet = save((instance) => instance.undo());
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'E', 'd']);
        all(worksheet, 'undo');
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'c', 'd']);
        all(worksheet, 'redo');
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'E', 'd']);
    });

    it('takes the value back after an error in shiftRows', () => {
        const worksheet = save((instance) => instance.shiftRows(0, 1, true));
        expect(worksheet.getColumnData(0)).to.eql(['', 'b', 'E', 'd']);
        worksheet.undo();
        expect(worksheet.getColumnData(0)).to.eql(['', 'b', 'c', 'd']);
    });
});
