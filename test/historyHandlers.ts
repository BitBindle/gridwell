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

describe('The step of a value whose render function throws (issue #377)', () => {
    /** Load a table whose render function throws for E. */
    function loadRender(column: Partial<Jspreadsheet.Column> = {}, data: Jspreadsheet.CellValue[][] = [['a'], ['b'], ['c'], ['d']]) {
        const worksheet = jspreadsheet(root, {
            confirm: () => true,
            worksheets: [
                {
                    data,
                    columns: [
                        {
                            ...column,
                            render(cell, value) {
                                if (value === 'E') {
                                    throw new Error('render');
                                }
                            },
                        },
                    ],
                    pagination: 2,
                },
            ],
        })[0];
        return worksheet;
    }

    it('takes the value back after setValue', () => {
        const worksheet = loadRender();
        expect(() => worksheet.setValue('A1', 'E')).to.throw('render');
        expect(worksheet.getValue('A1')).to.equal('E');
        expect(worksheet.history.records.length).to.equal(1);
        worksheet.undo();
        expect(worksheet.getValue('A1')).to.equal('a');
        expect(worksheet.getCellFromCoords(0, 0).textContent).to.equal('a');
        expect(worksheet.history.canUndo()).to.equal(false);
    });

    it('takes back all values of a paste', () => {
        const worksheet = loadRender();
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        expect(() => worksheet.paste(0, 0, 'x\nE\ny')).to.throw('render');
        expect(worksheet.getColumnData(0)).to.eql(['x', 'E', 'y', 'd']);
        worksheet.undo();
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'c', 'd']);
    });

    it('takes the value back after a save during an undo', () => {
        const worksheet = loadRender();
        worksheet.deleteRow(0, 1);
        edit(worksheet, 1, 'E');
        expect(() => worksheet.undo()).to.throw('render');
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'E', 'd']);
        all(worksheet, 'undo');
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'c', 'd']);
    });

    it('gives the caller the first error when a formula throws too', () => {
        for (const source of ['render', 'onchange']) {
            for (const name of ['setValue', 'paste', 'fill']) {
                const worksheet = jspreadsheet(root, {
                    worksheets: [
                        {
                            data: [
                                ['E', ''],
                                ['', '=A2'],
                            ],
                            columns: [{}, {}],
                        },
                    ],
                    onchange() {
                        if (source === 'onchange') {
                            worksheet.parent.config.onchange = undefined;
                            throw new Error('first');
                        }
                    },
                })[0];
                worksheet.options.columns![0].render = () => {
                    if (source === 'render') {
                        throw new Error('first');
                    }
                };
                worksheet.options.columns![1].render = () => {
                    throw new Error('second');
                };
                expect(() => {
                    if (name === 'setValue') {
                        worksheet.setValue('A2', 'E');
                    } else if (name === 'paste') {
                        worksheet.paste(0, 1, 'E');
                    } else {
                        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
                        const cell = worksheet.getCellFromCoords(0, 1);
                        worksheet.pointer.fill(cell, cell);
                    }
                }, `${source} ${name}`).to.throw('first');
                expect(worksheet.getValue('A2')).to.equal('E');
            }
        }
    });

    it('adds the same step as without an error for the value that the cell has', () => {
        const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a']], columns: [{ render() {} }] }] })[0];
        worksheet.options.columns![0].render = () => {
            throw new Error('render');
        };
        expect(() => worksheet.setValue('A1', 'a')).to.throw('render');
        const { length } = worksheet.history.records;
        worksheet.options.columns![0].render = () => {};
        worksheet.setValue('A1', 'a');
        expect(worksheet.history.records.length).to.equal(length * 2);
    });
});

describe('The undo of a delete in a handler that checked another radio (issue #378)', () => {
    it('leaves one checked radio, and no step for the other one', () => {
        const data = [
            ['a', true],
            ['b', false],
            ['c', false],
            ['d', false],
        ];
        const { worksheet, listen, isDone } = load(
            'onchange',
            (instance) => {
                instance.setValue('B4', true);
                instance.undo();
            },
            { data, columns: [{}, { type: 'radio' }] }
        );
        worksheet.deleteRow(0, 1);
        edit(worksheet, 1, 'E');
        listen();
        worksheet.shiftRows(0, 1, true);
        expect(isDone()).to.equal(true);
        expect(worksheet.getData()).to.eql([
            ['', false],
            ['a', true],
            ['b', false],
            ['E', false],
            ['d', false],
        ]);
        expect((worksheet.getCellFromCoords(1, 4).children[0] as HTMLInputElement).checked).to.equal(false);
        all(worksheet, 'undo');
        expect(worksheet.getColumnData(1)).to.eql([false, true, false, false, false]);
        all(worksheet, 'redo');
        expect(worksheet.getData()[3]).to.eql(['E', false]);
    });

    const data = () => [
        ['a', true],
        ['b', false],
        ['c', false],
        ['d', false],
    ];
    const columns: Jspreadsheet.Column[] = [{}, { type: 'radio' }];

    for (const [name, change] of [
        ['checked and unchecked one', (w) => [w.setValue('B4', true), w.setValue('B4', false)]],
        ['checked two', (w) => [w.setValue('B3', true), w.setValue('B4', true)]],
    ] as [string, (worksheet: Jspreadsheet.WorksheetInstance) => unknown][]) {
        it(`adds no step for the radios when the handler ${name}`, () => {
            const { worksheet, listen } = load(
                'onchange',
                (instance) => {
                    change(instance);
                    instance.undo();
                },
                { data: data(), columns }
            );
            worksheet.deleteRow(0, 1);
            edit(worksheet, 1, 'E');
            listen();
            worksheet.shiftRows(0, 1, true);
            expect(worksheet.getColumnData(1)).to.eql([false, true, false, false, false]);
            all(worksheet, 'undo');
            expect(worksheet.getColumnData(1)).to.eql([false, true, false, false, false]);
            expect(worksheet.getColumnData(0)).to.eql(['', 'a', 'b', 'c', 'd']);
            all(worksheet, 'redo');
            expect(worksheet.getColumnData(1)).to.eql([false, true, false, false, false]);
            expect(worksheet.getColumnData(0)).to.eql(['', 'a', 'b', 'E', 'd']);
        });
    }

    it('completes when the render function throws for the radio', () => {
        let fails = false;
        const { worksheet } = load('onchange', () => {}, {
            data: data(),
            columns: [
                {},
                {
                    type: 'radio',
                    render(cell, value) {
                        if (fails && !value) {
                            fails = false;
                            throw new Error('render');
                        }
                    },
                },
            ],
        });
        worksheet.deleteRow(0, 1);
        worksheet.history.ignore = true;
        worksheet.setValue('B3', true);
        worksheet.history.ignore = false;
        fails = true;
        expect(() => worksheet.undo()).to.throw('render');
        expect(worksheet.getColumnData(1)).to.eql([true, false, false, false]);
        expect(Array.from(worksheet.tbody.children, (row) => row.children[1].textContent).join('')).to.equal('ab');
    });

    it('gives the other radio back with the redo of the delete', () => {
        const { worksheet } = load('onchange', () => {}, { data: data(), columns });
        worksheet.deleteRow(0, 1);
        worksheet.history.ignore = true;
        worksheet.setValue('B3', true);
        worksheet.history.ignore = false;
        worksheet.undo();
        expect(worksheet.getColumnData(1)).to.eql([true, false, false, false]);
        worksheet.redo();
        expect(worksheet.getColumnData(1)).to.eql([false, false, true]);
        expect((worksheet.getCellFromCoords(1, 2).children[0] as HTMLInputElement).checked).to.equal(true);
        // Another radio that is checked before the redo stays
        worksheet.undo();
        worksheet.history.ignore = true;
        worksheet.setValue('B2', true);
        worksheet.history.ignore = false;
        worksheet.redo();
        expect(worksheet.getColumnData(1)).to.eql([true, false, false]);
    });
});
