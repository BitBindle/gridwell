import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

// jsdom has no execCommand, which a copy calls. The library does not read its result.
global.document.execCommand = function execCommandMock() {
    return true;
};

const names = () => [
    ['a1', 'b1'],
    ['a2', 'b2'],
    ['a3', 'b3'],
    ['a4', 'b4'],
];

describe('The history of changes with handlers that change the worksheet', () => {
    /** Create a worksheet whose handler runs once, at the change to `new`. */
    function load(handler: (worksheet: Worksheet, x: number, y: number) => void, options: Partial<Jspreadsheet.WorksheetOptions> = {}) {
        return jspreadsheet(root, {
            worksheets: [{ data: names(), ...options }],
            onchange: (worksheet, cell, x, y, value) => {
                if (value === 'new') {
                    handler(worksheet as Worksheet, Number(x), Number(y));
                }
            },
        })[0];
    }

    /** Undo all the records and redo them. Check the data, and return the number of the records. */
    function checkUndoAndRedo(worksheet: Worksheet, before: unknown) {
        const after = worksheet.getData();
        const steps = worksheet.history.records.length;
        for (let i = 0; i < steps; i++) {
            worksheet.undo();
        }
        expect(worksheet.getData()).to.eql(before);
        for (let i = 0; i < steps; i++) {
            worksheet.redo();
        }
        expect(worksheet.getData()).to.eql(after);
        return steps;
    }

    const handlers: [string, (worksheet: Worksheet, x: number, y: number) => void][] = [
        ['inserts a row', (worksheet) => worksheet.insertRow(1, 0, true)],
        ['inserts a column', (worksheet) => worksheet.insertColumn(1, 0, true)],
        ['deletes another row', (worksheet) => worksheet.deleteRow(0)],
        ['deletes the changed row', (worksheet, x, y) => worksheet.deleteRow(y)],
        ['moves a row', (worksheet) => worksheet.moveRow(0, 3)],
        ['moves a column', (worksheet) => worksheet.moveColumn(0, 1)],
        ['sorts the rows', (worksheet) => worksheet.orderBy(0, 1)],
        ['merges the cell', (worksheet) => worksheet.setMerge('A1', 2, 3)],
    ];

    for (const [name, handler] of handlers) {
        it(`undoes a setValue when a handler ${name}`, () => {
            const worksheet = load(handler);
            worksheet.setValue('A2', 'new');
            expect(checkUndoAndRedo(worksheet, names())).to.equal(2);
        });

        it(`undoes a setValue of more cells when a handler ${name}`, () => {
            const worksheet = load(handler);
            worksheet.setValue([
                { x: 0, y: 1, value: 'first' },
                { x: 1, y: 1, value: 'new' },
                { x: 0, y: 2, value: 'last' },
            ]);
            expect(checkUndoAndRedo(worksheet, names())).to.equal(3);
        });

        it(`undoes a paste when a handler ${name}`, () => {
            const worksheet = load(handler);
            worksheet.paste(0, 1, 'first\tnew\nlast');
            expect(checkUndoAndRedo(worksheet, names())).to.equal(3);
        });

        it(`undoes a fill when a handler ${name}`, () => {
            const before = names();
            before[0][0] = 'new';
            // The fill stops at a cell with a value
            before[1][0] = '';
            const worksheet = load(handler, { data: before.map((row) => [...row]) });
            worksheet.updateSelectionFromCoords(0, 0, 0, 0);
            worksheet.pointer.fill(worksheet.getCell('A2'), worksheet.getCell('A2'));
            expect(checkUndoAndRedo(worksheet, before)).to.equal(2);
        });
    }

    it('keeps one step for the change when the handler changes the same cell again', () => {
        const worksheet = load((instance, x, y) => instance.setValueFromCoords(x, y, 'other'));
        worksheet.paste(0, 0, 'first\nnew\nlast');
        expect(worksheet.getColumnData(0)).to.eql(['first', 'other', 'last', 'a4']);
        expect(checkUndoAndRedo(worksheet, names())).to.equal(1);
    });

    it('keeps one step for the change when the handler changes another cell or adds a last row', () => {
        const worksheet = load((instance) => {
            instance.setValue('B4', 'handler');
            instance.insertRow();
        });
        worksheet.paste(0, 0, 'first\nnew\nlast');
        expect(worksheet.history.records.map(({ action }) => action)).to.eql(['setValue', 'insertRow', 'setValue']);
        worksheet.undo();
        expect(worksheet.getColumnData(0)).to.eql(['a1', 'a2', 'a3', 'a4', '']);
        worksheet.undo();
        worksheet.undo();
        expect(worksheet.getData()).to.eql(names());
    });

    it('gives the styles of a paste to the cells where they were', () => {
        const before = names();
        before[1][1] = 'new';
        const worksheet = load((instance) => instance.insertRow(1, 0, true), { data: before.map((row) => [...row]) });
        const red = () =>
            Object.entries(worksheet.getStyle() as Record<string, string>)
                .filter(([, style]) => style?.includes('red'))
                .map(([cell]) => cell);
        worksheet.setStyle('B1', 'color', 'red');
        worksheet.updateSelectionFromCoords(1, 0, 1, 1);
        worksheet.copy();
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.paste(0, 1, 'b1\nnew');
        expect(worksheet.getColumnData(0)).to.eql(['', 'a1', 'b1', 'new', 'a4']);
        while (worksheet.history.index > 0) {
            worksheet.undo();
        }
        expect(worksheet.getData()).to.eql(before);
        expect(red()).to.eql(['B1']);
    });

    for (const [name, remove, column] of [
        ['rows', (worksheet: Worksheet) => worksheet.deleteRow(1, 3), ['first']],
        ['columns', (worksheet: Worksheet) => worksheet.deleteColumn(0), ['new', 'b2', 'b3', 'b4']],
    ] as const) {
        it(`leaves out the changes of cells whose ${name} a handler deletes`, () => {
            const change = (action: (worksheet: Worksheet) => void) => {
                const worksheet = load(remove, { allowInsertRow: false, allowInsertColumn: false });
                action(worksheet);
                expect(worksheet.getColumnData(0)).to.eql(column);
                checkUndoAndRedo(worksheet, names());
            };
            change((worksheet) => worksheet.paste(0, 0, name === 'rows' ? 'first\tnew\nx\ty\nz' : 'first\tnew\tx'));
            change((worksheet) =>
                worksheet.setValue([
                    { x: 0, y: 0, value: 'first' },
                    { x: 1, y: 0, value: 'new' },
                    ...(name === 'rows' ? [{ x: 0, y: 3, value: 'x' }] : [{ x: 1, y: 1, value: 'y' }]),
                ])
            );
        });
    }

    it('moves the change when a handler calls shiftRows', () => {
        const worksheet = load((instance) => instance.shiftRows(0, 1, true));
        worksheet.setValue('A2', 'new');
        worksheet.undo();
        expect(worksheet.getColumnData(0)).to.eql(['', 'a1', 'a2', 'a3', 'a4']);
    });

    it('has no record of a change before a setData of a handler', () => {
        const shown = () => [
            ['x', 'y'],
            ['z', ''],
        ];
        const worksheet = load((instance) => instance.setData(shown()));
        worksheet.setValue('A2', 'new');
        expect(worksheet.history.records).to.eql([]);
        worksheet.undo();
        expect(worksheet.getData()).to.eql(shown());
    });

    it('undoes a change whose handler throws', () => {
        const worksheet = load(() => {
            throw new Error('handler');
        });
        expect(() => worksheet.setValue('A2', 'new')).to.throw('handler');
        expect(worksheet.getValue('A2')).to.equal('new');
        worksheet.undo();
        expect(worksheet.getData()).to.eql(names());
    });

    it('undoes and redoes a formula when a handler inserts a row or a column after it', () => {
        for (const [insert, formula] of [
            [(worksheet: Worksheet) => worksheet.insertRow(1, 0), '=SUM(B2:B3)'],
            [(worksheet: Worksheet) => worksheet.insertColumn(1, 1), '=C1'],
        ] as const) {
            for (const [first, next] of [
                [formula, 'new'],
                ['', formula],
            ]) {
                let armed = false;
                const [worksheet] = jspreadsheet(root, {
                    worksheets: [
                        {
                            data: [
                                ['total', first, '3'],
                                ['x', '1', ''],
                                ['y', '2', ''],
                            ],
                        },
                    ],
                    onchange: (instance) => {
                        if (armed) {
                            armed = false;
                            insert(instance as Worksheet);
                        }
                    },
                });
                const before = worksheet.getData();
                armed = true;
                worksheet.setValue('B1', next);
                checkUndoAndRedo(worksheet, before);
            }
        }
    });

    it('undoes and redoes a radio when a handler changes the radios of the column again', () => {
        const values = [0, 1, 2].flatMap((y) => [true, false].map((value) => [y, value] as const));
        for (const user of values) {
            for (const handler of [...values.map((value) => [value]), ...values.flatMap((first) => values.map((next) => [first, next]))]) {
                let armed = false;
                const [worksheet] = jspreadsheet(root, {
                    worksheets: [{ data: [[true], [false], [false]], columns: [{ type: 'radio' }] }],
                    onchange: (instance) => {
                        if (armed) {
                            armed = false;
                            for (const [y, value] of handler) {
                                (instance as Worksheet).setValueFromCoords(0, y, value);
                            }
                        }
                    },
                });
                const before = worksheet.getData();
                armed = true;
                worksheet.setValueFromCoords(0, ...user);
                checkUndoAndRedo(worksheet, before);
                root.innerHTML = '';
            }
        }
    });

    it('leaves out the cells of a fill that a handler deletes', () => {
        const worksheet = load((instance, x, y) => y === 1 && instance.deleteRow(3), { data: [['new'], [''], [''], ['']] });
        const before = worksheet.getData();
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.pointer.fill(worksheet.getCell('A2'), worksheet.getCell('A4'));
        expect(worksheet.getColumnData(0)).to.eql(['new', 'new', 'new']);
        checkUndoAndRedo(worksheet, before);
    });

    it('takes back the change itself when a handler calls undo', () => {
        const worksheet = load((instance) => instance.undo());
        worksheet.setValue('B1', 'first');
        worksheet.insertRow(1, 0, true);
        const before = worksheet.getData();
        worksheet.setValue('A3', 'new');
        expect(worksheet.getData()).to.eql(before);
        worksheet.undo();
        worksheet.undo();
        expect(worksheet.getData()).to.eql(names());
    });

    for (const [name, handler, expected] of [
        ['inserts a row before', (worksheet: Worksheet) => worksheet.insertRow(1, 0, true), ['', 'a1', 'new', 'a3', 'a4']],
        ['moves', (worksheet: Worksheet) => worksheet.moveRow(1, 3), ['a1', 'a3', 'a4', 'new']],
        ['deletes', (worksheet: Worksheet) => worksheet.deleteRow(1), ['a1', 'a3', 'a4']],
        ['gives new data to', (worksheet: Worksheet) => worksheet.setData([['x'], ['y']]), ['x', 'new']],
        ['gives fewer rows to', (worksheet: Worksheet) => worksheet.setData([['x']]), ['x']],
    ] as const) {
        it(`changes the same cell when an onbeforechange handler ${name} its row`, () => {
            let armed = true;
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ data: names() }],
                onbeforechange: (instance) => {
                    if (armed) {
                        armed = false;
                        handler(instance as Worksheet);
                    }
                },
            });
            worksheet.setValue('A2', 'new');
            expect(worksheet.getColumnData(0)).to.eql(expected);
            if (worksheet.history.records.length) {
                while (worksheet.history.index >= 0) {
                    worksheet.undo();
                }
                expect(worksheet.getColumnData(0)).to.eql(name.startsWith('gives') ? ['x', 'y'] : ['a1', 'a2', 'a3', 'a4']);
            }
        });
    }

    it('takes back the last action of the handler when the handler calls undo after it', () => {
        for (const action of [
            (worksheet: Worksheet) => worksheet.setValue('B4', 'other'),
            (worksheet: Worksheet) => worksheet.insertRow(),
            (worksheet: Worksheet) => worksheet.insertColumn(),
            (worksheet: Worksheet) => worksheet.setStyle('A1', 'color', 'red'),
            (worksheet: Worksheet) => worksheet.insertRow(1, 0, true),
        ]) {
            const worksheet = load((instance) => {
                action(instance);
                instance.undo();
            });
            const changed = names();
            changed[0][0] = 'first';
            changed[1][0] = 'new';
            worksheet.setValue([
                { x: 0, y: 0, value: 'first' },
                { x: 0, y: 1, value: 'new' },
            ]);
            expect(worksheet.getData()).to.eql(changed);
            expect(worksheet.getStyle('A1')).to.not.contain('red');
            worksheet.undo();
            expect(worksheet.getData()).to.eql(names());
            expect(worksheet.history.index).to.equal(-1);
            root.innerHTML = '';
        }
    });

    it('takes back the action of the inner handler when two handlers run', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: names() }],
            onchange: (instance, cell, x, y, value) => {
                if (value === 'new') {
                    instance.setValue('B1', 'inner');
                } else if (value === 'inner') {
                    instance.setValue('B4', 'other');
                    instance.undo();
                }
            },
        })[0];
        worksheet.setValue('A2', 'new');
        expect([worksheet.getValue('A2'), worksheet.getValue('B1'), worksheet.getValue('B4')]).to.eql(['new', 'inner', 'b4']);
        worksheet.undo();
        expect([worksheet.getValue('A2'), worksheet.getValue('B1')]).to.eql(['new', 'b1']);
        worksheet.undo();
        expect(worksheet.getData()).to.eql(names());
    });

    it('has no record of a change whose value the handler refuses', () => {
        const worksheet = load((instance, x, y) => instance.setValueFromCoords(x, y, 'a2'));
        worksheet.setValue('A2', 'new');
        expect(worksheet.getData()).to.eql(names());
        expect(worksheet.history.records).to.eql([]);
    });

    it('keeps one step for a paste of formulas that adds rows or columns', () => {
        for (const [data, mergeCells, text, action] of [
            [
                [
                    ['Title', '', 'x'],
                    ['1', '2', '3'],
                ],
                { A1: [2, 1] },
                '=A2\t=B2\t=C2',
                'insertColumn',
            ],
            [
                [
                    ['T', '1'],
                    ['', '2'],
                    ['U', '3'],
                ],
                { A1: [1, 2] },
                '=B1\n=B2\n=B3',
                'insertRow',
            ],
        ] as [string[][], Record<string, [number, number]>, string, string][]) {
            const [worksheet] = jspreadsheet(root, { worksheets: [{ data, mergeCells }] });
            worksheet.paste(0, 0, text);
            expect(worksheet.history.records.map((record) => record.action)).to.eql([action, 'setValue']);
            root.innerHTML = '';
        }
    });

    it('gives the style of a pasted value to the cell that an onbeforechange handler moved', () => {
        let armed = false;
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: names() }],
            onbeforechange: (instance) => {
                if (armed) {
                    armed = false;
                    instance.insertRow(1, 0, true);
                }
            },
        });
        worksheet.setStyle('A1', 'color', 'red');
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        worksheet.copy();
        worksheet.updateSelectionFromCoords(1, 1, 1, 1);
        armed = true;
        worksheet.paste(1, 1, 'a1');
        expect(worksheet.getValue('B3')).to.equal('a1');
        expect(worksheet.getStyle('B3')).to.contain('red');
        expect(worksheet.getStyle('B2')).to.not.contain('red');
    });

    it('gives the styles back after a paste whose handler moves the cell to the place of the next value', () => {
        const worksheet = load((instance) => instance.insertColumn(1, 0, true), { data: [['new', 'x'], ['']] });
        worksheet.setStyle('A1', 'color', 'red');
        worksheet.updateSelectionFromCoords(0, 0, 1, 0);
        worksheet.copy();
        worksheet.updateSelectionFromCoords(0, 1, 0, 1);
        worksheet.paste(0, 1, 'new\tx');
        while (worksheet.history.index > 0) {
            worksheet.undo();
        }
        expect(worksheet.getData()).to.eql([
            ['new', 'x'],
            ['', ''],
        ]);
        expect(worksheet.getStyle('A1')).to.contain('red');
        expect(worksheet.getStyle('A2')).to.not.contain('red');
    });

    for (const [name, first] of [
        ['another cell', (w: Worksheet) => w.setValue('B3', 'h')],
        ['a width', (w: Worksheet) => w.setWidth(0, 200)],
        ['a last row', (w: Worksheet) => void w.insertRow()],
    ] as [string, (worksheet: Worksheet) => void][]) {
        it(`takes back only the two actions of the handler, the first one on ${name}, when it calls undo twice`, () => {
            const data = [
                ['a', 'b'],
                ['c', 'd'],
                ['e', 'f'],
            ];
            const worksheet = load(
                (instance) => {
                    first(instance);
                    instance.insertRow(1, 0, true);
                    instance.undo();
                    instance.undo();
                },
                { data: structuredClone(data) }
            );
            worksheet.setValue('A2', 'new');
            expect(worksheet.getData()).to.eql([data[0], ['new', 'd'], data[2]]);
            worksheet.undo();
            expect(worksheet.getData()).to.eql(data);
        });
    }

    it('gives a new column to the value of a paste after the columns that a handler deleted', () => {
        const data = [['a', 'b', 'c', 'd']];
        const worksheet = load((instance) => instance.deleteColumn(2, 2), { data: structuredClone(data) });
        worksheet.paste(1, 0, 'x\tnew\ty');
        expect(worksheet.getData()).to.eql([['a', 'x', 'y']]);
        while (worksheet.history.index >= 0) {
            worksheet.undo();
        }
        expect(worksheet.getData()).to.eql(data);
    });

    it('has no record of a paste that has no cell', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['a']], allowInsertRow: false, allowInsertColumn: false }] });
        worksheet.setValue('A1', 'b');
        worksheet.undo();
        worksheet.paste(5, 5, 'x');
        worksheet.redo();
        expect(worksheet.getData()).to.eql([['b']]);
    });

    describe('during a setMerge', () => {
        const data = () => ['1', '2', '3', '4'].map((y) => ['a', 'b', 'c'].map((x) => x + y));

        for (const [name, handler, merged] of [
            ['inserts a row before it', (w) => w.insertRow(1, 0, true), { A2: [2, 2] }],
            ['inserts a column before it', (w) => w.insertColumn(1, 0, true), { B1: [2, 2] }],
            ['deletes a row of it', (w) => w.deleteRow(1, 1), null],
            ['deletes a column of it', (w) => w.deleteColumn(1, 1), null],
            ['deletes the other rows', (w) => w.deleteRow(1, 3), null],
            ['sorts the rows', (w) => w.orderBy(0, 1), null],
            ['changes a cell of it', (w) => w.setValue('B2', 'x'), { A1: [2, 2] }],
            ['changes another cell', (w) => w.setValue('C4', 'x'), { A1: [2, 2] }],
            ['merges another range', (w) => w.setMerge('B3', 2, 2), { A1: [2, 2], B3: [2, 2] }],
        ] as [string, (worksheet: Worksheet) => void, Record<string, [number, number]> | null][]) {
            for (const event of ['onbeforechange', 'onchange'] as const) {
                it(`undoes and redoes all when an ${event} handler ${name}`, () => {
                    let armed = true;
                    const events: unknown[] = [];
                    const [worksheet] = jspreadsheet(root, {
                        worksheets: [{ data: data() }],
                        confirm: () => true,
                        [event]: (instance: Worksheet) => {
                            if (armed) {
                                armed = false;
                                handler(instance);
                            }
                        },
                        onmerge: (instance, ranges) => events.push(ranges),
                    });
                    worksheet.setMerge('A1', 2, 2);
                    if (merged) {
                        expect(worksheet.getMerge()).to.eql(merged);
                        expect(events.length).to.equal(Object.keys(merged).length);
                    }
                    expect(worksheet.history.records.length).to.equal(2);
                    checkUndoAndRedo(worksheet, data());
                    expect(worksheet.tbody.querySelectorAll('td[tabindex="0"]').length).to.equal(1);
                });
            }
        }

        /** Create a worksheet, and call the handler once in the event of the first cell that loses its value. */
        function create(
            options: Jspreadsheet.WorksheetOptions,
            event: 'onbeforechange' | 'onchange',
            handler: (worksheet: Jspreadsheet.WorksheetInstance) => void
        ) {
            let armed = true;
            return jspreadsheet(root, {
                worksheets: [options],
                confirm: () => true,
                [event]: (instance: Jspreadsheet.WorksheetInstance) => {
                    if (armed) {
                        armed = false;
                        handler(instance);
                    }
                },
            })[0];
        }

        for (const event of ['onbeforechange', 'onchange'] as const) {
            it(`keeps the values of the other cells when an ${event} handler undoes the merge`, () => {
                const worksheet = create({ data: data() }, event, (instance) => instance.undo());
                worksheet.setMerge('A1', 2, 2);
                expect(worksheet.getData()).to.eql(data());
                expect(worksheet.getMerge()).to.eql({});
            });

            for (const [name, handler] of [
                ['removeMerge', (instance) => instance.removeMerge('A1')],
                ['destroyMerge', (instance) => instance.destroyMerge()],
                ['replaceMerges', (instance) => instance.replaceMerges({})],
            ] as [string, (worksheet: Jspreadsheet.WorksheetInstance) => void][]) {
                it(`keeps the values that are left when an ${event} handler splits the range with ${name}, and the undo gives all back`, () => {
                    const worksheet = create({ data: data() }, event, handler);
                    worksheet.setMerge('A1', 2, 2);
                    const expected = data();
                    if (event === 'onchange') {
                        expected[0][1] = '';
                    }
                    expect(worksheet.getData()).to.eql(expected);
                    expect(worksheet.getMerge()).to.eql({});
                    worksheet.undo();
                    expect(worksheet.getData()).to.eql(data());
                });
            }

            it(`empties the range when an ${event} handler moves it with shiftRows or clears the history`, () => {
                let worksheet = create({ data: data() }, event, (instance) => instance.shiftRows(0, 1, true));
                worksheet.setMerge('A1', 2, 2);
                expect(worksheet.getMerge()).to.eql({ A2: [2, 2] });
                expect(worksheet.getData().slice(1, 3)).to.eql([
                    ['a1', '', 'c1'],
                    ['', '', 'c2'],
                ]);
                root.innerHTML = '';
                worksheet = create({ data: data() }, event, (instance) => (instance as Worksheet).history.clear());
                worksheet.setMerge('A1', 2, 2);
                expect(worksheet.getData().slice(0, 2)).to.eql([
                    ['a1', '', 'c1'],
                    ['', '', 'c2'],
                ]);
            });

            it(`empties a covered formula whose references an insert in an ${event} handler moves`, () => {
                const sheet = [
                    ['1', 'b1'],
                    ['a2', '=A1'],
                    ['a3', '=B2+1'],
                ];
                const worksheet = create({ data: structuredClone(sheet) }, event, (instance) => instance.insertRow(1, 0, true));
                worksheet.setMerge('A1', 2, 2);
                expect(worksheet.getData()).to.eql([
                    ['', ''],
                    ['1', ''],
                    ['', ''],
                    ['a3', '=B3+1'],
                ]);
                expect(worksheet.getCell('B4')!.textContent).to.equal('1');
                checkUndoAndRedo(worksheet, sheet);
            });
        }

        it('gives the values of each column type back when something else removed the range', () => {
            const columns: Jspreadsheet.Column[] = [{}, { type: 'checkbox' }, { type: 'radio' }, { type: 'numeric' }];
            const sheet = () => [
                ['a', true, true, 1],
                ['b', true, false, 0],
            ];
            const smaller: Record<string, [number, number]> = { A1: [2, 2] };
            for (const split of [
                (worksheet: Worksheet) => worksheet.removeMerge('A1'),
                (worksheet: Worksheet) => worksheet.replaceMerges({}),
                (worksheet: Worksheet) => worksheet.replaceMerges(smaller),
            ]) {
                const [worksheet] = jspreadsheet(root, { worksheets: [{ data: sheet(), columns }] });
                worksheet.setMerge('A1', 4, 2);
                split(worksheet);
                worksheet.undo();
                expect(worksheet.getData()).to.eql(sheet());
                expect(worksheet.getMerge()).to.eql({});
                worksheet.redo();
                expect(worksheet.getMerge()).to.eql({ A1: [4, 2] });
                worksheet.undo();
                expect(worksheet.getData()).to.eql(sheet());
                root.innerHTML = '';
            }
        });

        for (const [name, answer, merged] of [
            [
                'refused',
                false,
                [
                    ['a1', 'b1', 'c1'],
                    ['a2', 'b2', 'c2'],
                ],
            ],
            [
                'replaced',
                '-',
                [
                    ['a1', '-', 'c1'],
                    ['-', '-', 'c2'],
                ],
            ],
        ] as [string, false | string, string[][]][]) {
            it(`gives the cells whose change a handler ${name} the same values in a redo (issue #340)`, () => {
                const [worksheet] = jspreadsheet(root, {
                    worksheets: [{ data: data() }],
                    onbeforechange: (instance, cell, x, y, value) => (value === '' ? answer : value),
                });
                worksheet.setMerge('A1', 2, 2);
                expect(worksheet.getData().slice(0, 2)).to.eql(merged);
                worksheet.undo();
                expect(worksheet.getData()).to.eql(data());
                worksheet.redo();
                expect(worksheet.getData().slice(0, 2)).to.eql(merged);
                worksheet.removeMerge('A1');
                worksheet.undo();
                expect(worksheet.getData()).to.eql(data());
            });
        }

        it('keeps the values of other actions without a history record in the undo', () => {
            const [worksheet] = jspreadsheet(root, { worksheets: [{ data: data() }] });
            worksheet.setMerge('A1', 2, 2);
            worksheet.replaceMerges({ A2: [2, 1] });
            worksheet.undo();
            expect(worksheet.getMerge()).to.eql({ A2: [2, 1] });
            expect(worksheet.getData().slice(0, 2)).to.eql([
                ['a1', 'b1', 'c1'],
                ['a2', '', 'c2'],
            ]);
        });

        it('calculates the formulas again when an onbeforechange handler calculates them', () => {
            const worksheet = create(
                {
                    data: [
                        ['1', '2', '=B1+10'],
                        ['3', '4', '=B2+10'],
                        ['5', '6', '7'],
                    ],
                },
                'onbeforechange',
                (instance) => instance.insertRow(1, 1, true)
            );
            worksheet.setMerge('A1', 2, 2);
            expect(worksheet.getData()[0].slice(0, 2)).to.eql(['1', '']);
            expect(worksheet.getCell('C1')!.textContent).to.equal('10');
        });

        it('keeps a formula that a handler writes in a covered cell with another reference', () => {
            const worksheet = create({ data: [['1', '=C1', '7', '8']] }, 'onbeforechange', (instance) => instance.setValue('B1', '=D1'));
            worksheet.setMerge('A1', 2, 1);
            expect(worksheet.getData()).to.eql([['1', '=D1', '7', '8']]);
        });

        it('empties a covered formula that only calculates again, or whose cells the handler deletes', () => {
            for (const [text, handler] of [
                ['=C4', (w) => (w.insertRow(1, 2, true), w.setValue('C5', '50'))],
                ['=SUM(C3:C4)', (w) => w.deleteRow(2, 2)],
                ['=C4', (w) => (w.insertRow(1, 0, false), w.undo(), w.redo())],
            ] as [string, (worksheet: Worksheet) => void][]) {
                const sheet = () => [
                    ['Total', 'y', '10'],
                    ['x', text, '20'],
                    ['', '', '30'],
                    ['', '', '40'],
                ];
                const worksheet = create({ data: sheet() }, 'onchange', (instance) => handler(instance as Worksheet));
                worksheet.setMerge('A1', 2, 2);
                expect(worksheet.getColumnData(1).join('')).to.equal('');
                checkUndoAndRedo(worksheet, sheet());
                root.innerHTML = '';
            }
        });

        it('empties a covered cell with the value NaN', () => {
            const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['a', NaN]] }] });
            worksheet.setMerge('A1', 2, 1);
            expect(worksheet.getData()).to.eql([['a', '']]);
        });

        it('empties the right cells of the ranges of new data when a handler inserts a row', () => {
            const merges = (): Record<string, [number, number]> => ({ A1: [2, 1], A3: [2, 2] });
            const expected = [
                ['', '', ''],
                ['a1', '', 'c1'],
                ['a2', 'b2', 'c2'],
                ['a3', '', 'c3'],
                ['', '', 'c4'],
            ];
            const options = { data: data(), mergeCells: merges() };
            const first = create(options, 'onchange', (instance) => instance.insertRow(1, 0, true));
            expect(first.getData()).to.eql(expected);
            expect(first.getMerge()).to.eql({ A2: [2, 1], A4: [2, 2] });
        });

        it('hides the text that is too long in each range of replaceMerges, in each order', () => {
            const [worksheet] = jspreadsheet(root, { worksheets: [{ data: data() }] });
            worksheet.replaceMerges({ B2: [2, 2], A1: [1, 3] });
            expect(worksheet.getCell('A1')!.style.overflow).to.equal('hidden');
        });

        it('calculates the formulas that name a cell which the handler moved', () => {
            let armed = true;
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ data: [['1', '2', '=B1+10']] }],
                onchange: (instance, cell, x) => {
                    if (armed && Number(x) === 1) {
                        armed = false;
                        instance.insertRow(1, 0, true);
                    }
                },
            });
            worksheet.setMerge('A1', 2, 1);
            expect(worksheet.records[1][2].element.textContent).to.equal('10');
        });

        it('makes the other ranges of replaceMerges when the handler inserts a row', () => {
            let armed = true;
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ data: data() }],
                onchange: (instance) => {
                    if (armed) {
                        armed = false;
                        instance.insertRow(1, 0, true);
                    }
                },
            });
            expect(worksheet.replaceMerges({ A1: [2, 1], B3: [1, 2] })).to.eql([]);
            expect(worksheet.getMerge()).to.eql({ A2: [2, 1], B4: [1, 2] });
            expect(worksheet.getColumnData(1)).to.eql(['', '', 'b2', 'b3', '']);
        });
    });

    it('writes the values of setRowData and setColumnData in the cells that the call adds', () => {
        const values = ['1', '2', '3', '4', '5'];
        const [spare] = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']], minSpareRows: 1, minSpareCols: 1 }] });
        spare.setColumnData(0, values);
        expect(spare.getColumnData(0)).to.eql([...values, '']);
        spare.setRowData(0, values);
        expect(spare.getRowData(0)).to.eql([...values, '']);

        // An object in place of a list, which the typings do not have
        spare.setRowData(1, { 0: 'x', 2: 'z' } as unknown as string[]);
        expect(spare.getRowData(1)).to.eql(['x', '', 'z', '', '', '']);
        spare.setRowData(2, Object.assign({}, values) as unknown as string[]);
        expect(spare.getRowData(2)!.slice(0, values.length)).to.eql(values);
        root.innerHTML = '';

        // A handler that keeps an empty last row
        const [grows] = jspreadsheet(root, {
            worksheets: [{ data: [['a'], ['b'], ['']] }],
            onchange: (instance, cell, x, y, value) => {
                if (Number(y) === (instance as Worksheet).rows.length - 1 && value !== '') {
                    instance.insertRow();
                }
            },
        });
        grows.setColumnData(0, values);
        expect(grows.getColumnData(0)).to.eql([...values, '']);
        root.innerHTML = '';

        // The value after the last cell does not go to a cell that has its value already
        const moved = load((instance) => instance.insertRow(1, 0, true), { data: [['a'], ['b']] });
        moved.setColumnData(0, ['new', 'x', 'y']);
        expect(moved.getColumnData(0)).to.eql(['', 'new', 'x']);
    });

    it('leaves out the values of setRowData and setColumnData for a row or a column that the handler deletes', () => {
        const worksheet = load((instance, x, y) => (y === 2 ? instance.deleteRow(2) : instance.deleteColumn(1)), {
            data: [
                ['a', 'b'],
                ['c', 'd'],
                ['e', 'f'],
            ],
        });
        worksheet.setRowData(2, ['new', 'x']);
        expect(worksheet.getData()).to.eql([
            ['a', 'b'],
            ['c', 'd'],
        ]);
        worksheet.setColumnData(1, ['new', 'x']);
        expect(worksheet.getData()).to.eql([['a'], ['c']]);
    });

    it('writes the values of setRowData and setColumnData in their cells when the handler moves or deletes them', () => {
        const names = () => ['1', '2', '3'].map((y) => ['a', 'b', 'c'].map((x) => x + y));
        for (const [handler, change, expected] of [
            [(w) => w.deleteRow(1), (w) => w.setRowData(1, ['x', 'y', 'z']), ['a1b1c1', 'a3b3c3']],
            [(w) => w.insertRow(1, 0, true), (w) => w.setRowData(1, ['x', 'y', 'z']), ['', 'a1b1c1', 'xyz', 'a3b3c3']],
            [(w) => w.deleteColumn(1), (w) => w.setColumnData(1, ['x', 'y', 'z']), ['a1c1', 'a2c2', 'a3c3']],
            [(w) => w.moveColumn(1, 0), (w) => w.setColumnData(1, ['x', 'y', 'z']), ['xa1c1', 'ya2c2', 'za3c3']],
            [(w) => w.setData([['1', '2']]), (w) => w.setRowData(0, ['x', 'y', 'z']), ['1yz']],
        ] as [(worksheet: Worksheet) => void, (worksheet: Worksheet) => void, string[]][]) {
            let armed = true;
            const [worksheet] = jspreadsheet(root, {
                worksheets: [{ data: names() }],
                confirm: () => true,
                onchange: (instance) => {
                    if (armed) {
                        armed = false;
                        handler(instance as Worksheet);
                    }
                },
            });
            change(worksheet);
            expect(worksheet.getData().map((row) => row.join(''))).to.eql(expected);
            root.innerHTML = '';
        }
    });
});

describe('The undo of deleteColumn', () => {
    it('gives the cells their read-only state and the arrow of their dropdown back', () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['a', 'x', 'c']], columns: [{}, { type: 'dropdown', source: ['x'] }, {}] }] });
        worksheet.setReadOnly('B1', true);
        worksheet.updateSelectionFromCoords(1, 0, 1, 0);
        worksheet.deleteColumn(1);
        expect(worksheet.isReadOnly('B1')).to.equal(false);
        for (let i = 0; i < 2; i++) {
            worksheet.undo();
            expect(worksheet.isReadOnly('B1')).to.equal(true);
            expect([...worksheet.getCell('B1').classList].sort()).to.eql(['jss_dropdown', 'readonly']);
            expect(worksheet.headers[1].classList.contains('selected')).to.equal(false);
            worksheet.redo();
        }
    });
});

describe('The undo of a worksheet with spare rows and columns', () => {
    it('takes back the value and the spare cells with one undo, and keeps the spare cells of the data', () => {
        const undone: unknown[] = [];
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b']], minSpareRows: 1, minSpareCols: 1 }],
            onundo: (instance, record) => void undone.push((record as { action?: string } | undefined)?.action),
        });
        const start = [
            ['a', 'b', ''],
            ['', '', ''],
        ];
        expect(worksheet.history.canUndo()).to.equal(false);
        worksheet.undo();
        worksheet.redo();
        expect(worksheet.getData()).to.eql(start);
        worksheet.setValue('C2', 'x');
        const filled = [
            ['a', 'b', '', ''],
            ['', '', 'x', ''],
            ['', '', '', ''],
        ];
        expect(worksheet.getData()).to.eql(filled);
        worksheet.undo();
        expect(worksheet.getData()).to.eql(start);
        expect(worksheet.history.canUndo()).to.equal(false);
        worksheet.redo();
        expect(worksheet.getData()).to.eql(filled);
        expect(worksheet.history.canRedo()).to.equal(false);
        expect(undone).to.eql([undefined, 'setValue']);
    });

    it('takes the spare row back when a handler corrects the value of its own cell', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['a']], minSpareRows: 1 }],
            onchange(instance, cell, x, y, value) {
                const text = String(value).toUpperCase();
                if (value !== text) {
                    instance.setValueFromCoords(Number(x), Number(y), text);
                }
            },
        });
        const states = [worksheet.getData()];
        for (const cell of ['A2', 'A3', 'A4']) {
            worksheet.setValue(cell, 'x');
            states.push(worksheet.getData());
        }
        expect(states[3]).to.eql([['a'], ['X'], ['X'], ['X'], ['']]);
        for (const state of states.slice(0, 3).reverse()) {
            worksheet.undo();
            expect(worksheet.getData()).to.eql(state);
        }
        for (const state of states.slice(1)) {
            worksheet.redo();
            expect(worksheet.getData()).to.eql(state);
        }
    });

    it('adds no spare row when shiftColumns dropped the change that needs it', () => {
        const records: unknown[] = [];
        const [worksheet] = jspreadsheet(root, {
            worksheets: [{ data: [['a', 'b']], minSpareRows: 1 }],
            onundo: (instance, record) => void records.push(record),
            onredo: (instance, record) => void records.push(record),
        });
        worksheet.setValue('B2', 'x');
        worksheet.undo();
        records.length = 0;
        worksheet.shiftColumns(1, 1, false);
        expect(worksheet.history.canRedo()).to.equal(false);
        worksheet.undo();
        worksheet.redo();
        expect(worksheet.getData()).to.eql([['a'], ['']]);
        expect(records).to.eql([undefined, undefined]);
    });

    it('gives the exact table of each step back with an undo and a redo', () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['b', '2'],
                        ['a', '1'],
                    ],
                    minSpareRows: 1,
                    minSpareCols: 1,
                },
            ],
        });
        const getState = () => {
            for (const [y, row] of worksheet.records.entries()) {
                expect(row.length).to.equal(worksheet.headers.length);
                expect(row.map(({ element }) => element.textContent)).to.eql(worksheet.getRowData(y));
            }
            return worksheet.getData();
        };
        const states = [getState()];
        for (const step of [
            () => worksheet.paste(1, 2, '1\t2\t3\n4\t5\t6'),
            () => worksheet.setValue('C5', 'z'),
            () => worksheet.insertColumn(),
            () => worksheet.setValue(['A5', 'F6'], 'y'),
            () => worksheet.deleteColumn(0),
            () => worksheet.setValue('A7', 'x'),
            () => worksheet.orderBy(0, 1),
            () => worksheet.setValue('B8', 'w'),
            () => worksheet.deleteRow(0, 2),
            () => worksheet.insertRow(2, 0, true),
            () => worksheet.moveRow(0, 6),
        ]) {
            step();
            states.push(getState());
        }
        // A paste can have a step for the columns that it adds
        const undone = [getState()];
        while (worksheet.history.canUndo()) {
            worksheet.undo();
            undone.unshift(getState());
        }
        expect(undone[0]).to.eql(states[0]);
        expect(undone).to.deep.include.members(states);
        const redone = [getState()];
        while (worksheet.history.canRedo()) {
            worksheet.redo();
            redone.push(getState());
        }
        expect(redone).to.eql(undone);
    });
});

describe('Ctrl+Z and Ctrl+Y', () => {
    it('work again after an undo that removes the selected row', async () => {
        const [worksheet] = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']] }] });
        await new Promise((resolve) => setTimeout(resolve));
        const press = (which: number) =>
            worksheet.element.dispatchEvent(new window.KeyboardEvent('keydown', { keyCode: which, which, ctrlKey: true, bubbles: true }));
        worksheet.setValue('B1', 'x');
        worksheet.insertRow();
        worksheet.insertColumn();
        worksheet.updateSelectionFromCoords(2, 1, 2, 1);
        press(90);
        expect(worksheet.getSelection()).to.eql([1, 1, 1, 1]);
        press(90);
        expect(worksheet.getSelection()).to.eql([1, 0, 1, 0]);
        press(90);
        expect(worksheet.getData()).to.eql([['a', 'b']]);
        press(89);
        press(89);
        press(89);
        expect(worksheet.getData()).to.eql([
            ['a', 'x', ''],
            ['', '', ''],
        ]);
    });

    it('work after the undo button of the toolbar removes the selected row', async () => {
        const [worksheet] = jspreadsheet(root, { toolbar: true, worksheets: [{ data: [['a'], ['b']] }] });
        await new Promise((resolve) => setTimeout(resolve));
        worksheet.setValue('A1', 'x');
        worksheet.insertRow();
        worksheet.updateSelectionFromCoords(0, 2, 0, 2);
        root.querySelector<HTMLElement>('.jss_toolbar [aria-label="Undo"]')!.click();
        expect(worksheet.getData()).to.eql([['x'], ['b']]);
        expect(worksheet.getSelection()).to.eql([0, 1, 0, 1]);
        worksheet.element.dispatchEvent(new window.KeyboardEvent('keydown', { keyCode: 90, which: 90, ctrlKey: true, bubbles: true }));
        expect(worksheet.getValue('A1')).to.equal('a');
    });

    it('select a cell that shows after an undo that removes the selected row', async () => {
        const [worksheet] = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['a', 'b'],
                        ['c', 'd'],
                        ['e', 'f'],
                    ],
                },
            ],
        });
        await new Promise((resolve) => setTimeout(resolve));
        worksheet.hideRow(2);
        worksheet.hideColumn(1);
        worksheet.insertColumn();
        worksheet.insertRow();
        worksheet.updateSelectionFromCoords(2, 3, 2, 3);
        const press = () => worksheet.element.dispatchEvent(new window.KeyboardEvent('keydown', { keyCode: 90, which: 90, ctrlKey: true, bubbles: true }));
        press();
        expect(worksheet.getSelection()).to.eql([2, 1, 2, 1]);
        press();
        expect(worksheet.getSelection()).to.eql([0, 1, 0, 1]);
    });
});
