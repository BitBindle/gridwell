import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

/** The data and the merged ranges. */
function state(worksheet: Worksheet) {
    return [worksheet.getColumnData(0).join('|'), worksheet.getMerge()];
}

describe('The merged ranges that an undo gives back when a handler changes the rows (issue #358)', () => {
    type Handler = (worksheet: Jspreadsheet.WorksheetInstance) => void;

    /**
     * Remove the merged range A1:A2 with an action. Then undo it while an editor is open in a row that leaves the page, with a
     * handler of its save.
     */
    function undo(action: Handler, row: number, handler: Handler, pagination = 3) {
        let saves = false;
        const worksheet = jspreadsheet(root, {
            confirm: () => true,
            worksheets: [{ data: [['r0'], ['r1'], ['r2'], ['r3'], ['r4']], pagination, mergeCells: { A1: [1, 2] } }],
            onafterchanges(instance) {
                if (saves) {
                    saves = false;
                    handler(instance);
                }
            },
        })[0];
        action(worksheet);
        worksheet.page(Math.floor(row / pagination));
        worksheet.openEditor(worksheet.getCellFromCoords(0, row));
        (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
        saves = true;
        worksheet.undo();
        expect(saves).to.equal(false);
        return worksheet;
    }

    /** Undo all steps, and redo them. */
    function check(worksheet: Worksheet, changed: unknown[]) {
        expect(state(worksheet)).to.eql(changed);
        while (worksheet.history.canUndo()) {
            worksheet.undo();
        }
        expect(state(worksheet)).to.eql(['r0||r2|r3|r4', { A1: [1, 2] }]);
        while (worksheet.history.canRedo()) {
            worksheet.redo();
        }
        expect(state(worksheet)).to.eql(changed);
    }

    const deleteFirst: Handler = (worksheet) => worksheet.deleteRow(0, 1);

    it('moves the range with its rows', () => {
        const worksheet = undo(deleteFirst, 2, (instance) => instance.moveRow(4, 0));
        check(worksheet, ['r4|r0||r2|E', { A2: [1, 2] }]);
    });

    it('splits the range again when the handler sorts, and gives it back with the undo of the sort', () => {
        const worksheet = undo(deleteFirst, 2, (instance) => instance.orderBy(0, 1));
        check(worksheet, ['r4|r2|r0|E|', {}]);
    });

    it('moves the range with an insert of the handler', () => {
        const worksheet = undo(deleteFirst, 2, (instance) => instance.insertRow(1, 0, true));
        expect(state(worksheet)).to.eql(['|r0||r2|E|r4', { A2: [1, 2] }]);
    });

    it('gives the range back after the undo of a move and of a sort', () => {
        const moved = undo(
            (worksheet) => worksheet.moveRow(0, 4),
            2,
            (instance) => instance.moveRow(4, 0)
        );
        check(moved, ['r4|r0||r2|E', { A2: [1, 2] }]);
        const sorted = undo(
            (worksheet) => worksheet.orderBy(0, 1),
            1,
            (instance) => instance.moveRow(4, 0)
        );
        check(sorted, ['r4|r0||r2|E', { A2: [1, 2] }]);
    });

    it('asks the handler before it splits the range', () => {
        const questions: string[] = [];
        const worksheet = undo(deleteFirst, 2, (instance) => {
            instance.parent.config.confirm = (message) => {
                questions.push(message);
                return false;
            };
            instance.moveRow(0, 4);
        });
        expect(questions).to.eql(['This action will destroy any existing merged cells. Are you sure?']);
        expect(state(worksheet)).to.eql(['r0||r2|E|r4', { A1: [1, 2] }]);
    });

    it('keeps the edit of a cell that the range covers', () => {
        const worksheet = undo(deleteFirst, 0, (instance) => instance.moveRow(4, 0), 1);
        expect(worksheet.getMerge()).to.eql({ A2: [1, 2] });
        expect(worksheet.getValue('A3')).to.equal('E');
    });

    it('gives a range over the saved cell back with the undo of the move or the sort that splits it', () => {
        for (const [handler, changed] of [
            [(instance) => instance.moveRow(0, 4), 'E|r2|r3|r4|r0'],
            [(instance) => instance.orderBy(0, 1), 'r4|r3|r2|r0|E'],
            [(instance) => instance.moveRow(1, 1), 'r0|E|r2|r3|r4'],
        ] as [Handler, string][]) {
            const worksheet = undo(deleteFirst, 0, handler, 1);
            expect(state(worksheet)).to.eql([changed, {}]);
            worksheet.undo();
            worksheet.undo();
            expect(state(worksheet)).to.eql(['r0||r2|r3|r4', { A1: [1, 2] }]);
        }
    });

    describe('with the editor in the first cell of a range over a page border', () => {
        const handlers: [string, Handler][] = [
            ['changes nothing', () => {}],
            ['moves another row', (instance) => instance.moveRow(5, 0)],
            ['moves the row out of the range', (instance) => instance.moveRow(2, 5)],
            ['sorts', (instance) => instance.orderBy(0, 1)],
            ['removes the range', (instance) => instance.replaceMerges({})],
            ['changes the page', (instance) => void instance.page(0)],
        ];

        /** Save the editor in A3, which has the range A3:A4, or gets it back, with an action. */
        function save(handler: Handler, before: Handler, row: number, action: Handler) {
            const edits: unknown[] = [];
            let saves = false;
            const worksheet = jspreadsheet(root, {
                confirm: () => true,
                worksheets: [{ data: [['r0'], ['r1'], ['r2'], ['r3'], ['r4'], ['r5']], pagination: 3, mergeCells: { A3: [1, 2] } }],
                oneditordetach: (instance, cell) => void edits.push((cell.children[0] as HTMLInputElement | undefined)?.value),
                onafterchanges(instance) {
                    if (saves) {
                        saves = false;
                        handler(instance);
                    }
                },
            })[0];
            before(worksheet);
            worksheet.page(1);
            worksheet.openEditor(worksheet.getCellFromCoords(0, row));
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            saves = true;
            action(worksheet);
            expect(saves).to.equal(false);
            expect(edits).to.eql(['E']);
            return worksheet;
        }

        /** Each cell is in the row that shows it, with the span of the rows that show. */
        function checkTable(worksheet: Worksheet) {
            const merges = worksheet.getMerge() as Record<string, [number, number]>;
            for (const [y, { element }] of worksheet.rows.entries()) {
                const merge = merges[`A${y + 1}`];
                const cell = worksheet.records[y][0].element;
                if (merge) {
                    const shown = worksheet.rows.slice(y, y + merge[1]).filter((row) => row.element.parentNode === worksheet.tbody);
                    const visible = shown.filter((row) => row.element.style.display !== 'none');
                    expect(cell.parentNode).to.equal((visible[0] ?? worksheet.rows[y]).element);
                    expect(cell.getAttribute('rowspan')).to.equal(`${visible.length || merge[1]}`);
                } else if (!merges[`A${y}`]) {
                    expect(cell.parentNode).to.equal(element);
                    expect(cell.hasAttribute('data-merged')).to.equal(false);
                    expect(cell.textContent).to.equal(worksheet.getValueFromCoords(0, y));
                }
            }
        }

        for (const [name, handler] of handlers) {
            it(`keeps the cells in their rows when the handler ${name} during an undo`, () => {
                const worksheet = save(
                    handler,
                    (instance) => instance.moveRow(2, 4),
                    4,
                    (instance) => instance.undo()
                );
                checkTable(worksheet);
                while (worksheet.history.canUndo()) {
                    worksheet.undo();
                    checkTable(worksheet);
                }
                expect(state(worksheet)).to.eql(['r0|r1|r2||r4|r5', { A3: [1, 2] }]);
            });

            it(`keeps the cells in their rows when the handler ${name} after hideRow`, () => {
                checkTable(
                    save(
                        handler,
                        () => {},
                        2,
                        (instance) => instance.hideRow(3)
                    )
                );
            });
        }
    });

    it('gives the range back when the handler throws', () => {
        for (const row of [0, 2]) {
            let worksheet!: Worksheet;
            const error = new Error('handler');
            expect(() =>
                undo(
                    (instance) => {
                        worksheet = instance as Worksheet;
                        deleteFirst(instance);
                    },
                    row,
                    () => {
                        throw error;
                    },
                    row ? 3 : 1
                )
            ).to.throw(error);
            expect(worksheet.getMerge()).to.eql({ A1: [1, 2] });
        }
    });

    describe('when the editor cannot close', () => {
        const error = new Error('not valid');

        /** Open a custom editor in a row, and run an action that cannot close it. */
        function fail(before: Handler, row: number, action: Handler, throws: 'closeEditor' | 'oneditordetach', page = 1) {
            let fails = false;
            const events: string[] = [];
            function check(name: string) {
                if (fails && name === throws) {
                    throw error;
                }
            }
            const type = {
                createCell(cell: HTMLElement, value: unknown) {
                    cell.textContent = `${value ?? ''}`;
                },
                updateCell(cell: HTMLElement, value: unknown) {
                    cell.textContent = `${value ?? ''}`;
                },
                openEditor(cell: HTMLElement) {
                    cell.textContent = '';
                    cell.append(document.createElement('input'));
                },
                closeEditor(cell: HTMLElement) {
                    check('closeEditor');
                    return (cell.children[0] as HTMLInputElement).value;
                },
            };
            const worksheet = jspreadsheet(root, {
                confirm: () => true,
                worksheets: [
                    {
                        data: [['r0'], ['r1'], ['r2'], ['r3'], ['r4'], ['r5']],
                        columns: [{ type: type as unknown as Jspreadsheet.CustomEditor }],
                        pagination: 3,
                        mergeCells: { A3: [1, 2] },
                    },
                ],
                oneditordetach() {
                    check('oneditordetach');
                    return false;
                },
                onevent: (event) => void events.push(event),
            })[0];
            before(worksheet);
            worksheet.page(page);
            worksheet.openEditor(worksheet.getCellFromCoords(0, row));
            const input = worksheet.editor.cell!.children[0] as HTMLInputElement;
            input.value = 'E';
            fails = true;
            expect(() => action(worksheet)).to.throw(error);
            fails = false;

            expect(worksheet.editor.isOpen()).to.equal(true);
            expect(input.value).to.equal('E');
            // The row of the editor is on the other page now
            worksheet.page(row === 2 && page === 0 ? 1 : 0);
            expect(input.isConnected).to.equal(true);
            expect(worksheet.parent.ignoreEvents).to.not.equal(true);
            events.length = 0;
            worksheet.setValue('A1', 'z');
            expect(events).to.include('onchange');
            worksheet.closeEditor(worksheet.editor.cell!, true);
            expect(worksheet.getColumnData(0)).to.include('E');
            return worksheet;
        }

        for (const throws of ['closeEditor', 'oneditordetach'] as const) {
            it(`keeps the editor and the events after an undo with an error in ${throws}`, () => {
                const undoLast: Handler = (instance) => instance.undo();
                // The editor in the first cell of the range, and in a cell that the range covers
                fail((instance) => instance.moveRow(2, 4), 4, undoLast, throws);
                jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
                fail((instance) => instance.deleteRow(2, 1), 2, undoLast, throws, 0);
            });

            it(`keeps the editor in the row that shows after hideRow with an error in ${throws}`, () => {
                const worksheet = fail(
                    () => {},
                    2,
                    (instance) => instance.hideRow(3),
                    throws
                );
                expect(worksheet.records[2][0].element.parentNode).to.equal(worksheet.rows[2].element);
            });
        }
    });

    it('places the ranges as the handler left them when its error keeps the editor open', () => {
        for (const change of [(instance) => instance.removeMerge('A1'), (instance) => instance.orderBy(0, 1), (instance) => instance.showRow(0)] as Handler[]) {
            let fails = false;
            const worksheet = jspreadsheet(root, {
                confirm: () => true,
                worksheets: [{ data: [['r0'], ['r1'], ['r2'], ['r3']], mergeCells: { A1: [1, 3] } }],
                oneditordetach(instance) {
                    if (fails) {
                        fails = false;
                        change(instance);
                        throw new Error('handler');
                    }
                    return false;
                },
            })[0];
            worksheet.openEditor(worksheet.getCellFromCoords(0, 0));
            fails = true;
            expect(() => worksheet.hideRow(0)).to.throw('handler');
            const merges = worksheet.getMerge() as Record<string, [number, number]>;
            for (const [y, { element }] of worksheet.rows.entries()) {
                const cell = worksheet.records[y][0].element;
                if (merges.A1 && y < 3) {
                    expect(cell.parentNode).to.equal(worksheet.rows[0].element);
                    expect(cell.getAttribute('rowspan')).to.equal('3');
                } else {
                    expect(cell.parentNode).to.equal(element);
                    expect(cell.hasAttribute('rowspan')).to.equal(false);
                }
            }
        }
    });

    it('does not give a range back over one that the handler merged', () => {
        for (const name of ['A2', 'A3']) {
            const worksheet = (() => {
                let saves = false;
                const sheet = jspreadsheet(root, {
                    confirm: () => true,
                    worksheets: [{ data: [['r0'], ['r1'], ['r2'], ['r3'], ['r4'], ['r5']], pagination: 3, mergeCells: { A2: [1, 3] } }],
                    onafterchanges(instance) {
                        if (saves) {
                            saves = false;
                            instance.setMerge(name, 1, 2);
                            instance.orderBy(0, 0);
                        }
                    },
                })[0];
                sheet.deleteRow(0, 2);
                sheet.page(0);
                sheet.openEditor(sheet.getCellFromCoords(0, 1));
                (sheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
                saves = true;
                sheet.undo();
                expect(saves).to.equal(false);
                return sheet;
            })();
            while (worksheet.history.canUndo()) {
                worksheet.undo();
            }
            expect(worksheet.getMerge()).to.eql({ [name]: [1, 2] });
            while (worksheet.history.canRedo()) {
                worksheet.redo();
            }
            expect(worksheet.getMerge()).to.eql({});
            for (const { element } of worksheet.records.flat()) {
                expect(element.hasAttribute('data-merged')).to.equal(false);
            }
        }
    });

    it('moves the selection out of a covered cell without an event', () => {
        const events: string[] = [];
        const worksheet = jspreadsheet(root, {
            confirm: () => true,
            worksheets: [{ data: [['r0'], ['r1'], ['r2'], ['r3'], ['r4']], pagination: 3, mergeCells: { A1: [1, 2] } }],
            onevent: (event) => void events.push(event),
        })[0];
        worksheet.deleteRow(0, 1);
        worksheet.openEditor(worksheet.getCellFromCoords(0, 2));
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        events.length = 0;
        worksheet.undo();
        expect(worksheet.getMerge()).to.eql({ A1: [1, 2] });
        expect(events).to.include('oneditordetach');
        expect(events).to.not.include.members(['onselection']);
        expect(events).to.not.include.members(['onbeforeselection']);
    });

    it('gives the range back when the handler calls an undo', () => {
        const worksheet = undo(
            (instance) => {
                instance.setValue('A5', 'x');
                instance.deleteRow(0, 1);
            },
            2,
            (instance) => instance.undo()
        );
        expect(state(worksheet)).to.eql(['r0||r2|E|r4', { A1: [1, 2] }]);
    });
});

describe('A range that a handler of oneditionend merges while a delete closes the editor', () => {
    for (const [name, remove] of [
        ['row', (worksheet) => worksheet.deleteRow(0, 1)],
        ['column', (worksheet) => worksheet.deleteColumn(0, 1)],
    ] as [string, (worksheet: Worksheet) => void][]) {
        it(`goes with the deleted ${name}, and the undo gives it back`, () => {
            let merges = true;
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['a', 'b', 'c'],
                            ['d', '', 'f'],
                            ['g', 'h', 'i'],
                        ],
                    },
                ],
                oneditionend(instance) {
                    if (merges) {
                        merges = false;
                        instance.setMerge('A1', 2, 2);
                    }
                },
            })[0];
            worksheet.openEditor(worksheet.getCellFromCoords(0, 0));
            remove(worksheet);
            expect(worksheet.getMerge()).to.eql({});
            for (const { element } of worksheet.records.flat()) {
                expect(element.style.display).to.equal('');
                expect(element.hasAttribute('data-merged')).to.equal(false);
            }
            worksheet.undo();
            expect(worksheet.getMerge()).to.eql({ A1: [2, 2] });
            worksheet.undo();
            expect(worksheet.getMerge()).to.eql({});
            expect(worksheet.getData()).to.eql([
                ['a', 'b', 'c'],
                ['d', '', 'f'],
                ['g', 'h', 'i'],
            ]);
        });
    }
});

describe('The redo of an insert whose cells changed without a step', () => {
    /** The texts of the cells in the table. */
    function texts(worksheet: Worksheet) {
        return worksheet.rows.map(({ element }) => Array.from(element.children, ({ textContent }) => textContent).slice(1));
    }

    for (const [name, insert] of [
        ['rows', (worksheet) => worksheet.insertRow(1, 0, true)],
        ['columns', (worksheet) => worksheet.insertColumn(1, 0, true)],
    ] as [string, (worksheet: Worksheet) => void][]) {
        it(`shows the values of the inserted ${name}`, () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']] }] })[0];
            insert(worksheet);
            worksheet.history.ignore = true;
            worksheet.setValue('A1', 'E');
            worksheet.history.ignore = false;
            worksheet.undo();
            worksheet.redo();
            expect(worksheet.getValue('A1')).to.equal('');
            expect(texts(worksheet)).to.eql(worksheet.getData());
            worksheet.setValue('A1', 'n');
            expect(texts(worksheet)).to.eql(worksheet.getData());
        });

        it(`keeps what is set on the cells of the inserted ${name}`, () => {
            const worksheet = jspreadsheet(root, { worksheets: [{ data: [['a', 'b']] }] })[0];
            insert(worksheet);
            worksheet.setValue('A1', 'total');
            worksheet.setReadOnly('A1', true);
            worksheet.getCell('A1')!.classList.add('app');
            worksheet.undo();
            worksheet.undo();
            worksheet.redo();
            expect(worksheet.isReadOnly('A1')).to.equal(true);
            expect(worksheet.getCell('A1')!.classList.contains('app')).to.equal(true);
            expect(texts(worksheet)).to.eql(worksheet.getData());
        });
    }

    it('keeps a formula read-only whose references the insert moved', () => {
        const rows = jspreadsheet(root, { worksheets: [{ data: [['1'], ['2']] }] })[0];
        rows.insertRow(['=A2'], 0, true);
        const cell = rows.getCell('A1');
        rows.setReadOnly('A1', true);
        rows.undo();
        rows.redo();
        expect(rows.getCell('A1')).to.equal(cell);
        expect(rows.isReadOnly('A1')).to.equal(true);
        expect(rows.getValue('A1')).to.equal('=A3');
    });

    it('shows the values of other column types', () => {
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [[true, 'a', 'x']],
                    columns: [
                        { type: 'checkbox' },
                        {
                            type: 'dropdown',
                            source: [
                                { id: 'a', name: 'Apple' },
                                { id: 'b', name: 'Bean' },
                            ],
                        },
                        {},
                    ],
                },
            ],
        })[0];
        worksheet.insertRow([false, 'b', 'y'], 0, true);
        worksheet.history.ignore = true;
        worksheet.setValue('A1', true);
        worksheet.setValue('B1', 'a');
        worksheet.history.ignore = false;
        worksheet.undo();
        worksheet.redo();
        expect(worksheet.getCell('A1')!.querySelector('input')!.checked).to.equal(false);
        expect(worksheet.getCell('B1')!.textContent).to.equal('Bean');
    });

    it('shows the values of a custom column with updateCell', () => {
        const type = {
            createCell: (cell: HTMLElement, value: unknown) => void (cell.textContent = `${value}!`),
            updateCell: (cell: HTMLElement, value: unknown) => void (cell.textContent = `${value}!`),
            openEditor: () => {},
            closeEditor: () => '',
        };
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a']], columns: [{ type: type as unknown as Jspreadsheet.CustomEditor }] }],
        })[0];
        worksheet.insertRow(['x'], 0, true);
        worksheet.history.ignore = true;
        worksheet.setValue('A1', 'E');
        worksheet.history.ignore = false;
        worksheet.undo();
        worksheet.redo();
        expect(worksheet.getCell('A1')!.textContent).to.equal('x!');
    });

    it('fills the page when a render function throws an error', () => {
        let throws = false;
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [['a'], ['b'], ['c']],
                    pagination: 2,
                    columns: [
                        {
                            render() {
                                if (throws) {
                                    throw new Error('render');
                                }
                            },
                        },
                    ],
                },
            ],
        })[0];
        worksheet.insertRow(1, 0, true);
        worksheet.history.ignore = true;
        worksheet.setValue('A1', 'E');
        worksheet.history.ignore = false;
        worksheet.undo();
        throws = true;
        expect(() => worksheet.redo()).to.throw('render');
        expect(worksheet.tbody.children.length).to.equal(2);
    });
});
