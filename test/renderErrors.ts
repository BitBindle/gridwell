import { expect } from 'chai';

import jspreadsheet, { type Jspreadsheet, type Worksheet } from './support/jspreadsheet';

describe('A render function that throws (issues #383, #391 and #395)', () => {
    /** Load three rows. While fails is true, the render function of the first column throws an error with the value. */
    function load(options: Partial<Jspreadsheet.WorksheetOptions> = {}) {
        const state = { fails: false };
        function render(cell: HTMLElement, value: unknown) {
            if (state.fails) {
                throw new Error(`render ${value as string}`);
            }
        }
        const worksheet = jspreadsheet(root, {
            confirm: () => true,
            worksheets: [
                {
                    data: [
                        ['a', 1],
                        ['b', 2],
                        ['c', 3],
                    ],
                    columns: [{ render }, {}],
                    ...options,
                },
            ],
        })[0];
        return { worksheet, state, render };
    }

    /** Save a value with the editor of A1. */
    function edit(worksheet: Worksheet) {
        const cell = worksheet.getCellFromCoords(0, 0);
        worksheet.openEditor(cell);
        (cell.children[0] as HTMLInputElement).value = 'E';
        worksheet.closeEditor(cell, true);
    }

    /** The texts of the cells, by row. */
    const texts = ({ tbody }: Worksheet) =>
        Array.from(tbody.children, (row) =>
            Array.from(row.children, (cell) => cell.textContent)
                .slice(1)
                .join('')
        );

    it('keeps the rows after an insert, and its step', () => {
        const { worksheet, state } = load();
        const events: number[] = [];
        worksheet.parent.config.oninsertrow = (_, rows) => void events.push(rows.length);
        state.fails = true;
        expect(() => worksheet.insertRow(['n', 9], 0)).to.throw('render n');
        expect(worksheet.getColumnData(0)).to.eql(['a', 'n', 'b', 'c']);
        expect(worksheet.records.map(([cell]) => cell.y)).to.eql([0, 1, 2, 3]);
        expect(texts(worksheet)).to.eql(['a1', 'n9', 'b2', 'c3']);
        expect(events).to.eql([1]);
        worksheet.undo();
        expect(texts(worksheet)).to.eql(['a1', 'b2', 'c3']);
    });

    it('keeps the columns after an insert, and its step', () => {
        const { worksheet, state, render } = load();
        state.fails = true;
        expect(() => worksheet.insertColumn(['x', 'y', 'z'], 0, false, [{ render }])).to.throw('render x');
        expect(worksheet.getData()).to.eql([
            ['a', 'x', 1],
            ['b', 'y', 2],
            ['c', 'z', 3],
        ]);
        expect(texts(worksheet)).to.eql(['ax1', 'by2', 'cz3']);
        worksheet.undo();
        expect(texts(worksheet)).to.eql(['a1', 'b2', 'c3']);
    });

    it('loads all the data, with the spare rows and the pages', () => {
        const { worksheet, state } = load({ minSpareRows: 1, pagination: 2 });
        state.fails = true;
        expect(() => {
            worksheet.setData([
                ['x', 7],
                ['y', 8],
            ]);
        }).to.throw('render x');
        expect(worksheet.getColumnData(0)).to.eql(['x', 'y', '']);
        expect(texts(worksheet)).to.eql(['x7', 'y8']);
        expect(worksheet.pagination.querySelectorAll('.jss_page').length).to.equal(2);
        expect(root.querySelectorAll('[tabindex="0"]').length).to.be.greaterThan(0);
    });

    it('completes a paste with new rows and setValue, with their events', () => {
        const { worksheet, state } = load();
        const events: number[] = [];
        worksheet.parent.config.onafterchanges = (_, changes) => void events.push(changes.length);
        state.fails = true;
        expect(() => worksheet.paste(0, 2, 'x\t7\ny\t8')).to.throw('render');
        expect(worksheet.getColumnData(0)).to.eql(['a', 'b', 'x', 'y']);
        expect(texts(worksheet)).to.eql(['a1', 'b2', 'x7', 'y8']);
        expect(() => worksheet.setValue(['A1', 'A2'], 'z')).to.throw('render z');
        expect(worksheet.getColumnData(0)).to.eql(['z', 'z', 'x', 'y']);
        expect(events).to.eql([4, 2]);
        state.fails = false;
        while (worksheet.history.canUndo()) {
            worksheet.undo();
        }
        expect(texts(worksheet)).to.eql(['a1', 'b2', 'c3']);
    });

    it('completes a fill', () => {
        const { worksheet, state } = load({ data: [['a'], [''], ['']] });
        worksheet.updateSelectionFromCoords(0, 0, 0, 0);
        state.fails = true;
        expect(() => worksheet.pointer.fill(worksheet.getCellFromCoords(0, 1), worksheet.getCellFromCoords(0, 2))).to.throw('render a');
        expect(worksheet.getColumnData(0)).to.eql(['a', 'a', 'a']);
    });

    it('completes an insert when a formula cell that it changes throws', () => {
        let fails = false;
        const events: string[] = [];
        const worksheet = jspreadsheet(root, {
            worksheets: [
                {
                    data: [
                        ['1', '=A1'],
                        ['2', '=A2'],
                    ],
                    columns: [
                        {},
                        {
                            render() {
                                if (fails) {
                                    throw new Error('render');
                                }
                            },
                        },
                    ],
                },
            ],
            oninsertrow: () => void events.push('insert'),
        })[0];
        fails = true;
        expect(() => worksheet.insertRow(1, 0, true)).to.throw('render');
        expect(events).to.eql(['insert']);
        expect(worksheet.table.getAttribute('aria-rowcount')).to.equal('4');
    });

    describe('completes other changes as without an error', () => {
        for (const [name, action] of [
            ['setRowData', (w) => w.setRowData(0, ['p', 'q', 'r'])],
            ['setColumnData', (w) => w.setColumnData(0, ['p', 'q', 'r'])],
            ['setMerge', (w) => w.setMerge('A1', 2, 2)],
            ['replaceMerges', (w) => w.replaceMerges({ A1: [1, 2] })],
            ['deleteColumn', (w) => w.deleteColumn(0, 1)],
            ['deleteRow of a spare row', (w) => w.deleteRow(3, 1)],
            ['shiftRows', (w) => w.shiftRows(0, 1, false)],
            ['the save of an editor', (w) => edit(w)],
            ['openEditor of a checkbox', (w) => w.openEditor(w.getCellFromCoords(3, 0))],
        ] as [string, (worksheet: Worksheet) => void][]) {
            it(name, () => {
                const results = [false, true].map((throws) => {
                    let fails = false;
                    const events: string[] = [];
                    function render() {
                        if (fails) {
                            throw new Error('render');
                        }
                    }
                    const worksheet = jspreadsheet(root, {
                        confirm: () => true,
                        worksheets: [
                            {
                                data: [
                                    ['c', '1', '=A1', true],
                                    ['b', '2', '=A2', false],
                                    ['a', '3', '=A3', true],
                                    ['', '', '', ''],
                                ],
                                columns: [{ render }, { render }, { render }, { type: 'checkbox', render }],
                                minSpareRows: 1,
                                mergeCells: { A3: [2, 1] },
                            },
                        ],
                        onevent: (event) => void events.push(event),
                    })[0];
                    events.length = 0;
                    fails = throws;
                    if (throws) {
                        expect(() => action(worksheet)).to.throw('render');
                    } else {
                        action(worksheet);
                    }
                    fails = false;
                    const result = [events, worksheet.getData(), texts(worksheet), worksheet.history.records.length, worksheet.editor.isOpen()];
                    jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
                    return result;
                });
                expect(results[1]).to.eql(results[0]);
                expect(results[1][4]).to.equal(false);
            });
        }

        it('setFreeze in the row source mode', async () => {
            let fails = false;
            function render() {
                if (fails) {
                    throw new Error('render');
                }
            }
            const worksheet = jspreadsheet(root, {
                worksheets: [{ rowSource: { count: 50, row: (y) => [`a${y}`] }, columns: [{ render }], tableOverflow: true }],
            })[0];
            await new Promise((resolve) => setTimeout(resolve));
            const { length } = worksheet.tbody.children;
            worksheet.scrollToRow(40);
            fails = true;
            expect(() => worksheet.setFreeze(2)).to.throw('render');
            expect(worksheet.tbody.children.length).to.be.at.least(length);
        });

        it('a search and a new editor while an editor is open', () => {
            const { worksheet, state } = load({ search: true });
            worksheet.openEditor(worksheet.getCellFromCoords(0, 0));
            state.fails = true;
            expect(() => worksheet.setValue('A1', 'n')).not.to.throw();
            expect(() => worksheet.search('b')).to.throw('render n');
            expect(worksheet.view.results).to.eql([1]);
            state.fails = false;
            worksheet.search('');
            worksheet.openEditor(worksheet.getCellFromCoords(0, 0));
            (worksheet.editor.cell!.children[0] as HTMLInputElement).value = 'E';
            state.fails = true;
            expect(() => worksheet.openEditor(worksheet.getCellFromCoords(1, 1))).to.throw('render E');
            expect(worksheet.editor.cell).to.equal(worksheet.getCellFromCoords(1, 1));
            expect(worksheet.getValue('A1')).to.equal('E');
        });

        it('resetRows in the row source mode', async () => {
            let fails = false;
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        rowSource: { count: 20, row: (y) => [`a${y}`] },
                        columns: [
                            {
                                render() {
                                    if (fails) {
                                        throw new Error('render');
                                    }
                                },
                            },
                        ],
                        tableOverflow: true,
                    },
                ],
            })[0];
            await new Promise((resolve) => setTimeout(resolve));
            fails = true;
            expect(() => worksheet.resetRows({ count: 10 })).to.throw('render');
            fails = false;
            expect(worksheet.getCellFromCoords(0, 9).textContent).to.equal('a9');
        });
    });

    it('gives the functions of the application the errors of their own calls', () => {
        for (const name of ['render', 'updateCell', 'createCell', 'sorting', 'persistence', 'formatValue']) {
            let fails = false;
            let calls = false;
            const caught: string[] = [];
            function call(from: string) {
                if (calls && from === name) {
                    calls = false;
                    fails = true;
                    try {
                        worksheet.setValue('C1', 'n');
                    } catch (error) {
                        caught.push((error as Error).message);
                    }
                    fails = false;
                }
            }
            const type: Jspreadsheet.CustomEditor = {
                createCell(cell, value) {
                    call('createCell');
                    cell.textContent = `${value as string}`;
                    return cell;
                },
                updateCell(cell, value) {
                    call('updateCell');
                    cell.textContent = `${value as string}`;
                },
            };
            const worksheet = jspreadsheet(root, {
                worksheets: [
                    {
                        data: [
                            ['a', 'x', ''],
                            ['b', 'y', ''],
                        ],
                        columns: [
                            { type },
                            { render: () => call('render') },
                            {
                                render() {
                                    if (fails) {
                                        throw new Error('render');
                                    }
                                },
                            },
                        ],
                    },
                ],
                plugins: { test: () => ({ persistence: () => call('persistence') }) },
                formatValue: () => void call('formatValue'),
                sorting(direction) {
                    call('sorting');
                    return (a, b) => (direction ? -1 : 1) * (a[0] - b[0]);
                },
            })[0];
            calls = true;
            if (name === 'createCell') {
                worksheet.insertRow(1, 0);
            } else if (name === 'sorting') {
                worksheet.orderBy(0, 1);
            } else {
                worksheet.setValue(name === 'updateCell' ? 'A1' : 'B1', 'E');
            }
            expect(caught, name).to.eql(['render']);
            jspreadsheet.destroy(root as Jspreadsheet.JspreadsheetInstanceElement, true);
        }
    });

    it('gives closeEditor of a custom type the errors of its own calls during an insert', () => {
        let caught = '';
        let fails = false;
        const type: Jspreadsheet.CustomEditor = {
            createCell(cell, value) {
                cell.textContent = `${value as string}`;
                return cell;
            },
            openEditor: (cell) => void cell.replaceChildren(document.createElement('input')),
            closeEditor(cell, save, x, y, instance) {
                try {
                    instance.setValue('B1', 'n');
                } catch (error) {
                    caught = (error as Error).message;
                }
                fails = false;
                cell.textContent = 'E';
                return 'E';
            },
        };
        function render() {
            if (fails) {
                throw new Error('render');
            }
        }
        const worksheet = jspreadsheet(root, {
            worksheets: [{ data: [['a'], ['b'], ['c']], columns: [{ type }, { render }], pagination: 2 }],
        })[0];
        worksheet.openEditor(worksheet.getCellFromCoords(0, 1));
        fails = true;
        worksheet.moveRow(1, 2);
        expect(caught).to.equal('render');
        expect(worksheet.getColumnData(0)).to.eql(['a', 'c', 'E']);
    });

    it('throws an error of a nested insert in the handler', () => {
        const { worksheet, state } = load();
        let caught = '';
        worksheet.parent.config.oninsertrow = (instance) => {
            worksheet.parent.config.oninsertrow = undefined;
            state.fails = true;
            try {
                instance.insertRow(['n', 9], 0);
            } catch (error) {
                caught = (error as Error).message;
            }
        };
        worksheet.insertRow(['m', 8], 0);
        expect(caught).to.equal('render n');
        expect(worksheet.getColumnData(0)).to.eql(['a', 'n', 'm', 'b', 'c']);
    });
});
